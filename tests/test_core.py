"""Unit tests for the pure-Python stages (no Pandoc, no Word required)."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from md2thesis.bibliography import (
    CitationRegistry,
    compress_numbers,
    format_authors_gbt,
    format_entry_apa,
    format_entry_gbt,
    format_entry_ieee,
    parse_bibtex,
)
from md2thesis.config import ConfigError, load_config, load_spec
from md2thesis.markdown_builder import (
    _cn_to_int,
    int_to_cn,
    normalize_chapter_heading,
    renumber_figures_and_tables,
)
from md2thesis.typography import _compile_marker_pattern


# --------------------------------------------------------------------------
# Chinese numerals
# --------------------------------------------------------------------------
@pytest.mark.parametrize(
    ("number", "text"),
    [(1, "一"), (9, "九"), (10, "十"), (11, "十一"), (20, "二十"), (99, "九十九"), (105, "一百零五")],
)
def test_int_to_cn(number: int, text: str) -> None:
    assert int_to_cn(number) == text


@pytest.mark.parametrize("number", [1, 5, 10, 12, 20, 37, 99, 105])
def test_cn_roundtrip(number: int) -> None:
    assert _cn_to_int(int_to_cn(number)) == number


# --------------------------------------------------------------------------
# Chapter headings
# --------------------------------------------------------------------------
@pytest.mark.parametrize(
    ("raw", "mode", "expected"),
    [
        ("# 第 1 章 绪论", "cn", "# 第一章  绪论"),
        ("# 第1章 绪论", "cn", "# 第一章  绪论"),
        ("# 第 12 章 实验", "cn", "# 第十二章  实验"),
        ("# 第 1 章 绪论", "arabic", "# 第1章  绪论"),
        ("# 第 3 章 方法", "none", "# 方法"),
        ("# 摘要", "cn", "# 摘要"),
    ],
)
def test_normalize_chapter_heading(raw: str, mode: str, expected: str) -> None:
    assert normalize_chapter_heading(raw, mode) == expected


# --------------------------------------------------------------------------
# Citation markers
# --------------------------------------------------------------------------
def test_compress_numbers() -> None:
    assert compress_numbers([1, 2, 3, 5]) == "1-3, 5"
    assert compress_numbers([1, 2]) == "1, 2"
    assert compress_numbers([4]) == "4"
    assert compress_numbers([]) == ""


def test_citation_registry_first_appearance_order() -> None:
    registry = CitationRegistry()
    assert registry.resolve(["b"]) == "1"
    assert registry.resolve(["a", "b"]) == "1, 2"
    assert registry.order == ["b", "a"]


def test_marker_pattern_handles_brackets() -> None:
    pattern = _compile_marker_pattern("[[CITE:{list}]]")
    assert pattern.findall("x [[CITE:1, 2]] y") == ["1, 2"]
    assert pattern.findall("[[CITE:3]]") == ["3"]


def test_marker_pattern_rejects_template_without_placeholder() -> None:
    with pytest.raises(ValueError):
        _compile_marker_pattern("[[CITE]]")


# --------------------------------------------------------------------------
# BibTeX
# --------------------------------------------------------------------------
BIB_SOURCE = """
@article{smith2020,
  author = {Smith, John and Doe, Jane},
  title = {A Study of Things},
  journal = {Journal of Stuff},
  year = {2020},
  volume = {12},
  number = {3},
  pages = {100--110}
}

@inproceedings{zhang2021,
  author = {张三 and 李四},
  title = {一个中文标题},
  booktitle = {中国会议论文集},
  year = {2021},
  pages = {1--8}
}
"""


def test_parse_bibtex(tmp_path: Path) -> None:
    bib = tmp_path / "refs.bib"
    bib.write_text(BIB_SOURCE, encoding="utf-8")
    entries = parse_bibtex(bib)
    assert set(entries) == {"smith2020", "zhang2021"}
    assert entries["smith2020"]["journal"] == "Journal of Stuff"
    assert entries["zhang2021"]["author"] == "张三 and 李四"


def test_gbt_author_formatting() -> None:
    authors = ["Smith, John", "Doe, Jane", "Roe, Richard", "Poe, Edgar"]
    assert format_authors_gbt(authors, 3, "等", "et al") == "Smith J., Doe J., Roe R., et al"


def test_gbt_entry_has_document_marker() -> None:
    entry = {
        "type": "inproceedings",
        "author": "Smith, John",
        "title": "A Study",
        "booktitle": "Proc. of Things",
        "year": "2020",
        "pages": "1--8",
    }
    line = format_entry_gbt(1, entry, {"max_authors": 3, "et_al_cn": "等", "et_al_en": "et al"})
    assert line.startswith("[1] Smith J. A Study[C].")
    assert "1-8" in line


def test_apa_and_ieee_entries() -> None:
    entry = {
        "type": "article",
        "author": "Smith, John and Doe, Jane",
        "title": "A Study",
        "journal": "Journal of Stuff",
        "year": "2020",
        "volume": "12",
        "pages": "100--110",
        "doi": "10.1000/xyz",
    }
    assert "https://doi.org/10.1000/xyz" in format_entry_apa(entry)
    assert "(2020)." in format_entry_apa(entry)
    assert format_entry_ieee(2, entry).startswith('[2] J. Smith, J. Doe, "A Study,"')


# --------------------------------------------------------------------------
# Figure/table renumbering
# --------------------------------------------------------------------------
def test_renumber_continuous() -> None:
    chapters = [
        "[FIGURE:a.png|图3.1  第一]\n\n见图3.1。\n\n[TABLE_CAPTION]表2.1  表",
        "[FIGURE:b.png|图3.2  第二]",
    ]
    result = renumber_figures_and_tables(chapters, "continuous")
    assert "图1" in result[0] and "表1" in result[0]
    assert "图2" in result[1]
    assert "图3.1" not in result[0]


def test_renumber_none_is_noop() -> None:
    chapters = ["[FIGURE:a.png|图3.1  X]"]
    assert renumber_figures_and_tables(chapters, "none") == chapters


# --------------------------------------------------------------------------
# Config loading
# --------------------------------------------------------------------------
def _write_project(tmp_path: Path, extra: str = "") -> Path:
    (tmp_path / "chapters").mkdir()
    (tmp_path / "chapters" / "ch01.md").write_text("# 第一章  绪论\n\n正文。\n", encoding="utf-8")
    config = tmp_path / "md2thesis.yaml"
    config.write_text(
        "title: T\nspec: generic-cn\nchapters:\n  - chapters/ch01.md\n"
        "output:\n  docx: build/out.docx\n" + extra,
        encoding="utf-8",
    )
    return config


def test_load_config_resolves_relative_paths(tmp_path: Path) -> None:
    config = load_config(_write_project(tmp_path))
    assert config.chapters[0] == (tmp_path / "chapters" / "ch01.md").resolve()
    assert config.out_docx == (tmp_path / "build" / "out.docx").resolve()
    assert config.spec["paragraph_styles"]["body_text"]["size_pt"] == 12.0


def test_load_config_rejects_unknown_spec(tmp_path: Path) -> None:
    config = _write_project(tmp_path).read_text(encoding="utf-8").replace("generic-cn", "nope")
    path = tmp_path / "md2thesis.yaml"
    path.write_text(config, encoding="utf-8")
    with pytest.raises(ConfigError, match="Unknown bundled spec"):
        load_config(path)


def test_load_config_rejects_missing_chapter(tmp_path: Path) -> None:
    path = _write_project(tmp_path)
    (tmp_path / "chapters" / "ch01.md").unlink()
    with pytest.raises(ConfigError, match="Chapter file not found"):
        load_config(path)


def test_bundled_spec_is_valid_json() -> None:
    spec_dir = Path(__file__).resolve().parent.parent / "specs"
    for spec_file in spec_dir.glob("*.json"):
        data = json.loads(spec_file.read_text(encoding="utf-8"))
        assert "paragraph_styles" in data
        for key in ("body_text", "chapter_title", "figure_caption", "table_caption"):
            assert key in data["paragraph_styles"], f"{spec_file.name} missing {key}"
