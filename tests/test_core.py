"""Unit tests for the pure-Python stages (no Pandoc, no Word required)."""

from __future__ import annotations

import json
from pathlib import Path

import pytest
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn

from md2thesis import config as config_module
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
    _number_algorithms,
    clean_chapter_markdown,
    int_to_cn,
    normalize_chapter_heading,
    renumber_figures_and_tables,
)
from md2thesis.typography import _compile_marker_pattern, replace_citation_markers
from md2thesis.template import _replace_text_in_block


def test_template_replaces_text_in_legacy_textbox_once() -> None:
    paragraph = parse_xml(
        f'<w:p {nsdecls("w")} xmlns:v="urn:schemas-microsoft-com:vml">'
        '<w:r><w:t>Author</w:t></w:r>'
        '<w:r><w:pict><v:shape><v:textbox><w:txbxContent>'
        '<w:p><w:r><w:t>Author</w:t></w:r></w:p>'
        '</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>'
    )
    _replace_text_in_block(paragraph, {"Author": "Example", "Example": "Unexpected"})
    assert [node.text for node in paragraph.iter(qn("w:t"))] == ["Example", "Example"]


def test_template_replaces_a_title_split_across_runs() -> None:
    paragraph = parse_xml(
        f'<w:p {nsdecls("w")}><w:r><w:t>Sample </w:t></w:r>'
        '<w:r><w:t>title</w:t></w:r></w:p>'
    )
    _replace_text_in_block(paragraph, {"Sample title": "Thesis title"})
    assert "".join(node.text or "" for node in paragraph.iter(qn("w:t"))) == "Thesis title"


def test_template_placeholder_preserves_explicit_line_breaks() -> None:
    paragraph = parse_xml(
        f'<w:p {nsdecls("w")}><w:r><w:t>Sample </w:t></w:r>'
        '<w:r><w:t>title</w:t></w:r></w:p>'
    )
    _replace_text_in_block(paragraph, {"Sample title": "First\nSecond", "Second": "Unexpected"})
    first_run = paragraph.find(qn("w:r"))
    assert [(child.tag, child.text) for child in first_run] == [
        (qn("w:t"), "First"), (qn("w:br"), None), (qn("w:t"), "Second"),
    ]


@pytest.mark.parametrize("position", ["above", "below"])
def test_caption_matching_table_header_preserves_table(tmp_path: Path, position: str) -> None:
    chapter = tmp_path / "chapter.md"
    table = "| A | B |\n| --- | --- |\n| 1 | 2 |"
    chapter.write_text(f"Text\n\n{table}\n\nAfter", encoding="utf-8")
    path = tmp_path / "md2thesis.yaml"
    path.write_text(
        "spec: generic-cn\nchapters: [chapter.md]\ntables:\n"
        f"  caption_position: {position}\n  captions:\n"
        "    - prefix: '| A | B |'\n      caption: 'Table 1 Sample'\n",
        encoding="utf-8",
    )
    result = clean_chapter_markdown(chapter.read_text(encoding="utf-8"), load_config(path), CitationRegistry())
    caption = "[TABLE_CAPTION]Table 1 Sample"
    expected = f"{caption}\n\n{table}" if position == "above" else f"{table}\n\n{caption}"
    assert expected in result


def test_split_citation_followed_by_another_marker_in_same_run() -> None:
    from docx import Document

    paragraph = Document().add_paragraph()
    for text in ("Start[[CITE:1,", " ", "2]] and [[CITE:3]]"):
        paragraph.add_run(text)
    replace_citation_markers(paragraph, "[[CITE:{list}]]", 12, "宋体", "Times New Roman")
    assert paragraph.text == "Start[1, 2] and [3]"
    assert [run.text for run in paragraph.runs if run.font.superscript] == ["[1, 2]", "[3]"]


def test_renumbered_algorithm_title_and_reference_agree() -> None:
    chapter = "# 第三章 方法\n\n如算法 1 所示。\n\n[ALGO_START]\n\n算法 1：流程\n\n[ALGO_END]"
    result, = _number_algorithms([chapter], "chapter")
    assert "如算法 3.1 所示" in result
    assert "算法 3.1  流程" in result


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
    spec_dir = Path(config_module.__file__).with_name("specs")
    spec_files = sorted(spec_dir.glob("*.json"))
    assert spec_files
    for spec_file in spec_files:
        data = json.loads(spec_file.read_text(encoding="utf-8"))
        assert "paragraph_styles" in data
        for key in ("body_text", "chapter_title", "figure_caption", "table_caption"):
            assert key in data["paragraph_styles"], f"{spec_file.name} missing {key}"


# Required style keys for a spec to be usable by the pipeline.
REQUIRED_STYLES = (
    "chapter_title",
    "section_title",
    "subsection_title",
    "body_text",
    "abstract_cn_keywords",
    "abstract_en_body",
    "abstract_en_keywords",
    "toc_title",
    "toc_level1",
    "toc_level2_and_3",
    "figure_caption",
    "table_caption",
    "figure_and_table_text",
    "bibliography_entry",
)

REQUIRED_STYLE_FIELDS = ("font_cn", "font_en", "size_pt")


@pytest.mark.parametrize("spec_name", ["generic-cn", "nwu"])
def test_bundled_specs_are_complete(spec_name: str) -> None:
    """Every bundled spec must define all keys the pipeline reads."""
    spec_dir = Path(config_module.__file__).with_name("specs")
    data = json.loads((spec_dir / f"{spec_name}.json").read_text(encoding="utf-8"))
    styles = data["paragraph_styles"]

    for key in REQUIRED_STYLES:
        assert key in styles, f"{spec_name} missing style {key}"
        for field in REQUIRED_STYLE_FIELDS:
            assert field in styles[key], f"{spec_name}.{key} missing {field}"

    page = data["page_setup"]
    for field in ("width_mm", "height_mm", "margins_mm"):
        assert field in page, f"{spec_name} page_setup missing {field}"
    for side in ("top", "bottom", "left", "right"):
        assert side in page["margins_mm"], f"{spec_name} margins missing {side}"

    sections = data["sections_and_pagination"]
    assert "front_matter_abstract_and_toc" in sections
    assert "main_body_and_back_matter" in sections
    header = sections["main_body_and_back_matter"]["header"]
    assert header["even_page_text"].strip(), f"{spec_name} needs an even-page header text"


def test_nwu_spec_matches_documented_values() -> None:
    """Guard the NWU numbers against accidental edits."""
    spec_dir = Path(config_module.__file__).with_name("specs")
    spec = json.loads((spec_dir / "nwu.json").read_text(encoding="utf-8"))
    styles = spec["paragraph_styles"]

    assert spec["page_setup"]["margins_mm"] == {"top": 25, "bottom": 25, "left": 30, "right": 20}
    assert spec["page_setup"]["gutter_mm"] == 5
    assert styles["chapter_title"]["font_cn"] == "黑体"
    assert styles["chapter_title"]["size_pt"] == 16.0
    assert styles["section_title"]["size_pt"] == 14.0
    assert styles["subsection_title"]["size_pt"] == 12.0
    assert styles["body_text"]["size_pt"] == 12.0
    assert styles["body_text"]["line_spacing"] == 1.5
    assert styles["body_text"]["first_line_indent_pt"] == 24.0
    assert styles["figure_caption"]["position"] == "below_figure"
    assert styles["table_caption"]["position"] == "above_table"
    assert spec["sections_and_pagination"]["main_body_and_back_matter"]["header"]["even_page_text"] == "西北大学硕士学位论文"
