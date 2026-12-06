"""Integration tests that build a real DOCX and assert on its structure.

These are skipped automatically when Pandoc is not installed, so the suite still
passes in a bare environment.
"""

from __future__ import annotations

import shutil
from pathlib import Path

import pytest

from docx import Document
from docx.oxml.ns import qn

from md2thesis.config import load_config
from md2thesis.pipeline import ExportPipeline

pytestmark = pytest.mark.skipif(shutil.which("pandoc") is None, reason="pandoc not installed")

EXAMPLE = Path(__file__).resolve().parent.parent / "examples" / "minimal"


@pytest.fixture(scope="module")
def built(tmp_path_factory) -> tuple[Path, object]:
    """Build the bundled example once and share it across tests."""
    workspace = tmp_path_factory.mktemp("build")
    config = load_config(EXAMPLE / "md2thesis.yaml")
    from dataclasses import replace

    config = replace(
        config,
        out_docx=workspace / "thesis.docx",
        out_markdown=workspace / "thesis.md",
        field_update="none",  # keep the test hermetic: no Word/LibreOffice
    )
    ExportPipeline(config).run()
    return config.out_docx, config


def _all_text(document) -> str:
    return "\n".join(p.text for p in document.paragraphs)


def test_document_builds(built) -> None:
    docx_path, _ = built
    assert docx_path.is_file()
    assert docx_path.stat().st_size > 10_000


def test_headings_present(built) -> None:
    docx_path, _ = built
    doc = Document(str(docx_path))
    # Word collapses the double space after the chapter number on save, so
    # compare with runs of whitespace normalised.
    headings = [" ".join(p.text.split()) for p in doc.paragraphs if p.style.name == "Heading 1"]
    assert "摘要" in headings
    assert "ABSTRACT" in headings
    assert "第一章 绪论" in headings
    assert "第二章 方法" in headings
    assert "参考文献" in headings


def test_no_leftover_markers(built) -> None:
    docx_path, _ = built
    doc = Document(str(docx_path))
    text = _all_text(doc)
    for marker in ("[[CITE:", "[FIGURE:", "[TABLE_CAPTION]", "[ALGO_START]", "[TOC_PLACEHOLDER]", "[KW_CN]"):
        assert marker not in text, f"unprocessed marker {marker}"


def test_citation_is_superscript(built) -> None:
    docx_path, _ = built
    doc = Document(str(docx_path))
    superscripts = [
        run.text
        for paragraph in doc.paragraphs
        for run in paragraph.runs
        if run.font.superscript and run.text.strip()
    ]
    assert any("[" in text and "]" in text for text in superscripts), superscripts


def test_figure_embedded(built) -> None:
    docx_path, _ = built
    doc = Document(str(docx_path))
    assert len(doc.inline_shapes) >= 1


def test_equation_tables_are_borderless(built) -> None:
    docx_path, _ = built
    doc = Document(str(docx_path))
    eq_tables = [
        t
        for t in doc.tables
        if (cap := t._tbl.tblPr.find(qn("w:tblCaption"))) is not None
        and cap.get(qn("w:val")) == "__EQ_TABLE__"
    ]
    assert eq_tables, "expected at least one numbered-equation table"
    for table in eq_tables:
        borders = table._tbl.tblPr.find(qn("w:tblBorders"))
        assert borders is not None
        assert all(child.get(qn("w:val")) == "nil" for child in borders)
        # A first-row band would draw a rule under the header.
        look = table._tbl.tblPr.find(qn("w:tblLook"))
        assert look is None or look.get(qn("w:firstRow")) == "0"


def test_algorithm_box(built) -> None:
    docx_path, _ = built
    doc = Document(str(docx_path))
    algo = [
        t
        for t in doc.tables
        if (cap := t._tbl.tblPr.find(qn("w:tblCaption"))) is not None
        and cap.get(qn("w:val")) == "__ALGO_TABLE__"
    ]
    assert len(algo) == 1
    title = algo[0].rows[0].cells[0].text
    assert "算法" in title
    assert len(algo[0].rows[1].cells[0].paragraphs) > 3


def test_reference_list_rendered(built) -> None:
    docx_path, _ = built
    doc = Document(str(docx_path))
    in_refs = False
    entries: list[str] = []
    for paragraph in doc.paragraphs:
        if paragraph.style.name == "Heading 1":
            in_refs = paragraph.text.strip() == "参考文献"
            continue
        if in_refs and paragraph.text.strip().startswith("["):
            entries.append(paragraph.text.strip())
    assert len(entries) == 3
    assert entries[0].startswith("[1]")


def test_sections_have_running_headers(built) -> None:
    docx_path, _ = built
    doc = Document(str(docx_path))
    assert len(doc.sections) >= 2
    body_sections = doc.sections[1:]
    assert any(s.header.paragraphs[0].text.strip() for s in body_sections)


def test_page_geometry(built) -> None:
    docx_path, config = built
    doc = Document(str(docx_path))
    for section in doc.sections:
        assert round(section.page_width.mm) == 210
        assert round(section.page_height.mm) == 297
        assert round(section.left_margin.mm) == config.page_setup["margins_mm"]["left"]


def test_toc_field_present(built) -> None:
    docx_path, _ = built
    doc = Document(str(docx_path))
    instructions = [el.text or "" for el in doc.element.body.iter(qn("w:instrText"))]
    assert any("TOC" in text for text in instructions)


# --------------------------------------------------------------------------
# Bundled NWU spec: verify the institution-specific values reach the document
# --------------------------------------------------------------------------
@pytest.fixture(scope="module")
def nwu_built(tmp_path_factory) -> Path:
    from dataclasses import replace

    workspace = tmp_path_factory.mktemp("nwu")
    config = load_config(Path(__file__).resolve().parent.parent / "examples" / "nwu-thesis" / "md2thesis.yaml")
    config = replace(
        config,
        out_docx=workspace / "nwu.docx",
        out_markdown=workspace / "nwu.md",
        field_update="none",
    )
    ExportPipeline(config).run()
    return config.out_docx


def test_nwu_spec_used(nwu_built: Path) -> None:
    doc = Document(str(nwu_built))
    # The NWU spec's own header text must appear, proving `spec: nwu` was loaded.
    headers = {s.even_page_header.paragraphs[0].text.strip() for s in doc.sections}
    assert "西北大学硕士学位论文" in headers


def test_nwu_page_margins(nwu_built: Path) -> None:
    doc = Document(str(nwu_built))
    for section in doc.sections:
        assert round(section.left_margin.mm) == 30
        assert round(section.right_margin.mm) == 20
        assert round(section.top_margin.mm) == 25
        assert round(section.bottom_margin.mm) == 25
        assert round(section.gutter.mm) == 5


def test_nwu_chapter_title_style(nwu_built: Path) -> None:
    doc = Document(str(nwu_built))
    for paragraph in doc.paragraphs:
        if paragraph.style.name == "Heading 1" and "绪论" in paragraph.text:
            run = paragraph.runs[0]
            assert round(run.font.size.pt) == 16
            assert run.bold is True
            rFonts = run._r.rPr.find(qn("w:rFonts"))
            assert rFonts.get(qn("w:eastAsia")) == "SimHei"
            return
    pytest.fail("chapter heading not found")


def test_no_eastasia_hint_remains(nwu_built: Path) -> None:
    """A leftover w:hint would render embedded Latin text in a CJK font."""
    doc = Document(str(nwu_built))
    hints = [el for el in doc.element.body.iter(qn("w:rFonts")) if el.get(qn("w:hint"))]
    assert not hints, f"{len(hints)} runs still carry w:hint"


def test_latin_runs_use_latin_font(nwu_built: Path) -> None:
    doc = Document(str(nwu_built))
    for paragraph in doc.paragraphs:
        if "PASCAL VOC" not in paragraph.text:
            continue
        for run in paragraph.runs:
            if not run.text.strip():
                continue
            rFonts = run._r.rPr.find(qn("w:rFonts")) if run._r.rPr is not None else None
            if rFonts is None:
                continue
            # Every text run must declare a Latin family distinct from the CJK one,
            # so mixed sentences route each script to the right font.
            assert rFonts.get(qn("w:ascii")) == "Times New Roman"
            assert rFonts.get(qn("w:eastAsia")) == "SimSun"
        return
    pytest.fail("paragraph with Latin text not found")
