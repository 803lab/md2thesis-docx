"""Document-level layout: page geometry, sections, running headers/footers, page numbers, TOC styling."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm

from .ooxml import (
    add_header_bottom_border,
    add_page_number_field,
    apply_font_to_xml_runs,
    insert_section_break_before,
    set_page_number_format,
    set_style_font,
)

# A Heading 1 starts a new section (and therefore new page numbering/headers)
# when it matches one of these.  Everything else is treated as front matter.
BODY_START_PREFIXES = ("第", "Chapter", "CHAPTER", "Part", "PART")
BACK_MATTER_TITLES = ("参考文献", "References", "REFERENCES", "结论", "Conclusion", "Conclusions")


def apply_page_setup(doc, spec: dict[str, Any]) -> None:
    """Apply paper size, margins, and gutter from the spec to every section."""
    page = spec.get("page_setup", {})
    width = Mm(page.get("width_mm", 210))
    height = Mm(page.get("height_mm", 297))
    margins = page.get("margins_mm", {})
    gutter = Mm(page.get("gutter_mm", 0))
    header_distance = Mm(page.get("header_distance_mm", 20))
    footer_distance = Mm(page.get("footer_distance_mm", 17.5))

    for section in doc.sections:
        section.page_width = width
        section.page_height = height
        section.top_margin = Mm(margins.get("top", 25))
        section.bottom_margin = Mm(margins.get("bottom", 25))
        section.left_margin = Mm(margins.get("left", 30))
        section.right_margin = Mm(margins.get("right", 20))
        section.gutter = gutter
        section.header_distance = header_distance
        section.footer_distance = footer_distance


def configure_base_styles(doc, spec: dict[str, Any]) -> None:
    """Configure Normal and TOC 1-3 base styles."""
    styles_cfg = spec["paragraph_styles"]
    styles = doc.styles

    # Heading numbering comes from Pandoc's literal "1.2.3" text, so strip any
    # list numbering Word inherited from the reference document.
    for level in (1, 2, 3):
        name = f"Heading {level}"
        if name not in styles:
            continue
        numbering = styles[name].element.find("./" + qn("w:pPr") + "/" + qn("w:numPr"))
        if numbering is not None:
            numbering.getparent().remove(numbering)

    body_cfg = styles_cfg["body_text"]
    if "Normal" in styles:
        set_style_font(styles["Normal"], body_cfg["font_cn"], body_cfg["font_en"], body_cfg["size_pt"], False)

    # Give the concrete body/abstract styles their own font definition instead of
    # relying on run-level overrides.  Word strips run properties that merely
    # repeat the effective style value, so a style that says nothing leaves the
    # document depending on docDefaults — correct visually, but fragile.
    for style_name, cfg_key in (
        ("Body Text", "body_text"),
        ("First Paragraph", "body_text"),
        ("Compact", "body_text"),
    ):
        cfg = styles_cfg.get(cfg_key)
        if not cfg or style_name not in styles:
            continue
        set_style_font(styles[style_name], cfg["font_cn"], cfg["font_en"], cfg["size_pt"], False)

    for style_id, cfg in (
        ("TOC1", styles_cfg.get("toc_level1")),
        ("TOC2", styles_cfg.get("toc_level2_and_3")),
        ("TOC3", styles_cfg.get("toc_level2_and_3")),
    ):
        if not cfg:
            continue
        try:
            style = styles.get_by_id(style_id, WD_STYLE_TYPE.PARAGRAPH)
        except KeyError:
            continue
        if style is None or style.style_id != style_id:
            continue
        set_style_font(style, cfg["font_cn"], cfg["font_en"], cfg["size_pt"], False)
        style.paragraph_format.line_spacing = cfg.get("line_spacing", 1.5)


def _is_body_heading(text: str) -> bool:
    if text in BACK_MATTER_TITLES:
        return True
    return text.startswith(BODY_START_PREFIXES)


def configure_sections_headers_footers(doc, spec: dict[str, Any]) -> None:
    """Split front matter from body chapters; apply margins, headers, and page numbers."""
    sections_cfg = spec.get("sections_and_pagination", {})
    front_cfg = sections_cfg.get("front_matter_abstract_and_toc", {})
    body_cfg = sections_cfg.get("main_body_and_back_matter", {})
    header_cfg = body_cfg.get("header", {})
    front_page = front_cfg.get("page_number", {})
    body_page = body_cfg.get("page_number", {})

    page_setup = doc.sections[-1]._sectPr
    body_titles: list[str] = []
    first_body_seen = False
    has_front_matter = False

    for index, paragraph in enumerate(list(doc.paragraphs)):
        if not (paragraph.style and paragraph.style.name == "Heading 1"):
            continue
        text = paragraph.text.strip()
        if _is_body_heading(text) or first_body_seen:
            if not first_body_seen and index > 0:
                has_front_matter = True
            first_body_seen = True
            body_titles.append(text)
            if index > 0:
                insert_section_break_before(paragraph, page_setup)
        else:
            has_front_matter = True

    doc.settings.odd_and_even_pages_header_footer = bool(header_cfg.get("different_odd_even", True))

    for section_index, section in enumerate(doc.sections):
        section.start_type = WD_SECTION_START.NEW_PAGE

        for furniture in (section.header, section.even_page_header, section.footer, section.even_page_footer):
            furniture.is_linked_to_previous = False
            for header_paragraph in furniture.paragraphs:
                header_paragraph.text = ""

        is_front = has_front_matter and section_index == 0
        if is_front:
            if front_page.get("enabled", True):
                set_page_number_format(
                    section,
                    fmt=front_page.get("format", "upperRoman").replace("upper_roman", "upperRoman"),
                    start=front_page.get("start_at", 1),
                )
                for footer in (section.footer.paragraphs[0], section.even_page_footer.paragraphs[0]):
                    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    footer.paragraph_format.first_line_indent = 0
                    add_page_number_field(footer, size_pt=front_page.get("size_pt", 9.0))
            continue

        body_index = (section_index - 1) if has_front_matter else section_index
        chapter_title = body_titles[body_index] if body_index < len(body_titles) else ""
        if body_page.get("enabled", True):
            set_page_number_format(
                section,
                fmt="decimal",
                start=1 if body_index == 0 else None,
            )

        if header_cfg.get("enabled", True):
            even_text = header_cfg.get("even_page_text", "")
            if even_text:
                even_paragraph = section.even_page_header.paragraphs[0]
                even_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                even_paragraph.paragraph_format.first_line_indent = 0
                run = even_paragraph.add_run(even_text)
                set_run_font_cfg(run, header_cfg)
                if header_cfg.get("border_bottom", True):
                    add_header_bottom_border(even_paragraph)

            # Odd pages carry the current chapter title; fall back to the even text.
            odd_text = chapter_title or even_text
            if odd_text:
                odd_paragraph = section.header.paragraphs[0]
                odd_paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                odd_paragraph.paragraph_format.first_line_indent = 0
                run = odd_paragraph.add_run(odd_text)
                set_run_font_cfg(run, header_cfg)
                if header_cfg.get("border_bottom", True):
                    add_header_bottom_border(odd_paragraph)

        if body_page.get("enabled", True):
            for footer in (section.footer.paragraphs[0], section.even_page_footer.paragraphs[0]):
                footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
                footer.paragraph_format.first_line_indent = 0
                add_page_number_field(footer, size_pt=body_page.get("size_pt", 10.5))


def set_run_font_cfg(run, cfg: dict[str, Any]) -> None:
    """Apply a header/footer font configuration to a run."""
    from .ooxml import set_run_font

    set_run_font(run, cfg.get("font_cn", "宋体"), cfg.get("font_en", "Times New Roman"), cfg.get("size_pt", 9.0))


TOC_KEYWORDS = ("摘要", "ABSTRACT", "Abstract", "第", "结论", "参考文献", "附录", "攻读", "致谢", "References", "Appendix")


def style_toc_paragraphs(docx_path: Path, spec: dict[str, Any]) -> None:
    """Restyle TOC entries after a field update has populated them.

    Word regenerates TOC paragraphs from the built-in TOC styles, which rarely
    match a university template.  This pass rewrites indents, fonts, and line
    spacing on the generated entries.
    """
    doc = Document(str(docx_path))
    styles_cfg = spec["paragraph_styles"]
    level1 = styles_cfg.get("toc_level1")
    level2 = styles_cfg.get("toc_level2_and_3")
    if not level1 or not level2:
        return

    for p_elem in doc.element.body.findall(".//" + qn("w:p")):
        text = "".join(t.text or "" for t in p_elem.findall(".//" + qn("w:t"))).strip()
        if not text:
            continue

        pPr = p_elem.find(qn("w:pPr"))
        style_id = ""
        if pPr is not None and pPr.find(qn("w:pStyle")) is not None:
            style_id = pPr.find(qn("w:pStyle")).get(qn("w:val")) or ""
        if style_id.startswith("Heading") or style_id in ("1", "2", "3"):
            continue

        inside_field = False
        cursor = p_elem.getparent()
        while cursor is not None:
            if cursor.tag == qn("w:sdt"):
                inside_field = True
                break
            cursor = cursor.getparent()

        has_tab = (p_elem.find(".//" + qn("w:tab")) is not None) or ("\t" in text)
        is_toc = style_id.startswith("TOC") or (
            inside_field
            and has_tab
            and (any(text.startswith(k) for k in TOC_KEYWORDS) or bool(re.match(r"^\d+(\.\d+)*\s", text)))
        )
        if not is_toc:
            continue

        if pPr is None:
            pPr = OxmlElement("w:pPr")
            p_elem.insert(0, pPr)
        indent = pPr.find(qn("w:ind"))
        if indent is None:
            indent = OxmlElement("w:ind")
            pPr.append(indent)
        spacing = pPr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            pPr.append(spacing)
        spacing.set(qn("w:line"), str(int(level1.get("line_spacing", 1.5) * 240)))
        spacing.set(qn("w:lineRule"), "auto")

        is_level1 = style_id == "TOC1" or any(text.startswith(k) for k in TOC_KEYWORDS)
        is_level3 = style_id == "TOC3" or bool(re.match(r"^\d+\.\d+\.\d+\s", text))
        if is_level1:
            indent.set(qn("w:left"), "0")
            indent.set(qn("w:firstLine"), "0")
            apply_font_to_xml_runs(p_elem, level1["font_cn"], level1["font_en"], level1["size_pt"])
        elif is_level3:
            indent.set(qn("w:left"), "480")
            indent.set(qn("w:firstLine"), "0")
            apply_font_to_xml_runs(p_elem, level2["font_cn"], level2["font_en"], level2["size_pt"])
        else:
            indent.set(qn("w:left"), "240")
            indent.set(qn("w:firstLine"), "0")
            apply_font_to_xml_runs(p_elem, level2["font_cn"], level2["font_en"], level2["size_pt"])

    doc.save(str(docx_path))
