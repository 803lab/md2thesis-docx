"""Reuse a university-supplied template's front pages (cover, declarations, …).

The template DOCX shipped by most graduate schools is a *document*, not a Word
template: its cover and declaration pages contain sample metadata.  Rather than
rebuilding those pages (which never matches the official artwork), this module
copies the blocks verbatim from the template and rewrites only the sample text
listed in ``template.placeholders``.
"""

from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from typing import Any

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


class TemplateError(Exception):
    """Raised when the reference template cannot be read as expected."""


def _block_text(block) -> str:
    return "".join(block.xpath(".//w:t/text()")).strip()


def _collect_front_pages(template, stop_at: str) -> list[Any]:
    """Return every body block before the first paragraph reading ``stop_at``."""
    blocks: list[Any] = []
    for block in template.element.body:
        if _block_text(block) == stop_at:
            break
        blocks.append(deepcopy(block))
    else:
        raise TemplateError(
            f"Could not find a paragraph reading {stop_at!r} in the template. "
            "Set `template.stop_at` to the heading that begins your main content "
            "(for example 摘要, Abstract, or Introduction)."
        )
    return blocks


def _drop_bookmarks(blocks: list[Any]) -> None:
    for block in blocks:
        for bookmark in block.xpath(".//w:bookmarkStart | .//w:bookmarkEnd"):
            bookmark.getparent().remove(bookmark)


def _set_placeholder_text(node, value: str) -> None:
    first, *remaining = value.split("\n")
    node.text = first
    node.set(qn("xml:space"), "preserve")
    anchor = node
    for line in remaining:
        line_break = OxmlElement("w:br")
        text = OxmlElement("w:t")
        text.set(qn("xml:space"), "preserve")
        text.text = line
        anchor.addnext(line_break)
        line_break.addnext(text)
        anchor = text


def _replace_text_in_block(block, mapping: dict[str, str]) -> None:
    """Replace placeholder text inside ``w:t`` nodes and text boxes."""
    text_nodes = list(block.iter(qn("w:t")))
    replaced = set()
    for paragraph in block.iter(qn("w:p")):
        nodes = list(paragraph.findall(f"./{qn('w:r')}/{qn('w:t')}"))
        if not nodes:
            continue
        value = "".join(node.text or "" for node in nodes).rstrip()
        if len(nodes) > 1 and value in mapping:
            _set_placeholder_text(nodes[0], mapping[value])
            for node in nodes[1:]:
                node.text = ""
            replaced.update(nodes)
    for node in text_nodes:
        if node in replaced:
            continue
        value = (node.text or "").rstrip()
        if value in mapping:
            _set_placeholder_text(node, mapping[value])


def _clear_field_dates(blocks: list[Any]) -> None:
    """Remove cached ``w:fullDate`` so Word re-renders the date field on open."""
    for block in blocks:
        for date in block.xpath(".//w:sdtPr/w:date"):
            date.attrib.pop(qn("w:fullDate"), None)


def _relax_declaration_spacing(blocks: list[Any]) -> None:
    """Tighten the fixed line spacing Word templates use on declaration pages."""
    in_declarations = False
    for block in blocks:
        text = _block_text(block)
        if "声明" in text and "独创性" not in text:
            in_declarations = True
        if not in_declarations:
            continue
        paragraph_properties = block.get_or_add_pPr()
        spacing = paragraph_properties.get_or_add_spacing()
        if not text:
            spacing.attrib.clear()
        if not text or spacing.get(qn("w:line")) == "560":
            spacing.set(qn("w:line"), "120" if not text else "480")
            spacing.set(qn("w:lineRule"), "exact")
        if paragraph_properties.find(qn("w:snapToGrid")) is None:
            no_grid = OxmlElement("w:snapToGrid")
            paragraph_properties.insert_element_before(no_grid, "w:spacing")
            no_grid.set(qn("w:val"), "0")


def _drop_trailing_page_numbering(blocks: list[Any]) -> None:
    """The front pages must not carry a page-number restart into the body."""
    if not blocks:
        return
    last_section = blocks[-1].find("./" + qn("w:pPr") + "/" + qn("w:sectPr"))
    if last_section is None:
        return
    numbering = last_section.find(qn("w:pgNumType"))
    if numbering is not None:
        last_section.remove(numbering)


def _port_headers_and_footers(template, doc, blocks: list[Any]) -> None:
    """Copy template header/footer parts and re-point relationship ids at the copies."""
    for rel in template.part.rels.values():
        if rel.reltype in (RT.GLOSSARY_DOCUMENT, RT.CUSTOM_XML):
            doc.part.relate_to(rel.target_part, rel.reltype)

    copied: dict[str, str] = {}
    for block in blocks:
        for section in block.xpath("./w:pPr/w:sectPr"):
            for reference in section.xpath("./w:headerReference | ./w:footerReference"):
                source_id = reference.get(qn("r:id"))
                if source_id not in copied:
                    relationship = template.part.rels[source_id]
                    is_header = relationship.reltype == RT.HEADER
                    target_part, target_id = (
                        doc.part.add_header_part() if is_header else doc.part.add_footer_part()
                    )
                    if any(relationship.target_part.rels.values()):
                        raise TemplateError(
                            "Template headers/footers contain images or hyperlinks, which this "
                            "version cannot port. Remove them from the template, or set "
                            "`template.include_front_pages: false`."
                        )
                    for child in list(target_part.element):
                        target_part.element.remove(child)
                    target_part.element.extend(deepcopy(list(relationship.target_part.element)))
                    copied[source_id] = target_id
                reference.set(qn("r:id"), copied[source_id])


def add_template_front_pages(
    doc,
    template_path: Path,
    placeholders: dict[str, str],
    stop_at: str = "摘要",
    expected_sections: int = 0,
    relax_declaration_spacing: bool = True,
) -> None:
    """Prepend the template's cover and declaration pages to ``doc``."""
    template = Document(str(template_path))
    blocks = _collect_front_pages(template, stop_at)
    if not blocks:
        raise TemplateError(f"No front pages found in {template_path} before {stop_at!r}.")

    section_count = sum(len(block.xpath("./w:pPr/w:sectPr")) for block in blocks)
    if expected_sections and section_count != expected_sections:
        raise TemplateError(
            f"Expected {expected_sections} section breaks in the template front pages, found "
            f"{section_count}. Check `template.stop_at` or set `template.expected_sections: 0` "
            "to disable this check."
        )

    _drop_bookmarks(blocks)
    _clear_field_dates(blocks)

    if placeholders:
        for block in blocks:
            _replace_text_in_block(block, placeholders)

    if relax_declaration_spacing:
        _relax_declaration_spacing(blocks)
    _drop_trailing_page_numbering(blocks)
    _port_headers_and_footers(template, doc, blocks)

    anchor = doc.element.body[0]
    for block in blocks:
        anchor.addprevious(block)
