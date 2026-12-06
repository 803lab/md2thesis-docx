"""Low-level python-docx / OOXML helpers: fonts, fields, borders, and settings.

Everything here operates on raw OOXML so it works identically for runs, styles,
and paragraphs that python-docx does not expose (TOC hyperlinks, math runs, …).
"""

from __future__ import annotations

from copy import deepcopy
from typing import Any

from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor

from .config import canonical_cn_font

BLACK = RGBColor(0x00, 0x00, 0x00)


def _set_rfonts(rPr, cn_font: str, en_font: str) -> None:
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), en_font)
    rFonts.set(qn("w:hAnsi"), en_font)
    rFonts.set(qn("w:eastAsia"), canonical_cn_font(cn_font))
    rFonts.set(qn("w:cs"), en_font)


def set_run_font(
    run,
    cn_font: str = "宋体",
    en_font: str = "Times New Roman",
    size_pt: float = 12.0,
    bold: bool = False,
    italic: bool = False,
    color: RGBColor | None = BLACK,
) -> None:
    """Apply CJK + Latin fonts, size, colour, and weight to a python-docx Run."""
    run.font.name = en_font
    if size_pt:
        run.font.size = Pt(size_pt)
    if color is not None:
        run.font.color.rgb = color
    run.bold = bold
    run.italic = italic

    rPr = run._r.get_or_add_rPr()
    if not bold:
        # python-docx leaves a complex-script bold flag behind; Word renders it.
        for bcs in rPr.findall(qn("w:bCs")):
            rPr.remove(bcs)
    _set_rfonts(rPr, cn_font, en_font)


def set_style_font(
    style,
    cn_font: str = "宋体",
    en_font: str = "Times New Roman",
    size_pt: float = 12.0,
    bold: bool = False,
    color: RGBColor | None = BLACK,
) -> None:
    """Apply fonts, size, colour, bold, and language tags to a paragraph Style."""
    style.font.name = en_font
    if size_pt:
        style.font.size = Pt(size_pt)
    if color is not None:
        style.font.color.rgb = color
    style.font.bold = bold

    rPr = style._element.get_or_add_rPr()
    _set_rfonts(rPr, cn_font, en_font)
    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        rPr.append(lang)
    lang.set(qn("w:val"), "en-US")
    lang.set(qn("w:eastAsia"), "zh-CN")


def apply_font_to_xml_runs(p_elem, cn_font: str, en_font: str, size_pt: float) -> None:
    """Apply font and size to every ``<w:r>`` under an XML ``<w:p>`` (e.g. TOC hyperlinks)."""
    sz_half_pt = str(int(round(size_pt * 2)))
    for r_elem in p_elem.findall(".//" + qn("w:r")):
        rPr = r_elem.find(qn("w:rPr"))
        if rPr is None:
            rPr = OxmlElement("w:rPr")
            r_elem.insert(0, rPr)
        _set_rfonts(rPr, cn_font, en_font)
        for tag in ("w:sz", "w:szCs"):
            el = rPr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                rPr.append(el)
            el.set(qn("w:val"), sz_half_pt)


def enable_cjk_paragraph_flags(pPr) -> None:
    """Enable kinsoku line breaking, punctuation overflow, and auto CJK/Latin spacing."""
    for tag in ("w:kinsoku", "w:overflowPunct", "w:autoSpaceDE", "w:autoSpaceDN"):
        if pPr.find(qn(tag)) is None:
            pPr.append(parse_xml(f'<{tag} {nsdecls("w")} w:val="1"/>'))


def configure_document_settings(doc, *, hyphenation: bool = True, math_font: str = "Cambria Math") -> None:
    """Set document-wide OOXML behaviour: math font, justification, hyphenation."""
    settings = doc.settings.element

    compat = settings.find(qn("w:compat"))
    if compat is None:
        compat = OxmlElement("w:compat")
        settings.append(compat)
    # Do not stretch lines that end in a manual line break when justifying.
    if compat.find(qn("w:doNotExpandShiftReturn")) is None:
        compat.append(OxmlElement("w:doNotExpandShiftReturn"))

    if math_font:
        mathPr = settings.find(qn("m:mathPr"))
        if mathPr is None:
            mathPr = OxmlElement("m:mathPr")
            settings.append(mathPr)
        if mathPr.find(qn("m:mathFont")) is None:
            math_font_el = OxmlElement("m:mathFont")
            math_font_el.set(qn("m:val"), math_font)
            mathPr.insert(0, math_font_el)

    if hyphenation:
        # Tight hyphenation zone: long Latin words inside justified CJK text stop
        # producing huge white gaps on the preceding line.
        if settings.find(qn("w:autoHyphenation")) is None:
            settings.append(OxmlElement("w:autoHyphenation"))
        zone = settings.find(qn("w:hyphenationZone"))
        if zone is None:
            zone = OxmlElement("w:hyphenationZone")
            settings.append(zone)
        zone.set(qn("w:val"), "240")


def normalize_numbering_levels(doc, body_cfg: dict[str, Any]) -> None:
    """Rewrite list levels so wrapped lines align under the text, not the bullet."""
    if not (hasattr(doc.part, "numbering_part") and doc.part.numbering_part is not None):
        return
    num_root = doc.part.numbering_part.element
    first_line_twips = str(int(round(body_cfg.get("first_line_indent_pt", 24.0) * 20)))
    size_pt = body_cfg.get("size_pt", 12.0)
    sz_half_pt = str(int(round(size_pt * 2)))
    en_font = body_cfg.get("font_en", "Times New Roman")
    cn_font = body_cfg.get("font_cn", "宋体")

    for lvl in num_root.findall(".//" + qn("w:lvl")):
        suff = lvl.find(qn("w:suff"))
        if suff is None:
            suff = OxmlElement("w:suff")
            lvl_jc = lvl.find(qn("w:lvlJc"))
            if lvl_jc is not None:
                lvl_jc.addnext(suff)
            else:
                lvl.append(suff)
        suff.set(qn("w:val"), "space")

        lpPr = lvl.find(qn("w:pPr"))
        if lpPr is None:
            lpPr = OxmlElement("w:pPr")
            lvl.append(lpPr)
        lind = lpPr.find(qn("w:ind"))
        if lind is None:
            lind = OxmlElement("w:ind")
            lpPr.append(lind)
        lind.attrib.pop(qn("w:hanging"), None)
        lind.set(qn("w:left"), "0")
        lind.set(qn("w:firstLine"), first_line_twips)

        num_fmt = lvl.find(qn("w:numFmt"))
        fmt_val = num_fmt.get(qn("w:val")) if num_fmt is not None else ""
        if fmt_val == "bullet":
            continue
        lrPr = lvl.find(qn("w:rPr"))
        if lrPr is None:
            lrPr = OxmlElement("w:rPr")
            lvl.append(lrPr)
        _set_rfonts(lrPr, cn_font, en_font)
        for tag in ("w:sz", "w:szCs"):
            el = lrPr.find(qn(tag))
            if el is None:
                el = OxmlElement(tag)
                lrPr.append(el)
            el.set(qn("w:val"), sz_half_pt)


def set_page_number_format(section, fmt: str = "decimal", start: int | None = None) -> None:
    """Set page-number format (``upperRoman``, ``decimal``, …) and optional restart."""
    sectPr = section._sectPr
    for old in sectPr.findall(qn("w:pgNumType")):
        sectPr.remove(old)
    pgNumType = OxmlElement("w:pgNumType")
    pgNumType.set(qn("w:fmt"), fmt)
    if start is not None:
        pgNumType.set(qn("w:start"), str(start))
    sectPr.append(pgNumType)


def add_page_number_field(paragraph, size_pt: float = 10.5, cn_font: str = "宋体", en_font: str = "Times New Roman") -> None:
    """Insert a live ``PAGE`` field into a footer paragraph."""
    run = paragraph.add_run()
    set_run_font(run, cn_font=cn_font, en_font=en_font, size_pt=size_pt)
    for xml in (
        '<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"),
        '<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"),
        '<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"),
        '<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"),
    ):
        run._r.append(parse_xml(xml))


def add_header_bottom_border(paragraph) -> None:
    """Draw the single rule that sits under a running header."""
    pPr = paragraph._p.get_or_add_pPr()
    for old in pPr.findall(qn("w:pBdr")):
        pPr.remove(old)
    pPr.append(
        parse_xml(
            f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="1" w:color="000000"/></w:pBdr>'
        )
    )


def add_toc_field(paragraph, levels: str = "1-3", placeholder: str = "") -> None:
    """Insert a ``TOC`` field; Word fills it in on the next field update."""
    begin = paragraph.add_run()
    begin._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="begin" w:dirty="true"/>' % nsdecls("w")))
    begin._r.append(
        parse_xml(
            r'<w:instrText %s xml:space="preserve"> TOC \o "%s" \h \z \u </w:instrText>'
            % (nsdecls("w"), levels)
        )
    )
    begin._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w")))
    if placeholder:
        tip = paragraph.add_run(placeholder)
        set_run_font(tip, cn_font="宋体", size_pt=12.0)
    end = paragraph.add_run()
    end._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w")))


def insert_section_break_before(paragraph, page_setup) -> None:
    """Insert a section break before ``paragraph``, reusing the document page geometry."""
    p_before = paragraph.insert_paragraph_before("")
    pPr = p_before._p.get_or_add_pPr()
    sectPr = OxmlElement("w:sectPr")
    for tag in ("w:pgSz", "w:pgMar", "w:cols", "w:docGrid"):
        element = page_setup.find(qn(tag))
        if element is not None:
            sectPr.append(deepcopy(element))
    pPr.append(sectPr)


# OOXML requires tblPr children in this exact order.  Appending out of order
# makes Word silently ignore the element — which is why a table asked to have
# "no borders" still renders them.
_TBLPR_ORDER = (
    "w:tblStyle",
    "w:tblpPr",
    "w:tblOverlap",
    "w:bidiVisual",
    "w:tblStyleRowBandSize",
    "w:tblStyleColBandSize",
    "w:tblW",
    "w:jc",
    "w:tblCellSpacing",
    "w:tblInd",
    "w:tblBorders",
    "w:shd",
    "w:tblLayout",
    "w:tblCellMar",
    "w:tblLook",
    "w:tblCaption",
    "w:tblDescription",
)


def set_tblpr_child(tblPr, element, tag: str) -> None:
    """Replace (or insert) a ``tblPr`` child at its schema-mandated position."""
    for old in tblPr.findall(qn(tag)):
        tblPr.remove(old)
    successors = _TBLPR_ORDER[_TBLPR_ORDER.index(tag) + 1 :]
    tblPr.insert_element_before(element, *successors)
