"""Structured DOCX blocks: display equations, algorithm boxes, and three-line tables."""

from __future__ import annotations

import re
from typing import Any

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Emu, Pt, Twips

from .ooxml import set_run_font, set_tblpr_child

EQ_TABLE_TAG = "__EQ_TABLE__"
ALGO_TABLE_TAG = "__ALGO_TABLE__"


def _mark_table(table, tag: str) -> None:
    set_tblpr_child(table._tbl.tblPr, parse_xml(f'<w:tblCaption {nsdecls("w")} w:val="{tag}"/>'), "w:tblCaption")


def _detach_table_style(table) -> None:
    """Make a table genuinely invisible: no style, no bands, no header rule.

    Three things conspire to draw rules around a "borderless" table:

    * Pandoc's reference document applies the ``Table`` style to every table;
    * Word ignores an all-``none`` ``tblBorders`` block and, on save, drops it;
    * ``tblLook/@firstRow`` makes Word draw a rule under the header row even
      when the borders are ``nil``.

    Clearing the style and zeroing ``tblLook`` removes all three sources.
    """
    tblPr = table._tbl.tblPr
    for style in tblPr.findall(qn("w:tblStyle")):
        tblPr.remove(style)
    set_tblpr_child(
        tblPr,
        parse_xml(
            f'<w:tblLook {nsdecls("w")} w:val="0000" w:firstRow="0" w:lastRow="0" '
            'w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="0"/>'
        ),
        "w:tblLook",
    )


def _is_special_table(table) -> bool:
    marker = table._tbl.tblPr.find(qn("w:tblCaption"))
    return marker is not None and marker.get(qn("w:val")) in (EQ_TABLE_TAG, ALGO_TABLE_TAG)


def convert_equations_to_numbered_boxes(doc, spec: dict[str, Any]) -> None:
    """Turn a display equation followed by ``[[EQNUM:(3.1)]]`` into a 1x3 borderless table.

    The table layout is what makes the equation number flush right while the
    equation itself stays optically centred — the standard approach in Chinese
    theses, and the only one that survives Word's own equation editor.
    """
    cfg = spec["paragraph_styles"].get("equation", {})
    number_size = cfg.get("number_size_pt", 12.0)

    section = doc.sections[-1]
    content_width = Emu(
        section.page_width - section.left_margin - section.right_margin - (section.gutter or 0)
    ).twips

    paragraphs = list(doc.paragraphs)
    index = 0
    while index < len(paragraphs) - 1:
        paragraph = paragraphs[index]
        following = paragraphs[index + 1]
        next_text = following.text.strip()
        math_paras = paragraph._p.findall(qn("m:oMathPara"))
        match = re.match(r"^\[\[EQNUM:(\([^\]]+\))\]\]\s*(.*)$", next_text, flags=re.DOTALL)

        if not (math_paras and match):
            index += 1
            continue

        equation_number = match.group(1)
        remainder = match.group(2).strip()

        number_width = max(1000, 120 * len(equation_number) + 200)
        math_text = "".join(node.text or "" for math in math_paras for node in math.iter(qn("m:t")))
        is_wide = len(math_text) > 45 or any(math.findall(".//" + qn("m:eqArr")) for math in math_paras)
        widths = (
            [content_width - number_width, number_width]
            if is_wide
            else [number_width, content_width - 2 * number_width, number_width]
        )

        table = doc.add_table(rows=1, cols=len(widths))
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        _mark_table(table, EQ_TABLE_TAG)
        _detach_table_style(table)
        table.autofit = False

        table_width = table._tbl.tblPr.find(qn("w:tblW"))
        table_width.set(qn("w:w"), str(content_width))
        table_width.set(qn("w:type"), "dxa")
        set_tblpr_child(
            table._tbl.tblPr,
            parse_xml(
                f'<w:tblBorders {nsdecls("w")}>'
                '<w:top w:val="nil"/><w:bottom w:val="nil"/><w:left w:val="nil"/>'
                '<w:right w:val="nil"/><w:insideH w:val="nil"/><w:insideV w:val="nil"/>'
                "</w:tblBorders>"
            ),
            "w:tblBorders",
        )
        set_tblpr_child(
            table._tbl.tblPr,
            parse_xml(
                f'<w:tblCellMar {nsdecls("w")}>'
                '<w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/>'
                "</w:tblCellMar>"
            ),
            "w:tblCellMar",
        )

        row = table.rows[0]
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))

        for column, cell, width in zip(table.columns, row.cells, widths):
            column.width = cell.width = Twips(width)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            cell_paragraph = cell.paragraphs[0]
            cell_paragraph.paragraph_format.space_before = Pt(4)
            cell_paragraph.paragraph_format.space_after = Pt(4)
            cell_paragraph.paragraph_format.line_spacing = 1.0
            properties = cell_paragraph._p.get_or_add_pPr()
            properties.get_or_add_ind().set(qn("w:firstLineChars"), "0")
            properties.ind.set(qn("w:firstLine"), "0")
            properties.insert_element_before(
                parse_xml(f'<w:snapToGrid {nsdecls("w")} w:val="0"/>'), "w:spacing"
            )

        math_paragraph = row.cells[-2].paragraphs[0]
        math_paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT if is_wide else WD_ALIGN_PARAGRAPH.CENTER
        for math_para in math_paras:
            math_properties = math_para.find(qn("m:oMathParaPr"))
            if math_properties is None:
                math_properties = parse_xml(f'<m:oMathParaPr {nsdecls("m")}/>')
                math_para.insert(0, math_properties)
            alignment = math_properties.find(qn("m:jc"))
            if alignment is None:
                alignment = parse_xml(f'<m:jc {nsdecls("m")}/>')
                math_properties.append(alignment)
            alignment.set(qn("m:val"), "left" if is_wide else "center")
            math_paragraph._p.append(math_para)

        number_cell = row.cells[-1]
        number_cell._tc.get_or_add_tcPr().insert_element_before(
            parse_xml(f'<w:noWrap {nsdecls("w")}/>'), "w:vAlign"
        )
        number_paragraph = number_cell.paragraphs[0]
        number_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        run = number_paragraph.add_run(equation_number)
        set_run_font(run, "宋体", "Times New Roman", number_size, False)

        paragraph._p.addprevious(table._tbl)
        paragraph._p.getparent().remove(paragraph._p)

        if remainder:
            for run in following.runs:
                if "[[EQNUM:" in run.text:
                    run.text = re.sub(r"^\[\[EQNUM:\([^\]]+\)\]\]\s*", "", run.text)
                    break
            index += 1
        else:
            following._p.getparent().remove(following._p)
            index += 2


def _add_algorithm_runs(paragraph, text: str, bold_line: bool = False, size_pt: float = 10.5) -> None:
    """Render pseudocode with italic identifiers and real sub/superscripts."""
    token_re = re.compile(
        r"([A-Za-z\u0370-\u03ff\u0177\u00c0-\u024f][\u0300-\u036f]*)"
        r"(?:_([A-Za-z0-9\u0370-\u03ff\u0300-\u036f]+))?"
        r"(?:\^([A-Za-z0-9]+))?"
    )
    position = 0
    for match in token_re.finditer(text):
        has_script = bool(match.group(2) or match.group(3))
        base = match.group(1)
        single_variable = base in ("t", "F", "S", "T") and match.start() > 0 and text[match.start() - 1] in " 特征集合"
        if not has_script and not single_variable:
            continue
        if match.start() > position:
            run = paragraph.add_run(text[position : match.start()])
            set_run_font(run, "宋体", "Times New Roman", size_pt, bold_line)
        base_run = paragraph.add_run(base)
        set_run_font(base_run, "宋体", "Times New Roman", size_pt, bold_line)
        base_run.italic = True
        if match.group(2):
            sub = paragraph.add_run(match.group(2))
            set_run_font(sub, "宋体", "Times New Roman", size_pt, bold_line)
            sub.font.subscript = True
        if match.group(3):
            sup = paragraph.add_run(match.group(3))
            set_run_font(sup, "宋体", "Times New Roman", size_pt, bold_line)
            sup.font.superscript = True
        position = match.end()
    if position < len(text):
        run = paragraph.add_run(text[position:])
        set_run_font(run, "宋体", "Times New Roman", size_pt, bold_line)


def convert_algorithm_blocks(doc, spec: dict[str, Any]) -> None:
    """Turn ``[ALGO_START]`` … ``[ALGO_END]`` into a three-line algorithm box."""
    cfg = spec["paragraph_styles"].get("algorithm", {})
    size_pt = cfg.get("size_pt", 10.5)
    title_font = cfg.get("title_font_cn", "黑体")
    line_spacing = cfg.get("line_spacing", 1.25)

    paragraphs = list(doc.paragraphs)
    index = 0
    while index < len(paragraphs):
        if paragraphs[index].text.strip() != "[ALGO_START]":
            index += 1
            continue

        end = index + 1
        body_lines: list[str] = []
        while end < len(paragraphs) and paragraphs[end].text.strip() != "[ALGO_END]":
            if paragraphs[end].text.strip():
                body_lines.append(paragraphs[end].text.rstrip())
            end += 1

        if end >= len(paragraphs) or not body_lines:
            index += 1
            continue

        # Title line, e.g. "算法 3.1  训练流程". The double space after the number
        # is the author's gutter; keep it rather than collapsing to one.
        title = re.sub(r"\s+", " ", body_lines[0].strip()) if body_lines else ""
        title = re.sub(r"^(算法\s*[0-9.]+)\s+", r"\1  ", title)
        rest = body_lines[1:]

        table = doc.add_table(rows=2, cols=1)
        _mark_table(table, ALGO_TABLE_TAG)
        _detach_table_style(table)
        table.autofit = False
        set_tblpr_child(
            table._tbl.tblPr,
            parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'),
            "w:tblLayout",
        )
        set_tblpr_child(
            table._tbl.tblPr,
            parse_xml(
                f'<w:tblBorders {nsdecls("w")}>'
                '<w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
                '<w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
                '<w:insideH w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
                '<w:left w:val="nil"/><w:right w:val="nil"/><w:insideV w:val="nil"/>'
                "</w:tblBorders>"
            ),
            "w:tblBorders",
        )

        if table._tbl.tblGrid is not None:
            for column in table._tbl.tblGrid.findall(qn("w:gridCol")):
                column.set(qn("w:w"), "9072")
        for row in table.rows:
            row.cells[0]._tc.get_or_add_tcPr().append(
                parse_xml(f'<w:tcW {nsdecls("w")} w:w="9072" w:type="dxa"/>')
            )

        head = table.rows[0].cells[0].paragraphs[0]
        head.alignment = WD_ALIGN_PARAGRAPH.LEFT
        head.paragraph_format.first_line_indent = Pt(0)
        head.paragraph_format.space_before = Pt(3)
        head.paragraph_format.space_after = Pt(3)
        head_run = head.add_run(title)
        set_run_font(head_run, title_font, "Times New Roman", size_pt, True)

        cell = table.rows[1].cells[0]
        cell.paragraphs[0].text = ""
        for line_index, line in enumerate(rest):
            paragraph = cell.paragraphs[0] if line_index == 0 else cell.add_paragraph()
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            paragraph.paragraph_format.line_spacing = line_spacing
            paragraph.paragraph_format.space_before = Pt(1)
            paragraph.paragraph_format.space_after = Pt(1)
            if line.startswith("[SUB]"):
                cleaned = "• " + line[len("[SUB]") :].lstrip()
                paragraph.paragraph_format.left_indent = Pt(28)
                paragraph.paragraph_format.first_line_indent = Pt(-10)
            else:
                cleaned = re.sub(r"^\[(\d+)\]\s+", r"\1. ", line)
                paragraph.paragraph_format.left_indent = Pt(0)
                paragraph.paragraph_format.first_line_indent = Pt(0)
            _add_algorithm_runs(paragraph, cleaned, bold_line=bool(re.match(r"^\d+\.\s", cleaned)), size_pt=size_pt)

        paragraphs[index]._p.addprevious(table._tbl)
        for offset in range(index, end + 1):
            paragraphs[offset]._p.getparent().remove(paragraphs[offset]._p)
        index = end + 1


def style_tables(doc, spec: dict[str, Any], column_widths: tuple[int, ...] | None = None) -> None:
    """Apply academic three-line table formatting to every data table."""
    cfg = spec["paragraph_styles"]["figure_and_table_text"]
    for table in doc.tables:
        if _is_special_table(table):
            continue

        table.autofit = False
        tblPr = table._tbl.tblPr
        set_tblpr_child(
            tblPr,
            parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'),
            "w:tblLayout",
        )
        set_tblpr_child(
            tblPr,
            parse_xml(
                f'<w:tblBorders {nsdecls("w")}>'
                '<w:top w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
                '<w:bottom w:val="single" w:sz="12" w:space="0" w:color="000000"/>'
                '<w:insideH w:val="nil"/><w:left w:val="nil"/><w:right w:val="nil"/><w:insideV w:val="nil"/>'
                "</w:tblBorders>"
            ),
            "w:tblBorders",
        )

        widths = column_widths if column_widths and len(column_widths) == len(table.columns) else None
        if widths and table._tbl.tblGrid is not None:
            for grid_index, column in enumerate(table._tbl.tblGrid.findall(qn("w:gridCol"))):
                column.set(qn("w:w"), str(widths[grid_index]))

        for row_index, row in enumerate(table.rows):
            row_properties = row._tr.get_or_add_trPr()
            row_properties.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
            if row_index == 0:
                row_properties.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))

            for cell_index, cell in enumerate(row.cells):
                if widths:
                    tcPr = cell._tc.get_or_add_tcPr()
                    for old in tcPr.findall(qn("w:tcW")):
                        tcPr.remove(old)
                    tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{widths[cell_index]}" w:type="dxa"/>'))

                if row_index == 0:
                    cell._tc.get_or_add_tcPr().append(
                        parse_xml(
                            f'<w:tcBorders {nsdecls("w")}>'
                            '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="000000"/>'
                            "</w:tcBorders>"
                        )
                    )

                for paragraph in cell.paragraphs:
                    paragraph.alignment = (
                        WD_ALIGN_PARAGRAPH.CENTER
                        if (row_index == 0 or cell_index % 2 == 0)
                        else WD_ALIGN_PARAGRAPH.LEFT
                    )
                    paragraph.paragraph_format.first_line_indent = Pt(0)
                    paragraph.paragraph_format.line_spacing = cfg.get("line_spacing", 1.15)
                    paragraph.paragraph_format.space_before = Pt(2)
                    paragraph.paragraph_format.space_after = Pt(2)
                    if len(table.rows) <= 8 and row_index < len(table.rows) - 1:
                        paragraph.paragraph_format.keep_with_next = True
                    for run in paragraph.runs:
                        set_run_font(
                            run,
                            cn_font=cfg["font_cn"],
                            en_font=cfg["font_en"],
                            size_pt=cfg["size_pt"],
                            bold=(row_index == 0),
                        )
