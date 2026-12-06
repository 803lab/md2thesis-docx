"""Paragraph-level typography: headings, body prose, captions, figures, citations, CJK spacing.

All values come from the format spec, so the same code renders a GB/T-style
Chinese thesis, an APA-style English thesis, or an IEEE conference paper.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt

from .ooxml import add_toc_field, enable_cjk_paragraph_flags, set_run_font

CJK_CLASS = r"\u3400-\u4dbf\u4e00-\u9fff\u3000-\u303f\uff00-\uffef"
_CJK_BEFORE_RE = re.compile(rf"([{CJK_CLASS}])[ \t]+([A-Za-z0-9(\[\]\"'‘“+\-±×÷=<>%])")
_CJK_AFTER_RE = re.compile(rf"([A-Za-z0-9)\]\.,!?:;\"'’”%+\-])[ \t]+([{CJK_CLASS}])")
_CJK_CJK_RE = re.compile(rf"([{CJK_CLASS}])[ \t]+([{CJK_CLASS}])")


def _is_cjk(ch: str) -> bool:
    return bool(ch and re.match(f"[{CJK_CLASS}]", ch))


def clean_cjk_latin_spaces(paragraph) -> None:
    """Remove redundant ASCII spaces at CJK <-> Latin/digit boundaries.

    Chinese typesetting does not put a space between 中文 and Latin text, but
    Markdown authors (and Pandoc) often leave one behind.  Word also applies its
    own optical spacing via ``autoSpaceDE``/``autoSpaceDN``, so leftover literal
    spaces double the gap.
    """
    p_elem = paragraph._p
    items: list[tuple[str, Any]] = []

    for child in p_elem:
        if child.tag == qn("w:r"):
            for t_el in child.findall(qn("w:t")):
                if not t_el.text:
                    continue
                text = t_el.text
                # Preserve a leading "1. " list marker: it is structural, not spacing.
                lead = re.match(r"^(\d+\.\s+)(.*)$", text) if not items else None
                prefix, body = (lead.group(1), lead.group(2)) if lead else ("", text)
                body = _CJK_BEFORE_RE.sub(r"\1\2", body)
                body = _CJK_AFTER_RE.sub(r"\1\2", body)
                body = _CJK_CJK_RE.sub(r"\1\2", body)
                t_el.text = prefix + body
                t_el.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                items.append(("t", t_el))
        elif child.tag == qn("m:oMath"):
            items.append(("math", child))

    for i in range(len(items) - 1):
        kind_a, a = items[i]
        kind_b, b = items[i + 1]
        if kind_a == "t" and kind_b == "t":
            ta, tb = a.text or "", b.text or ""
            if ta.endswith(" ") and tb and (_is_cjk(tb[0]) or _is_cjk(ta.rstrip(" ")[-1:] or "")):
                if not (i == 0 and re.fullmatch(r"\d+\.\s+", ta)):
                    a.text = ta.rstrip(" ")
            elif tb.startswith(" ") and ta and (_is_cjk(ta[-1]) or _is_cjk(tb.lstrip(" ")[:1] or "")):
                b.text = tb.lstrip(" ")
        elif kind_a == "t" and kind_b == "math":
            ta = a.text or ""
            if ta.endswith(" ") and _is_cjk(ta.rstrip(" ")[-1:] or ""):
                a.text = ta.rstrip(" ")
        elif kind_a == "math" and kind_b == "t":
            tb = b.text or ""
            if tb.startswith(" ") and _is_cjk(tb.lstrip(" ")[:1] or ""):
                b.text = tb.lstrip(" ")


def _compile_marker_pattern(marker: str) -> re.Pattern[str]:
    """Build a regex from a marker template such as ``[[CITE:{list}]]``.

    The literal parts are escaped individually so brackets inside the template
    (and inside the captured group) never corrupt the resulting pattern.
    """
    if "{list}" not in marker:
        raise ValueError(f"citation marker must contain {{list}}: {marker!r}")
    prefix, _, suffix = marker.partition("{list}")
    return re.compile(re.escape(prefix) + r"(?P<list>[^\]]+)" + re.escape(suffix))


def replace_citation_markers(paragraph, marker_pattern: str, size_pt: float, cn_font: str, en_font: str) -> None:
    """Replace ``[[CITE:1-3]]`` markers with superscript ``[1-3]`` runs.

    Runs are inserted in document order next to the anchor run so that adjacent
    ``<m:oMath>`` elements are not displaced (a known python-docx pitfall when
    rebuilding paragraph text).
    """
    regex = _compile_marker_pattern(marker_pattern)
    p_elem = paragraph._p

    # Pandoc frequently splits a single marker across adjacent runs (for example
    # "…进展[[CITE:1," + " 2]]。"), so merge neighbours that together form one.
    children = list(p_elem)
    for idx in range(len(children) - 1, 0, -1):
        cur, prev = children[idx], children[idx - 1]
        if cur.tag != qn("w:r") or prev.tag != qn("w:r"):
            continue
        if not all(c.tag in (qn("w:rPr"), qn("w:t")) for c in cur):
            continue
        if not all(c.tag in (qn("w:rPr"), qn("w:t")) for c in prev):
            continue
        t_prev, t_cur = prev.find(qn("w:t")), cur.find(qn("w:t"))
        if t_prev is None or t_cur is None:
            continue
        text_prev, text_cur = t_prev.text or "", t_cur.text or ""
        # Only merge when an unfinished marker is involved: a "[[CITE:" with no
        # closing "]]" on its right, or a stray "]]" with no opener on its left.
        unfinished = "CITE" in text_prev and "]]" not in text_prev
        first_close = text_cur.find("]]")
        first_open = text_cur.find("[[")
        orphaned = first_close != -1 and (first_open == -1 or first_close < first_open)
        if unfinished or orphaned:
            t_prev.text = text_prev + text_cur
            t_prev.set(qn("xml:space"), "preserve")
            p_elem.remove(cur)

    for run in list(paragraph.runs):
        text = run.text
        if "[[" not in text or "CITE" not in text:
            continue
        segments: list[tuple[str, bool, bool]] = []
        position = 0
        for match in regex.finditer(text):
            if match.start() > position:
                segments.append((text[position : match.start()], bool(run.bold), False))
            segments.append((f"[{match.group('list')}]", False, True))
            position = match.end()
        if position < len(text):
            segments.append((text[position:], bool(run.bold), False))

        anchor = run._r
        for chunk, is_bold, is_superscript in segments:
            if not chunk:
                continue
            new_run = paragraph.add_run(chunk)
            set_run_font(new_run, cn_font, en_font, size_pt, is_bold)
            if is_superscript:
                new_run.font.superscript = True
            anchor.addnext(new_run._r)
            anchor = new_run._r
        run._r.getparent().remove(run._r)


def _clear_paragraph(paragraph) -> None:
    """Remove every run from a paragraph before rebuilding it.

    ``paragraph.text = ""`` leaves the original ``<w:r>`` elements in place with
    empty ``<w:t>`` children.  Those empty runs carry no ``rPr``, and Word uses
    the first run's formatting when it rewrites a paragraph — so the rebuilt runs
    that follow lose their explicit font size on the next save.
    """
    for child in list(paragraph._p):
        if child.tag in (qn("w:r"), qn("w:hyperlink")):
            paragraph._p.remove(child)


def _caption_text(text: str, settings: dict[str, Any]) -> str:
    spaces = int(settings.get("spaces_after_number", 2))
    return re.sub(r"^([图表]\s*\d+(?:\.\d+)?)\s+", lambda m: m.group(1) + " " * spaces, text)


def _format_figure_marker(paragraph, text: str, assets_dir: Path, spec: dict[str, Any], width_mm: float) -> None:
    inner = text[len("[FIGURE:") : -1]
    filename, _, caption = inner.partition("|")
    image_path = assets_dir / filename.strip()
    styles = spec["paragraph_styles"]
    _clear_paragraph(paragraph)

    if image_path.is_file():
        holder = paragraph.insert_paragraph_before("")
        holder.alignment = WD_ALIGN_PARAGRAPH.CENTER
        holder.paragraph_format.first_line_indent = Pt(0)
        holder.paragraph_format.space_before = Pt(6)
        holder.paragraph_format.space_after = Pt(2)
        holder.paragraph_format.line_spacing = 1.0
        holder.paragraph_format.keep_with_next = True
        holder.paragraph_format.keep_together = True
        holder._p.get_or_add_pPr().get_or_add_ind().set(qn("w:firstLineChars"), "0")
        holder.add_run().add_picture(str(image_path), width=Mm(width_mm))

    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    paragraph.paragraph_format.first_line_indent = Pt(0)
    paragraph.paragraph_format.space_before = Pt(2)
    paragraph.paragraph_format.space_after = Pt(8)
    paragraph.paragraph_format.line_spacing = 1.0
    cfg = styles["figure_caption"]
    run = paragraph.add_run(_caption_text(caption.strip(), cfg))
    set_run_font(run, cfg["font_cn"], cfg["font_en"], cfg["size_pt"], cfg.get("bold", False))


def _format_keyword_marker(paragraph, text: str, is_cn: bool, spec: dict[str, Any]) -> None:
    prefix, separator = ("[KW_CN]", "：") if is_cn else ("[KW_EN]", ":")
    payload = text.replace(prefix, "", 1)
    label, _, values = payload.partition(separator)
    styles = spec["paragraph_styles"]
    _clear_paragraph(paragraph)
    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    fmt = paragraph.paragraph_format
    fmt.left_indent = Pt(0)
    fmt.right_indent = Pt(0)
    fmt.first_line_indent = Pt(0)
    paragraph._p.get_or_add_pPr().get_or_add_ind().set(qn("w:firstLineChars"), "0")
    fmt.space_before = Pt(12)
    fmt.space_after = Pt(0)
    fmt.line_spacing = 1.5

    if is_cn:
        cfg = styles["abstract_cn_keywords"]
        head = paragraph.add_run(label + "：")
        set_run_font(head, cfg["font_cn"], cfg["font_en"], cfg["size_pt"], True)
        body = paragraph.add_run(values)
        set_run_font(body, "宋体", "Times New Roman", cfg["size_pt"], False)
    else:
        cfg = styles["abstract_en_keywords"]
        head = paragraph.add_run(label + ":")
        set_run_font(head, "Times New Roman", cfg["font_en"], cfg["size_pt"], True)
        body = paragraph.add_run(values)
        set_run_font(body, "Times New Roman", cfg["font_en"], cfg["size_pt"], False)


def style_paragraphs(doc, spec: dict[str, Any], assets_dir: Path, config) -> None:
    """Apply spec-driven styles to every paragraph in the document."""
    styles = spec["paragraph_styles"]
    body_cfg = styles["body_text"]
    citation_pattern = config.citation_marker
    in_references = False
    in_abstract_en = False
    in_algorithm = False

    for paragraph in list(doc.paragraphs):
        style_name = paragraph.style.name if paragraph.style else ""
        text = paragraph.text.strip()

        # Algorithm pseudocode is converted into a table later; rewriting its
        # spacing here would break the [n] markers and the title's gutter.
        if text == "[ALGO_START]":
            in_algorithm = True
            continue
        if text == "[ALGO_END]":
            in_algorithm = False
            continue
        if in_algorithm:
            continue

        # Section-break paragraphs must stay invisible and zero-height.
        if paragraph._p.find("./" + qn("w:pPr") + "/" + qn("w:sectPr")) is not None:
            fmt = paragraph.paragraph_format
            fmt.space_before = Pt(0)
            fmt.space_after = Pt(0)
            fmt.line_spacing = Pt(1)
            fmt.keep_with_next = False
            fmt.keep_together = False
            fmt.widow_control = False
            no_grid = OxmlElement("w:snapToGrid")
            no_grid.set(qn("w:val"), "0")
            paragraph._p.pPr.insert_element_before(no_grid, "w:spacing")
            continue

        if text == "[TOC_HEADING]目录":
            _clear_paragraph(paragraph)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            fmt = paragraph.paragraph_format
            fmt.page_break_before = True
            fmt.line_spacing = 1.0
            fmt.space_before = Pt(24)
            fmt.space_after = Pt(18)
            fmt.first_line_indent = Pt(0)
            cfg = styles["toc_title"]
            run = paragraph.add_run("目录")
            set_run_font(run, cfg["font_cn"], "Times New Roman", cfg["size_pt"], True)
            continue

        if text == "[TOC_PLACEHOLDER]":
            _clear_paragraph(paragraph)
            paragraph.paragraph_format.first_line_indent = Pt(0)
            add_toc_field(paragraph, placeholder="（正在生成目录 / generating contents…）")
            continue

        if text.startswith("[FIGURE:"):
            _format_figure_marker(paragraph, text, assets_dir, spec, config.figure_width_mm)
            continue

        if text.startswith("[TABLE_CAPTION]"):
            caption = text.replace("[TABLE_CAPTION]", "", 1)
            _clear_paragraph(paragraph)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            fmt = paragraph.paragraph_format
            fmt.first_line_indent = Pt(0)
            fmt.space_before = Pt(8)
            fmt.space_after = Pt(4)
            fmt.line_spacing = 1.0
            fmt.keep_with_next = True
            cfg = styles["table_caption"]
            run = paragraph.add_run(_caption_text(caption, cfg))
            set_run_font(run, cfg["font_cn"], cfg["font_en"], cfg["size_pt"], cfg.get("bold", False))
            continue

        if text.startswith("[KW_CN]"):
            _format_keyword_marker(paragraph, text, True, spec)
            continue

        if text.startswith("[KW_EN]"):
            _format_keyword_marker(paragraph, text, False, spec)
            continue

        if style_name == "Heading 1":
            in_references = text == "参考文献"
            # The English-abstract body style only applies until the next
            # Heading 1; without this reset every later chapter inherits it.
            in_abstract_en = text.upper() == "ABSTRACT"
            cfg = styles["chapter_title"]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            fmt = paragraph.paragraph_format
            fmt.page_break_before = bool(cfg.get("page_break_before", True)) and text != "摘要"
            fmt.line_spacing = cfg.get("line_spacing", 1.0)
            fmt.space_before = Pt(cfg.get("space_before_pt", 24))
            fmt.space_after = Pt(cfg.get("space_after_pt", 18))
            fmt.left_indent = Pt(0)
            fmt.first_line_indent = Pt(0)
            for run in paragraph.runs:
                set_run_font(run, cfg["font_cn"], cfg["font_en"], cfg["size_pt"], cfg.get("bold", True))

        elif style_name == "Heading 2":
            cfg = styles["section_title"]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            fmt = paragraph.paragraph_format
            fmt.line_spacing = cfg.get("line_spacing", 1.0)
            fmt.space_before = Pt(cfg.get("space_before_pt", 18))
            fmt.space_after = Pt(cfg.get("space_after_pt", 12))
            fmt.left_indent = Pt(0)
            fmt.first_line_indent = Pt(0)
            for run in paragraph.runs:
                set_run_font(run, cfg["font_cn"], cfg["font_en"], cfg["size_pt"], cfg.get("bold", True))

        elif style_name == "Heading 3":
            cfg = styles["subsection_title"]
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT
            fmt = paragraph.paragraph_format
            fmt.line_spacing = cfg.get("line_spacing", 1.0)
            fmt.space_before = Pt(cfg.get("space_before_pt", 6))
            fmt.space_after = Pt(cfg.get("space_after_pt", 6))
            fmt.left_indent = Pt(0)
            fmt.first_line_indent = Pt(0)
            for run in paragraph.runs:
                set_run_font(run, cfg["font_cn"], cfg["font_en"], cfg["size_pt"], cfg.get("bold", True))

        else:
            fmt = paragraph.paragraph_format
            fmt.line_spacing = body_cfg.get("line_spacing", 1.5)
            fmt.space_before = Pt(body_cfg.get("space_before_pt", 0))
            fmt.space_after = Pt(body_cfg.get("space_after_pt", 0))

            if in_references and re.match(r"^\[\d+\]", text):
                cfg = styles["bibliography_entry"]
                hanging = cfg.get("hanging_indent_pt", 21)
                paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                fmt.left_indent = Pt(hanging)
                fmt.first_line_indent = Pt(-hanging)
                for run in paragraph.runs:
                    set_run_font(run, cfg["font_cn"], cfg["font_en"], cfg["size_pt"], False)

            elif in_abstract_en:
                cfg = styles["abstract_en_body"]
                paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                fmt.first_line_indent = Pt(cfg.get("first_line_indent_pt", 0))
                for run in paragraph.runs:
                    set_run_font(run, cfg.get("font_cn", "宋体"), cfg["font_en"], cfg["size_pt"], cfg.get("bold", False))

            else:
                has_display_math = bool(paragraph._p.findall(qn("m:oMathPara")))
                pPr = paragraph._p.get_or_add_pPr()
                numbered = pPr.find(qn("w:numPr")) is not None

                if has_display_math:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    fmt.first_line_indent = Pt(0)
                else:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    fmt.left_indent = Pt(0)
                    fmt.first_line_indent = Pt(body_cfg.get("first_line_indent_pt", 24))
                    enable_cjk_paragraph_flags(pPr)
                    _ = numbered  # list paragraphs keep Pandoc's numbering properties

                for run in paragraph.runs:
                    set_run_font(run, body_cfg["font_cn"], body_cfg["font_en"], body_cfg["size_pt"], body_cfg.get("bold", False))

                replace_citation_markers(
                    paragraph,
                    citation_pattern,
                    body_cfg["size_pt"],
                    body_cfg["font_cn"],
                    body_cfg["font_en"],
                )
                if not has_display_math:
                    clean_cjk_latin_spaces(paragraph)
