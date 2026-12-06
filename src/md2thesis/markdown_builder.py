"""Markdown preprocessing and combined-document assembly.

The exporter consumes ordinary Markdown and recognises a small set of *marker*
paragraphs that survive Pandoc verbatim.  Downstream stages turn those markers
into real Word structures:

``[FIGURE:file.png|图3.1  Caption]``   figure + caption
``[TABLE_CAPTION]表3.1  Caption``       caption paragraph above a table
``[EQNUM:(3.1)]``                       right-aligned equation number
``[ALGO_START]`` … ``[ALGO_END]``       three-line algorithm box
``[TOC_HEADING]目录``                   centred TOC title
``[TOC_PLACEHOLDER]``                   live TOC field
``[[CITE:1-3, 5]]``                     superscript citation
``[KW_CN]关键词：…`` / ``[KW_EN]Keywords: …``

Everything else is left to Pandoc.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from .bibliography import CitationRegistry, format_reference
from .config import ProjectConfig

CN_DIGITS = "〇一二三四五六七八九"


def int_to_cn(number: int) -> str:
    """Render ``1`` -> ``一``, ``12`` -> ``十二``, ``105`` -> ``一百零五``."""
    if number < 10:
        return CN_DIGITS[number]
    if number < 20:
        return "十" + (CN_DIGITS[number % 10] if number % 10 else "")
    if number < 100:
        tens, ones = divmod(number, 10)
        return CN_DIGITS[tens] + "十" + (CN_DIGITS[ones] if ones else "")
    if number < 1000:
        hundreds, rest = divmod(number, 100)
        text = CN_DIGITS[hundreds] + "百"
        if rest == 0:
            return text
        if rest < 10:
            return text + "零" + CN_DIGITS[rest]
        return text + int_to_cn(rest)
    return str(number)


@dataclass
class ChapterInfo:
    """Bookkeeping for one chapter's heading and numbering."""

    path: Path
    number: int
    title: str


def format_chapter_label(raw_number: str, numbering: str) -> str:
    """Render a chapter label such as ``第一章`` / ``第1章`` / ``""``."""
    number = int(raw_number) if raw_number.isdigit() else _cn_to_int(raw_number)
    if numbering == "none":
        return ""
    if numbering == "cn":
        return f"第{int_to_cn(number)}章"
    return f"第{number}章"


def normalize_chapter_heading(line: str, numbering: str) -> str:
    """Rewrite ``# 第 1 章 绪论`` into the configured chapter-heading form.

    ``numbering='cn'``     -> ``# 第一章  绪论``
    ``numbering='arabic'`` -> ``# 第1章  绪论``
    ``numbering='none'``   -> ``# 绪论``
    """
    match = re.match(r"^#\s+第\s*([0-9]+|[一二三四五六七八九十百零〇]+)\s*章\s*(.*)$", line.strip())
    if not match:
        return line
    label = format_chapter_label(match.group(1), numbering)
    title = match.group(2).strip()
    if not label:
        return f"# {title}" if title else line
    return f"# {label}  {title}" if title else f"# {label}"


def _cn_to_int(text: str) -> int:
    if text.isdigit():
        return int(text)
    digits = {ch: i for i, ch in enumerate(CN_DIGITS)}
    if text == "十":
        return 10
    total = 0
    if "百" in text:
        head, _, tail = text.partition("百")
        total += (digits.get(head, 1) if head else 1) * 100
        text = tail.lstrip("零")
    if "十" in text:
        head, _, tail = text.partition("十")
        total += (digits.get(head, 1) if head else 1) * 10
        text = tail
    if text:
        total += digits.get(text[0], 0)
    return total or 1


def _is_table_row(line: str) -> bool:
    return line.strip().startswith("|") and line.strip().endswith("|")


def _ends_with_table(lines: list[str]) -> bool:
    """True when the buffer's last non-blank line is part of a pipe table."""
    for line in reversed(lines):
        if not line.strip():
            continue
        return _is_table_row(line)
    return False


def _insert_before_trailing_table(lines: list[str], caption_line: str) -> None:
    """Insert ``caption_line`` immediately above the pipe table ending the buffer."""
    end = len(lines)
    while end > 0 and not lines[end - 1].strip():
        end -= 1
    start = end
    while start > 0 and _is_table_row(lines[start - 1]):
        start -= 1
    lines[start:start] = [caption_line, ""]


def clean_chapter_markdown(
    text: str,
    config: ProjectConfig,
    citations: CitationRegistry,
) -> str:
    """Preprocess a single chapter for Pandoc, resolving citations and markers."""
    lines: list[str] = []
    skip_prefixes = tuple(config.figure_link_removals)
    pending_caption = None

    for raw_line in text.splitlines():
        stripped = raw_line.strip()
        if pending_caption and not _is_table_row(raw_line):
            lines.extend(["", pending_caption, ""])
            pending_caption = None

        # Draft-only editorial notes: blockquotes starting with 本初稿/本章已按 etc.
        if stripped.startswith("> ") and re.match(r"^>\s*(本初稿|本章已按|TODO|待补)", stripped):
            continue
        if stripped == "---":
            continue

        line = normalize_chapter_heading(raw_line, config.chapter_numbering)
        line = re.sub(
            r"第\s*([0-9]+|[一二三四五六七八九十百零〇]+)\s*章",
            lambda m: format_chapter_label(m.group(1), config.chapter_numbering),
            line,
        )

        # A chapter listed as a bullet in an outline becomes a real heading.
        if re.match(r"^-\s+\*\*第[一二三四五六七八九十0-9]+章", stripped):
            line = stripped[2:].strip()

        caption_text = None
        for caption in config.table_captions:
            if stripped.startswith(caption.prefix):
                caption_text = caption.caption
                break

        if caption_text is not None:
            if _is_table_row(line):
                if config.table_caption_position == "above":
                    lines.extend(["", f"[TABLE_CAPTION]{caption_text}", ""])
                else:
                    pending_caption = f"[TABLE_CAPTION]{caption_text}"
                lines.append(line)
                continue
            if config.table_caption_position == "above" and _ends_with_table(lines):
                # Spec requires the caption above the table: insert it before the
                # table block rather than leaving it where the author typed it.
                _insert_before_trailing_table(lines, f"[TABLE_CAPTION]{caption_text}")
            else:
                lines.append(f"[TABLE_CAPTION]{caption_text}")
                lines.append("")
            continue

        lines.append(line)

    if pending_caption:
        lines.extend(["", pending_caption])
    body = "\n".join(lines)

    # Resolve \cite{a,b} -> [[CITE:n-m]] in first-appearance order.
    def replace_cite(match: re.Match[str]) -> str:
        keys = [k.strip() for k in match.group(1).split(",") if k.strip()]
        if not keys:
            return ""
        numbers = citations.resolve(keys)
        return config.citation_marker.format(list=numbers)

    body = re.sub(r"\s*\\cite\{([^}]+)\}", replace_cite, body)

    # Tidy spacing that Pandoc would otherwise keep around CJK punctuation.
    body = re.sub(r"[ \t]+([，。、；：！？）])", r"\1", body)
    body = re.sub(r"（[ \t]+", "（", body)

    for link in skip_prefixes:
        body = body.replace(link, "")

    # Insert figure markers after their anchor paragraph.
    for insertion in config.figure_insertions:
        if insertion.anchor in body:
            body = body.replace(
                insertion.anchor,
                f"{insertion.anchor}\n\n[FIGURE:{insertion.filename}|{insertion.caption}]",
            )

    body = _extract_equation_numbers(body)
    body = _convert_algorithm_blocks(body)
    return _normalize_cross_references(body)


def _extract_equation_numbers(body: str) -> str:
    """Move ``\\tag{3-1}`` out of display math into a right-aligned ``[EQNUM:(3.1)]``."""

    def replace_block(match: re.Match[str]) -> str:
        indent = match.group(1)
        inner = match.group(2)
        tag = re.search(r"\\tag\{([0-9]+)-([0-9]+)\}", inner)
        if not tag:
            tag = re.search(r"\\tag\{([0-9]+)\.([0-9]+)\}", inner)
        if not tag:
            return match.group(0)
        cleaned = re.sub(r"\\tag\{[^}]*\}", "", inner).strip()
        number = f"({tag.group(1)}.{tag.group(2)})"
        return f"{indent}$$\n{indent}{cleaned}\n{indent}$$\n\n{indent}[[EQNUM:{number}]]\n"

    return re.sub(r"([ \t]*)\$\$\s*\n(.*?)\n[ \t]*\$\$", replace_block, body, flags=re.DOTALL)


def _convert_algorithm_blocks(body: str) -> str:
    """Turn a fenced pseudocode block into ``[ALGO_START]`` … ``[ALGO_END]`` lines."""

    def replace_block(match: re.Match[str]) -> str:
        raw = match.group(1).strip()
        lines = [ln.rstrip() for ln in raw.splitlines() if ln.strip()]
        output = ["[ALGO_START]"]
        for line in lines:
            line = re.sub(r"\((\d+)-(\d+)\)", r"(\1.\2)", line)
            line = re.sub(r"^(\d+)\.\s+", r"\\[\1] ", line)
            if line.startswith("   - "):
                line = "[SUB] " + line[5:]
            output.append(line)
        output.append("[ALGO_END]")
        # Blank line between entries: Pandoc turns each line into its own
        # paragraph, which is what the DOCX stage expects.
        return "\n\n".join(output)

    return re.sub(r"```(?:text|pseudocode|algorithm)\s*\n(算法\s*\d+[：:].*?)\n```", replace_block, body, flags=re.DOTALL)


def _normalize_cross_references(body: str) -> str:
    """Rewrite ``式（3-1）``/``表3-1``/``图3-1`` into dotted form ``3.1``."""
    body = re.sub(r"式（(\d+)-(\d+)）", r"式（\1.\2）", body)
    body = re.sub(r"表\s*(\d+)-(\d+)", r"表\1.\2", body)
    body = re.sub(r"图\s*(\d+)-(\d+)", r"图\1.\2", body)
    return body


def _chapter_number(chapter: str) -> int:
    """Extract the chapter ordinal from a ``# 第N章`` heading (0 when absent)."""
    heading = re.search(r"^#\s+第\s*([0-9]+|[一二三四五六七八九十百零〇]+)\s*章", chapter, re.MULTILINE)
    if not heading:
        return 0
    raw = heading.group(1)
    return int(raw) if raw.isdigit() else _cn_to_int(raw)


def _number_algorithms(chapters: list[str], mode: str) -> list[str]:
    """Renumber ``算法 N`` titles consistently across the document.

    Drafts often restart at ``算法 1`` in every chapter.  ``mode='chapter'``
    produces ``算法 3.1`` (chapter dot index); ``continuous`` produces
    ``算法 1``, ``算法 2``, … across the whole thesis.
    """
    if mode == "none":
        return chapters

    running = 0
    output: list[str] = []
    for chapter in chapters:
        chapter_no = _chapter_number(chapter)
        local = 0
        labels: dict[str, str] = {}

        def replace_title(match: re.Match[str]) -> str:
            nonlocal running, local
            running += 1
            local += 1
            label = f"算法 {chapter_no}.{local}" if (mode == "chapter" and chapter_no) else f"算法 {running}"
            heading = re.match(r"^算法\s*([0-9]+(?:\.[0-9]+)?)\s*[：:]?\s*", match.group(1))
            if heading is None:
                return match.group(0)
            labels[heading.group(1)] = label
            title = match.group(1)[heading.end():].strip()
            return f"[ALGO_START]\n\n{label}  {title}\n\n"

        renumbered = re.sub(r"\[ALGO_START\]\n\n(.*?)\n", replace_title, chapter)
        parts = re.split(r"(\[ALGO_START\].*?\[ALGO_END\])", renumbered, flags=re.DOTALL)
        for index in range(0, len(parts), 2):
            parts[index] = re.sub(
                r"算法\s*([0-9]+(?:\.[0-9]+)?)(?![0-9.])",
                lambda match: labels.get(match.group(1), match.group(0)),
                parts[index],
            )
        output.append("".join(parts))
    return output


def renumber_figures_and_tables(chapters: list[str], mode: str = "continuous") -> list[str]:
    """Renumber figure/table captions so the document is internally consistent.

    ``mode='continuous'``  document-wide sequence: 图1, 图2, 表1, …
    ``mode='chapter'``     keep chapter-based numbers as written (图3.1, 表2.1)
    ``mode='none'``        leave every label untouched

    Authors write ``图3.1``/``表2.1`` inside chapters; after assembly the
    numbering must be continuous or deliberately chapter-based.  Every in-text
    reference is rewritten to match whichever mode is selected.
    """
    if mode == "none":
        return chapters

    mapping: dict[str, str] = {}
    counters = {"图": 0, "表": 0}
    for chapter in chapters:
        for match in re.finditer(r"^\[(?:FIGURE:[^|\n]+\||TABLE_CAPTION\])([图表]\d+\.\d+)", chapter, re.MULTILINE):
            label = match.group(1)
            kind = label[0]
            if label in mapping:
                continue
            if mode == "continuous":
                counters[kind] += 1
                mapping[label] = f"{kind}{counters[kind]}"
            else:
                mapping[label] = label
    if not mapping:
        return chapters
    return [re.sub(r"[图表]\d+\.\d+(?![\d.])", lambda m: mapping.get(m.group(), m.group()), ch) for ch in chapters]


def _read(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def build_combined_markdown(
    config: ProjectConfig,
    bib_entries: dict[str, dict[str, str]],
) -> tuple[str, CitationRegistry]:
    """Assemble front matter, chapters, references, and back matter into one document."""
    citations = CitationRegistry()
    chapters = [clean_chapter_markdown(_read(path), config, citations) for path in config.chapters]
    chapters = renumber_figures_and_tables(chapters, config.figure_numbering)
    chapters = _number_algorithms(chapters, config.algorithm_numbering)

    bib_cfg = {
        "max_authors": config.bib_max_authors,
        "et_al_cn": config.et_al_cn,
        "et_al_en": config.et_al_en,
    }
    reference_lines = ["# 参考文献\n"]
    for index, key in enumerate(citations.order, start=1):
        entry = bib_entries.get(key)
        if entry:
            reference_lines.append(format_reference(index, entry, config.bib_style, bib_cfg) + "\n")
        else:
            # Keep an obviously incomplete entry rather than silently dropping it.
            reference_lines.append(f"[{index}] [未找到文献条目 {key}]\n")

    sections: list[str] = []
    for path in config.abstract_paths:
        if path.is_file():
            sections.append(_read(path).strip())
    if config.front_matter and config.front_matter.is_file():
        sections.append(_read(config.front_matter).strip())

    sections.extend(chapter.strip() for chapter in chapters)
    sections.append("\n".join(reference_lines).strip())

    if config.back_matter and config.back_matter.is_file():
        sections.append(_read(config.back_matter).strip())

    return "\n\n".join(section for section in sections if section), citations
