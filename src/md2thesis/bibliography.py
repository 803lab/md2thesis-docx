"""BibTeX parsing and reference-list rendering.

Supports the three styles most Chinese and international theses use:

``gbt7714``  GB/T 7714-2015 numeric style (Chinese theses; 3 authors then 等/et al)
``apa``      APA 7th author–date style
``ieee``     IEEE numeric style

Every style returns plain text, one entry per line, ready to be emitted as
Markdown paragraphs after the ``# 参考文献`` heading.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

CJK_RE = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]")

# BibTeX entry types -> GB/T 7714 document-type markers.
GB_TYPE_MARKERS = {
    "article": "J",
    "inproceedings": "C",
    "conference": "C",
    "incollection": "C",
    "book": "M",
    "phdthesis": "D",
    "mastersthesis": "D",
    "techreport": "R",
    "patent": "P",
    "standard": "S",
    "misc": "EB/OL",
    "online": "EB/OL",
    "software": "CP",
    "dataset": "DS",
}


def is_cjk(text: str) -> bool:
    """True when ``text`` contains at least one CJK ideograph."""
    return bool(CJK_RE.search(text))


def parse_bibtex(bib_path: Path) -> dict[str, dict[str, str]]:
    """Parse a ``.bib`` file into ``{citation_key: {field: value}}``.

    Handles brace-delimited and quoted values, nested braces, and ``@string``-free
    plain fields.  Comments and ``@preamble`` blocks are skipped.
    """
    text = bib_path.read_text(encoding="utf-8", errors="replace")
    entries: dict[str, dict[str, str]] = {}
    header = re.compile(r"@(\w+)\s*[{(]\s*([^,\s]*)\s*,", re.MULTILINE)

    matches = [m for m in header.finditer(text) if m.group(1).lower() not in ("comment", "preamble", "string")]
    for idx, match in enumerate(matches):
        entry_type = match.group(1).lower()
        key = match.group(2).strip()
        if not key:
            continue
        start = match.end()
        end = matches[idx + 1].start() if idx + 1 < len(matches) else len(text)
        body = text[start:end]

        fields: dict[str, str] = {}
        for field in re.finditer(r"(\w+)\s*=\s*(\{(?:[^{}]|\{[^{}]*\})*\}|\"[^\"]*\")", body, re.DOTALL):
            name = field.group(1).lower()
            raw = field.group(2)
            value = raw[1:-1] if raw.startswith("{") else raw.strip('"')
            fields[name] = re.sub(r"\s+", " ", value).strip()
        entries[key] = {"type": entry_type, **fields}
    return entries


def _split_authors(raw: str) -> list[str]:
    if not raw:
        return []
    return [a.strip() for a in re.split(r"\s+and\s+", raw) if a.strip()]


def _initials(part: str) -> str:
    words = [w for w in re.split(r"[\s\-]+", part) if w]
    return " ".join(f"{w[0].upper()}." for w in words)


def _name_parts(author: str) -> tuple[str, str]:
    """Split an author string into ``(family, given)``."""
    author = author.strip()
    if "," in author:
        family, given = author.split(",", 1)
        return family.strip(), given.strip()
    if is_cjk(author):
        return author.replace(",", "").strip(), ""
    tokens = author.split()
    if len(tokens) == 1:
        return tokens[0], ""
    return tokens[-1], " ".join(tokens[:-1])


def format_authors_gbt(authors: list[str], max_authors: int, et_al_cn: str, et_al_en: str) -> str:
    """GB/T 7714: ``FAMILY Initials``, list at most ``max_authors`` then 等/et al."""
    if not authors:
        return "佚名"
    chinese = any(is_cjk(a) for a in authors)
    rendered: list[str] = []
    for author in authors[:max_authors]:
        family, given = _name_parts(author)
        if is_cjk(family):
            rendered.append(f"{family}{given}".replace(" ", ""))
        else:
            rendered.append(f"{family} {_initials(given)}".strip() if given else family)
    if len(authors) > max_authors:
        rendered.append(et_al_cn if chinese else et_al_en)
    return ", ".join(rendered)


def format_authors_apa(authors: list[str]) -> str:
    """APA 7th: ``Family, G. G.``, ``&`` before the final author, up to 20 names."""
    if not authors:
        return "Unknown"
    rendered: list[str] = []
    for author in authors[:20]:
        family, given = _name_parts(author)
        if is_cjk(family):
            rendered.append(f"{family}{given}".strip())
        else:
            initials = _initials(given).replace(". ", ". ").strip()
            rendered.append(f"{family}, {initials}" if initials else family)
    if len(rendered) == 1:
        return rendered[0]
    if len(authors) > 20:
        return ", ".join(rendered[:19]) + ", ... " + rendered[-1]
    return ", ".join(rendered[:-1]) + ", & " + rendered[-1]


def format_authors_ieee(authors: list[str]) -> str:
    """IEEE: ``G. G. Family``, list all authors."""
    if not authors:
        return "Unknown"
    rendered: list[str] = []
    for author in authors:
        family, given = _name_parts(author)
        if is_cjk(family):
            rendered.append(f"{family}{given}".strip())
        else:
            initials = _initials(given)
            rendered.append(f"{initials} {family}".strip() if initials else family)
    return ", ".join(rendered)


def _venue(entry: dict[str, str]) -> str:
    return entry.get("journal") or entry.get("booktitle") or entry.get("publisher") or ""


def _pages(entry: dict[str, str]) -> str:
    return entry.get("pages", "").replace("--", "-").replace("–", "-")


def _is_online(entry: dict[str, str]) -> bool:
    return bool(entry.get("url")) and entry.get("type") in ("misc", "online")


def format_entry_gbt(index: int, entry: dict[str, str], cfg: dict[str, Any]) -> str:
    """Render one GB/T 7714-2015 reference line."""
    etype = entry.get("type", "article")
    marker = GB_TYPE_MARKERS.get(etype, "EB/OL")
    if marker == "J" and (_is_online(entry) or entry.get("doi", "").startswith("10.48550")):
        marker = "J/OL"
    elif marker == "M" and _is_online(entry):
        marker = "M/OL"

    authors = format_authors_gbt(
        _split_authors(entry.get("author", "")),
        int(cfg.get("max_authors", 3)),
        str(cfg.get("et_al_cn", "等")),
        str(cfg.get("et_al_en", "et al")),
    )
    title = entry.get("title", "").rstrip(".")
    year = entry.get("year", "")
    venue = _venue(entry)
    volume = entry.get("volume", "")
    number = entry.get("number", "")
    pages = _pages(entry)
    url = entry.get("url", "")

    head = f"[{index}] {authors}. {title}[{marker}]"
    tail_parts: list[str] = []
    if venue:
        segment = f"{venue}, {year}" if year else venue
        if volume and number:
            segment += f", {volume}({number})"
        elif volume:
            segment += f", {volume}"
        elif number:
            segment += f"({number})"
        if pages:
            segment += f": {pages}"
        tail_parts.append(segment)
    elif year:
        tail_parts.append(year)
    if marker.endswith("/OL") and url and len(url) < 200:
        tail_parts.append(url)

    line = head
    if tail_parts:
        line += ". " + ". ".join(tail_parts)
    # An author ending in initials already provides the separator ("Lee D. H."),
    # so collapse any accidental double period into one.
    return re.sub(r"\.{2,}", ".", line).rstrip(".")


def format_entry_apa(entry: dict[str, str]) -> str:
    """Render one APA 7th reference line."""
    authors = format_authors_apa(_split_authors(entry.get("author", "")))
    year = entry.get("year", "n.d.")
    title = entry.get("title", "").rstrip(".")
    venue = _venue(entry)
    volume = entry.get("volume", "")
    number = entry.get("number", "")
    pages = _pages(entry)
    doi = entry.get("doi", "")
    url = entry.get("url", "")

    line = f"{authors} ({year}). {title}."
    if venue:
        line += f" {venue}"
        if volume:
            line += f", {volume}"
            if number:
                line += f"({number})"
        if pages:
            line += f", {pages}"
        line += "."
    if doi:
        line += f" https://doi.org/{doi}"
    elif url:
        line += f" {url}"
    return line


def format_entry_ieee(index: int, entry: dict[str, str]) -> str:
    """Render one IEEE reference line."""
    authors = format_authors_ieee(_split_authors(entry.get("author", "")))
    title = entry.get("title", "").rstrip(".")
    year = entry.get("year", "")
    venue = _venue(entry)
    volume = entry.get("volume", "")
    number = entry.get("number", "")
    pages = _pages(entry)

    line = f'[{index}] {authors}, "{title},"'
    if venue:
        line += f" {venue}"
        if volume:
            line += f", vol. {volume}"
        if number:
            line += f", no. {number}"
        if pages:
            line += f", pp. {pages}"
        if year:
            line += f", {year}"
        line += "."
    elif year:
        line += f" {year}."
    return line


def format_reference(index: int, entry: dict[str, str], style: str, cfg: dict[str, Any]) -> str:
    """Dispatch to the requested reference style."""
    style = (style or "gbt7714").lower()
    if style in ("gbt7714", "gbt", "gb"):
        return format_entry_gbt(index, entry, cfg)
    if style in ("apa", "apa7"):
        return format_entry_apa(entry)
    if style in ("ieee",):
        return format_entry_ieee(index, entry)
    return format_entry_gbt(index, entry, cfg)


def compress_numbers(numbers: list[int]) -> str:
    """Compress a citation list: ``[1,2,3,5]`` -> ``1-3, 5``."""
    if not numbers:
        return ""
    ordered = sorted(set(numbers))
    groups: list[str] = []
    start = prev = ordered[0]
    for value in ordered[1:]:
        if value == prev + 1:
            prev = value
            continue
        groups.append(f"{start}-{prev}" if prev - start >= 2 else ", ".join(str(n) for n in range(start, prev + 1)))
        start = prev = value
    groups.append(f"{start}-{prev}" if prev - start >= 2 else ", ".join(str(n) for n in range(start, prev + 1)))
    return ", ".join(groups)


class CitationRegistry:
    """Assign sequential reference numbers in first-citation order."""

    def __init__(self) -> None:
        self.order: list[str] = []
        self.numbers: dict[str, int] = {}

    def number_for(self, key: str) -> int:
        if key not in self.numbers:
            self.numbers[key] = len(self.order) + 1
            self.order.append(key)
        return self.numbers[key]

    def resolve(self, keys: list[str]) -> str:
        return compress_numbers([self.number_for(k) for k in keys])
