"""Configuration loading, path resolution, and format-spec access.

The exporter is driven by a single ``md2thesis.yaml`` (or ``.json``) file plus a
named format spec.  Nothing about a particular university, author, or machine
is hard-coded: every path is resolved relative to the config file, and every
typographic value comes from the spec.
"""

from __future__ import annotations

import json
import os
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterable, Mapping

CONFIG_FILENAMES = ("md2thesis.yaml", "md2thesis.yml", "md2thesis.json")

# Aliases users may write in a spec, mapped to the canonical OpenType family
# name that both Word and LibreOffice resolve.  Keys are matched after
# stripping whitespace; unknown names pass through untouched.
CN_FONT_CANONICAL: dict[str, str] = {
    "宋体": "SimSun",
    "新宋体": "NSimSun",
    "黑体": "SimHei",
    "楷体": "KaiTi",
    "楷体_GB2312": "KaiTi",
    "仿宋": "FangSong",
    "仿宋_GB2312": "FangSong",
    "微软雅黑": "Microsoft YaHei",
    "思源宋体": "Source Han Serif SC",
    "思源黑体": "Source Han Sans SC",
    "华文中宋": "STZhongsong",
    "等线": "DengXian",
}

# Fallback chains used when the preferred CJK font is absent on this machine.
# The first available family wins; if none is installed the original name is
# kept so the document still records the author's intent.
CJK_FALLBACKS: dict[str, tuple[str, ...]] = {
    "SimSun": ("SimSun", "Songti SC", "Noto Serif CJK SC", "Source Han Serif SC", "serif"),
    "SimHei": ("SimHei", "Heiti SC", "Noto Sans CJK SC", "Source Han Sans SC", "sans-serif"),
    "KaiTi": ("KaiTi", "Kaiti SC", "STKaiti", "Noto Serif CJK SC", "serif"),
    "FangSong": ("FangSong", "STFangsong", "Noto Serif CJK SC", "serif"),
}


class ConfigError(Exception):
    """Raised when the project configuration is missing, malformed, or inconsistent."""


def _read_raw(path: Path) -> dict[str, Any]:
    text = path.read_text(encoding="utf-8")
    if path.suffix.lower() == ".json":
        return json.loads(text)
    try:
        import yaml  # type: ignore[import-not-found]
    except ModuleNotFoundError as exc:  # pragma: no cover - depends on env
        raise ConfigError(
            f"{path.name} is YAML but PyYAML is not installed. "
            "Install it with `pip install pyyaml`, or switch to md2thesis.json."
        ) from exc
    data = yaml.safe_load(text)
    if data is None:
        return {}
    if not isinstance(data, dict):
        raise ConfigError(f"{path} must contain a mapping at the top level.")
    return data


def find_config(start: Path | None = None) -> Path:
    """Locate the nearest config file, walking upward from ``start``."""
    here = (start or Path.cwd()).resolve()
    for directory in (here, *here.parents):
        for name in CONFIG_FILENAMES:
            candidate = directory / name
            if candidate.is_file():
                return candidate
    names = ", ".join(CONFIG_FILENAMES)
    raise ConfigError(f"No config file found in {here} or any parent directory (looked for {names}).")


def _get(mapping: Mapping[str, Any], dotted: str, default: Any = None) -> Any:
    """Read ``a.b.c`` from nested mappings, returning ``default`` when absent."""
    node: Any = mapping
    for part in dotted.split("."):
        if not isinstance(node, Mapping) or part not in node:
            return default
        node = node[part]
    return node


def _as_paths(value: Any, base: Path) -> tuple[Path, ...]:
    if value is None:
        return ()
    if isinstance(value, (str, os.PathLike)):
        value = [value]
    if not isinstance(value, Iterable):
        raise ConfigError(f"Expected a path or list of paths, got {type(value).__name__}.")
    return tuple((base / str(item)).resolve() for item in value)


@dataclass(frozen=True)
class FigureInsertion:
    """Insert a figure immediately after the paragraph containing ``anchor``."""

    anchor: str
    filename: str
    caption: str


@dataclass(frozen=True)
class TableCaption:
    """Attach a numbered caption to the table whose Markdown row starts with ``prefix``."""

    prefix: str
    caption: str


@dataclass(frozen=True)
class ProjectConfig:
    """Fully resolved project configuration."""

    config_path: Path
    root: Path
    spec: dict[str, Any]
    spec_path: Path | None

    title: str
    author: str
    chapters: tuple[Path, ...]
    front_matter: Path | None
    back_matter: Path | None
    abstract_paths: tuple[Path, ...]

    bibliography: Path | None
    assets_dir: Path

    out_markdown: Path
    out_docx: Path

    reference_docx: Path | None
    template_stop_at: str
    template_expected_sections: int
    template_placeholders: dict[str, str]
    include_front_pages: bool

    chapter_numbering: str
    figure_insertions: tuple[FigureInsertion, ...]
    figure_link_removals: tuple[str, ...]
    figure_numbering: str
    algorithm_numbering: str
    table_captions: tuple[TableCaption, ...]
    table_caption_position: str
    figure_width_mm: float
    table_column_widths: tuple[int, ...] | None

    bib_style: str
    bib_max_authors: int
    et_al_cn: str
    et_al_en: str

    citation_marker: str
    pandoc_executable: str
    pandoc_extra_args: tuple[str, ...]
    field_update: str

    @property
    def reference_style(self) -> dict[str, Any]:
        return self.spec.get("paragraph_styles", {})

    @property
    def page_setup(self) -> dict[str, Any]:
        return self.spec.get("page_setup", {})

    def require(self) -> None:
        """Validate that every input the pipeline needs actually exists."""
        if not self.chapters:
            raise ConfigError("No chapters configured. Set `chapters:` in the config file.")
        for chapter in self.chapters:
            if not chapter.is_file():
                raise ConfigError(f"Chapter file not found: {chapter}")
        if self.bibliography is not None and not self.bibliography.is_file():
            raise ConfigError(f"Bibliography file not found: {self.bibliography}")
        if self.reference_docx is not None and not self.reference_docx.is_file():
            raise ConfigError(f"Reference DOCX not found: {self.reference_docx}")
        if not self.assets_dir.is_dir():
            self.assets_dir.mkdir(parents=True, exist_ok=True)


def load_spec(spec_path: Path) -> dict[str, Any]:
    """Load a formatting spec JSON file."""
    try:
        return json.loads(spec_path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as exc:
        raise ConfigError(f"{spec_path} is not valid JSON: {exc}") from exc


def _resolve_spec(raw: Any, root: Path, package_specs: Path) -> tuple[dict[str, Any], Path | None]:
    if raw is None:
        raise ConfigError(
            "No format spec configured. Set `spec: generic-cn` (a bundled name) or "
            "`spec: ./my-spec.json` (a path)."
        )
    if isinstance(raw, dict):
        return raw, None
    name = str(raw).strip()
    candidate = Path(name).expanduser()
    if candidate.suffix.lower() == ".json" or len(candidate.parts) > 1:
        path = candidate if candidate.is_absolute() else (root / candidate).resolve()
        if not path.is_file():
            raise ConfigError(f"Spec file not found: {path}")
        return load_spec(path), path
    bundled = package_specs / f"{name}.json"
    if not bundled.is_file():
        available = sorted(p.stem for p in package_specs.glob("*.json"))
        raise ConfigError(
            f"Unknown bundled spec {name!r}. Available: {', '.join(available) or '(none)'}. "
            "You can also pass a path to your own spec JSON."
        )
    return load_spec(bundled), bundled


def _normalize_placeholders(raw: Any) -> dict[str, str]:
    if not raw:
        return {}
    if not isinstance(raw, Mapping):
        raise ConfigError("`template.placeholders` must be a mapping of old text -> new text.")
    return {str(k): str(v) for k, v in raw.items()}


def load_config(config_path: Path | None = None) -> ProjectConfig:
    """Read the config file and produce a fully resolved :class:`ProjectConfig`."""
    path = (config_path or find_config()).resolve()
    if not path.is_file():
        raise ConfigError(f"Config file not found: {path}")
    raw = _read_raw(path)
    root = path.parent

    package_specs = Path(__file__).resolve().parent.parent.parent / "specs"
    spec, spec_path = _resolve_spec(_get(raw, "spec"), root, package_specs)

    chapters = _as_paths(_get(raw, "chapters"), root)
    front_matter = _get(raw, "front_matter")
    back_matter = _get(raw, "back_matter")
    # `references.file` is the canonical key; `bibliography:` (a bare path) is
    # accepted as a shorthand so simple configs stay short.
    bibliography = _get(raw, "references.file", _get(raw, "bibliography"))
    reference_docx = _get(raw, "template.reference_docx")

    out_markdown = _get(raw, "output.markdown", "build/thesis.md")
    out_docx = _get(raw, "output.docx", "build/thesis.docx")

    insertions = tuple(
        FigureInsertion(
            anchor=str(item["anchor"]),
            filename=str(item["file"]),
            caption=str(item["caption"]),
        )
        for item in (_get(raw, "figures.insertions") or [])
    )
    captions = tuple(
        TableCaption(prefix=str(item["prefix"]), caption=str(item["caption"]))
        for item in (_get(raw, "tables.captions") or [])
    )

    widths_raw = _get(raw, "tables.column_widths")
    column_widths = tuple(int(w) for w in widths_raw) if widths_raw else None

    chapter_numbering = str(_get(raw, "numbering.chapter", "cn")).lower()
    if chapter_numbering not in ("cn", "arabic", "none"):
        raise ConfigError("`numbering.chapter` must be one of: cn, arabic, none.")

    figure_numbering = str(_get(raw, "numbering.figures", "continuous")).lower()
    if figure_numbering not in ("continuous", "chapter", "none"):
        raise ConfigError("`numbering.figures` must be one of: continuous, chapter, none.")

    algorithm_numbering = str(_get(raw, "numbering.algorithms", figure_numbering)).lower()
    if algorithm_numbering not in ("continuous", "chapter", "none"):
        raise ConfigError("`numbering.algorithms` must be one of: continuous, chapter, none.")

    # Where table captions go is a spec property; fall back to the spec so users
    # do not have to repeat it in every project config.
    table_caption_position = str(
        _get(
            raw,
            "tables.caption_position",
            spec.get("paragraph_styles", {}).get("table_caption", {}).get("position", "above_table"),
        )
    ).lower()
    if table_caption_position not in ("above", "below"):
        table_caption_position = "below" if table_caption_position.startswith("below") else "above"

    field_update = str(_get(raw, "fields.update", "auto")).lower()
    if field_update not in ("auto", "word", "libreoffice", "none"):
        raise ConfigError("`fields.update` must be one of: auto, word, libreoffice, none.")

    bib_style = str(_get(raw, "references.style", "gbt7714")).lower()
    bib_max_authors = int(_get(raw, "references.max_authors", 3))
    et_al_cn = str(_get(raw, "references.et_al_cn", "等"))
    et_al_en = str(_get(raw, "references.et_al_en", "et al"))

    config = ProjectConfig(
        config_path=path,
        root=root,
        spec=spec,
        spec_path=spec_path,
        title=str(_get(raw, "title", "")),
        author=str(_get(raw, "author", "")),
        chapters=chapters,
        front_matter=(root / str(front_matter)).resolve() if front_matter else None,
        back_matter=(root / str(back_matter)).resolve() if back_matter else None,
        abstract_paths=_as_paths(_get(raw, "abstracts"), root),
        bibliography=(root / str(bibliography)).resolve() if bibliography else None,
        assets_dir=(root / str(_get(raw, "assets", "assets"))).resolve(),
        out_markdown=(root / str(out_markdown)).resolve(),
        out_docx=(root / str(out_docx)).resolve(),
        reference_docx=(root / str(reference_docx)).resolve() if reference_docx else None,
        template_stop_at=str(_get(raw, "template.stop_at", "摘要")),
        template_expected_sections=int(_get(raw, "template.expected_sections", 0)),
        template_placeholders=_normalize_placeholders(_get(raw, "template.placeholders")),
        include_front_pages=bool(_get(raw, "template.include_front_pages", True)),
        chapter_numbering=chapter_numbering,
        figure_insertions=insertions,
        figure_link_removals=tuple(str(s) for s in (_get(raw, "figures.link_removals") or [])),
        figure_numbering=figure_numbering,
        algorithm_numbering=algorithm_numbering,
        table_captions=captions,
        table_caption_position=table_caption_position,
        figure_width_mm=float(_get(raw, "figures.width_mm", 145)),
        table_column_widths=column_widths,
        bib_style=bib_style,
        bib_max_authors=bib_max_authors,
        et_al_cn=et_al_cn,
        et_al_en=et_al_en,
        citation_marker=str(_get(raw, "citations.marker", "[[CITE:{list}]]")),
        pandoc_executable=str(_get(raw, "pandoc.executable", "pandoc")),
        pandoc_extra_args=tuple(str(a) for a in (_get(raw, "pandoc.extra_args") or [])),
        field_update=field_update,
    )
    config.require()
    return config


def canonical_cn_font(name: str, available: set[str] | None = None) -> str:
    """Resolve a CJK font alias to a family name, honouring a fallback chain.

    ``available`` is an optional set of installed family names (case-insensitive
    matching).  When omitted the preferred canonical name is returned unchanged,
    which is what you want when generating on one machine for opening on another.
    """
    canonical = CN_FONT_CANONICAL.get(name.strip(), name.strip())
    if not available:
        return canonical
    lowered = {a.lower() for a in available}
    for candidate in CJK_FALLBACKS.get(canonical, (canonical,)):
        if candidate.lower() in lowered:
            return candidate
    return canonical


def installed_fonts() -> set[str]:
    """Best-effort enumeration of installed font families (empty set if unknown)."""
    try:  # pragma: no cover - platform dependent
        from matplotlib import font_manager  # type: ignore[import-not-found]
    except Exception:
        return set()
    return {entry.name for entry in font_manager.fontManager.ttflist}
