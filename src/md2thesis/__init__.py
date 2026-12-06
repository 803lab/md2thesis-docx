"""md2thesis — Markdown + BibTeX to a university-formatted Word thesis."""

from __future__ import annotations

from .bibliography import CitationRegistry, format_reference, parse_bibtex
from .config import ConfigError, ProjectConfig, load_config, load_spec
from .pipeline import ExportError, ExportPipeline, export

__version__ = "0.1.0"

__all__ = [
    "CitationRegistry",
    "ConfigError",
    "ExportError",
    "ExportPipeline",
    "ProjectConfig",
    "export",
    "format_reference",
    "load_config",
    "load_spec",
    "parse_bibtex",
    "__version__",
]
