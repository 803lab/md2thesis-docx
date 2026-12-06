"""End-to-end export pipeline: Markdown + BibTeX -> formatted DOCX."""

from __future__ import annotations

import shutil
import subprocess
from pathlib import Path
from typing import Callable

from docx import Document

from .bibliography import parse_bibtex
from .blocks import (
    convert_algorithm_blocks,
    convert_equations_to_numbered_boxes,
    style_tables,
)
from .config import ProjectConfig, load_config
from .fields import update_fields
from .layout import (
    apply_page_setup,
    configure_base_styles,
    configure_sections_headers_footers,
    style_toc_paragraphs,
)
from .markdown_builder import build_combined_markdown
from .ooxml import configure_document_settings, normalize_numbering_levels, strip_eastasia_hints
from .template import add_template_front_pages
from .typography import style_paragraphs

ProgressFn = Callable[[str], None]


class ExportError(Exception):
    """Raised when a pipeline stage cannot complete."""


def _noop(message: str) -> None:  # pragma: no cover - trivial
    return None


class ExportPipeline:
    """Run the export in discrete, individually testable stages."""

    def __init__(self, config: ProjectConfig | None = None, progress: ProgressFn | None = None) -> None:
        self.config = config or load_config()
        self.spec = self.config.spec
        self.progress = progress or _noop
        self.citations = None

    # -- stage 1 ---------------------------------------------------------
    def build_markdown(self) -> Path:
        self.progress("Assembling Markdown from chapters and BibTeX…")
        entries = parse_bibtex(self.config.bibliography) if self.config.bibliography else {}
        combined, citations = build_combined_markdown(self.config, entries)
        self.citations = citations
        self.config.out_markdown.parent.mkdir(parents=True, exist_ok=True)
        self.config.out_markdown.write_text(combined, encoding="utf-8")
        return self.config.out_markdown

    # -- stage 2 ---------------------------------------------------------
    def convert_to_docx(self) -> Path:
        executable = shutil.which(self.config.pandoc_executable) or self.config.pandoc_executable
        if not Path(executable).is_file() and shutil.which(self.config.pandoc_executable) is None:
            raise ExportError(
                "Pandoc was not found. Install it from https://pandoc.org/installing.html "
                "or set `pandoc.executable` in your config."
            )

        command = [
            executable,
            str(self.config.out_markdown),
            "-f",
            "markdown+tex_math_dollars+pipe_tables+backtick_code_blocks",
            "-t",
            "docx",
            "--resource-path",
            str(self.config.root),
            "-o",
            str(self.config.out_docx),
            *self.config.pandoc_extra_args,
        ]
        if self.config.reference_docx:
            command.extend(["--reference-doc", str(self.config.reference_docx)])

        self.config.out_docx.parent.mkdir(parents=True, exist_ok=True)
        self.progress(f"Running Pandoc -> {self.config.out_docx.name}…")
        result = subprocess.run(command, capture_output=True, text=True)
        if result.returncode != 0:
            raise ExportError(f"Pandoc failed:\n{result.stderr.strip()}")
        return self.config.out_docx

    # -- stage 3 ---------------------------------------------------------
    def apply_formatting(self) -> Path:
        self.progress("Applying document styles, sections, and typography…")
        doc = Document(str(self.config.out_docx))

        apply_page_setup(doc, self.spec)
        configure_base_styles(doc, self.spec)
        configure_document_settings(doc)
        strip_eastasia_hints(doc)
        normalize_numbering_levels(doc, self.spec["paragraph_styles"]["body_text"])
        configure_sections_headers_footers(doc, self.spec)
        style_paragraphs(doc, self.spec, self.config.assets_dir, self.config)
        style_tables(doc, self.spec, self.config.table_column_widths)
        convert_equations_to_numbered_boxes(doc, self.spec)
        convert_algorithm_blocks(doc, self.spec)

        doc.save(str(self.config.out_docx))
        return self.config.out_docx

    # -- stage 4 ---------------------------------------------------------
    def add_front_pages(self) -> None:
        if not self.config.include_front_pages or not self.config.reference_docx:
            return
        self.progress("Copying the template's cover and declaration pages…")
        doc = Document(str(self.config.out_docx))
        add_template_front_pages(
            doc,
            self.config.reference_docx,
            placeholders=self.config.template_placeholders,
            stop_at=self.config.template_stop_at,
            expected_sections=self.config.template_expected_sections,
        )
        doc.save(str(self.config.out_docx))

    # -- stage 5 ---------------------------------------------------------
    def refresh_fields(self) -> str:
        self.progress("Refreshing table of contents and page fields…")
        backend = update_fields(self.config.out_docx, self.config.field_update)
        if backend == "none":
            self.progress("  no Word/LibreOffice found — Word will offer to update fields on open.")
        else:
            self.progress(f"  fields refreshed via {backend}.")
            style_toc_paragraphs(self.config.out_docx, self.spec)
        return backend

    # -- orchestration ---------------------------------------------------
    def run(self) -> Path:
        self.build_markdown()
        self.convert_to_docx()
        self.apply_formatting()
        self.add_front_pages()
        self.refresh_fields()
        return self.config.out_docx


def export(config: ProjectConfig | None = None, progress: ProgressFn | None = None) -> Path:
    """Convenience wrapper: load the config and run the full pipeline."""
    return ExportPipeline(config, progress).run()
