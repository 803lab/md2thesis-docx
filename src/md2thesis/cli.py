"""``md2thesis`` — export Markdown + BibTeX to a formatted thesis DOCX."""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from .config import ConfigError, find_config, load_config
from .pipeline import ExportError, ExportPipeline

__version__ = "0.1.0"


def _build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="md2thesis",
        description=(
            "Convert Markdown chapters and a BibTeX file into a university-formatted "
            "Word thesis, driven by a declarative format spec."
        ),
    )
    parser.add_argument(
        "-c",
        "--config",
        type=Path,
        default=None,
        help="Path to md2thesis.yaml/.json (default: search upward from the current directory).",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=None,
        help="Override the output .docx path.",
    )
    parser.add_argument(
        "--markdown-only",
        action="store_true",
        help="Only assemble the combined Markdown; skip Pandoc and DOCX formatting.",
    )
    parser.add_argument(
        "--no-front-pages",
        action="store_true",
        help="Skip copying the template cover and declaration pages.",
    )
    parser.add_argument(
        "--fields",
        choices=("auto", "word", "libreoffice", "none"),
        default=None,
        help="How to refresh the TOC/page-number fields (default: from config, else auto).",
    )
    parser.add_argument(
        "--strict",
        action="store_true",
        help="Treat missing optional inputs (bibliography, template) as errors.",
    )
    parser.add_argument(
        "--spec",
        type=Path,
        default=None,
        help="Print the resolved format spec as JSON and exit.",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return parser


def _report(message: str) -> None:
    print(message, flush=True)


def main(argv: list[str] | None = None) -> int:
    args = _build_parser().parse_args(argv)

    try:
        config = load_config(args.config)
    except ConfigError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2

    if args.spec:
        import json

        print(json.dumps(config.spec, ensure_ascii=False, indent=2))
        return 0

    if args.output:
        from dataclasses import replace

        config = replace(config, out_docx=args.output.resolve())
    if args.no_front_pages:
        from dataclasses import replace

        config = replace(config, include_front_pages=False)
    if args.fields:
        from dataclasses import replace

        config = replace(config, field_update=args.fields)

    pipeline = ExportPipeline(config, progress=_report)

    try:
        if args.markdown_only:
            path = pipeline.build_markdown()
            _report(f"Wrote {path}")
            return 0
        output = pipeline.run()
    except (ConfigError, ExportError) as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1
    except FileNotFoundError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 1

    _report(f"Exported {output}")
    return 0


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())
