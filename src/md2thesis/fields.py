"""Cross-platform field updates: make the TOC and page numbers real, not placeholders.

A DOCX only stores a *field instruction* for the table of contents.  Word fills
it in on open (and asks the user), but a freshly generated file that is printed,
converted, or reviewed without opening in Word shows an empty TOC.  This module
refreshes fields using whatever is available, in order of preference:

``word``         Windows + Microsoft Word COM automation (most faithful)
``libreoffice``  LibreOffice ``soffice --convert-to docx`` round trip (any OS)
``none``         leave the field dirty; Word will prompt on open

Both paths are optional: if neither is installed the export still succeeds and
the document opens with a "update fields?" prompt, which is acceptable.
"""

from __future__ import annotations

import os
import shutil
import subprocess
import sys
from pathlib import Path


class FieldUpdateError(Exception):
    """Raised when an explicitly requested field update cannot run."""


def _word_available() -> bool:
    if sys.platform != "win32":
        return False
    try:
        import win32com.client  # type: ignore[import-not-found]  # noqa: F401
    except ModuleNotFoundError:
        return False
    return True


def _libreoffice_executable() -> str | None:
    for name in ("soffice", "libreoffice"):
        found = shutil.which(name)
        if found:
            return found
    candidates = [
        Path("/Applications/LibreOffice.app/Contents/MacOS/soffice"),
        Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
        Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
        Path("/usr/bin/soffice"),
        Path("/usr/lib/libreoffice/program/soffice"),
    ]
    for candidate in candidates:
        if candidate.is_file():
            return str(candidate)
    return None


def update_fields_with_word(docx_path: Path, timeout: int = 180) -> bool:
    """Refresh all fields via Word COM.  Returns False when Word is unavailable."""
    if not _word_available():
        return False
    import win32com.client  # type: ignore[import-not-found]

    word = None
    document = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        document = word.Documents.Open(str(docx_path.resolve()))
        # 0 = wdUpdateFieldsWholeTable? No: 1 = wdUpdateFieldsAll
        document.Fields.Update()
        for index in range(1, document.TablesOfContents.Count + 1):
            document.TablesOfContents(index).Update()
        for index in range(1, document.TablesOfFigures.Count + 1):
            document.TablesOfFigures(index).Update()
        document.Save()
        return True
    except Exception:  # pragma: no cover - COM failures are environment specific
        return False
    finally:
        if document is not None:
            try:
                document.Close(SaveChanges=False)
            except Exception:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass


def update_fields_with_libreoffice(docx_path: Path, timeout: int = 300) -> bool:
    """Round-trip the file through LibreOffice so it recalculates fields."""
    executable = _libreoffice_executable()
    if not executable:
        return False

    docx_path = docx_path.resolve()
    staging = docx_path.parent / f".lo-{os.getpid()}"
    staging.mkdir(parents=True, exist_ok=True)
    try:
        command = [
            executable,
            "--headless",
            "--norestore",
            "--convert-to",
            "docx:MS Word 2007 XML",
            "--outdir",
            str(staging),
            str(docx_path),
        ]
        result = subprocess.run(command, capture_output=True, text=True, timeout=timeout)
        produced = staging / docx_path.name
        if result.returncode != 0 or not produced.is_file():
            return False
        shutil.move(str(produced), str(docx_path))
        return True
    except (OSError, subprocess.SubprocessError):
        return False
    finally:
        shutil.rmtree(staging, ignore_errors=True)


def update_fields(docx_path: Path, mode: str = "auto") -> str:
    """Refresh fields according to ``mode``; returns the backend actually used."""
    docx_path = Path(docx_path)
    if mode == "none":
        return "none"
    if mode == "word":
        if not update_fields_with_word(docx_path):
            raise FieldUpdateError("`fields.update: word` was requested but Word COM is unavailable.")
        return "word"
    if mode == "libreoffice":
        if not update_fields_with_libreoffice(docx_path):
            raise FieldUpdateError("`fields.update: libreoffice` was requested but soffice could not run.")
        return "libreoffice"

    if update_fields_with_word(docx_path):
        return "word"
    if update_fields_with_libreoffice(docx_path):
        return "libreoffice"
    return "none"
