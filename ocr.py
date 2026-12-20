"""Offline Windows OCR using the OCR and PDF APIs supplied by Windows.

SPDX-License-Identifier: MIT
The Windows APIs and installed language packs are separate OS dependencies.
No document content is uploaded. Requires Windows 10/11 and PowerShell 5.1.
"""
from __future__ import annotations

import argparse
import json
import os
from pathlib import Path
import subprocess
import sys


SUPPORTED_SUFFIXES = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".bmp", ".pdf"}


class OcrError(RuntimeError):
    """An actionable error from the local Windows OCR engine."""


def extract_text(path: str | Path, *, language: str | None = None) -> str:
    """Read all image frames or PDF pages; raise OcrError on failure.

    ``language`` is an optional Windows language tag such as ``en-US``.
    OCR needs a Windows OCR language pack. Maximum 100 frames/pages per file.
    """
    source = Path(path).expanduser().resolve()
    if not source.is_file():
        raise OcrError(f"The bill file does not exist: {source}")
    if source.suffix.lower() not in SUPPORTED_SUFFIXES:
        raise OcrError("Choose a JPG, PNG, TIFF, BMP image or a PDF file.")
    if sys.platform != "win32":
        raise OcrError("Local OCR needs Windows 10/11 with an installed OCR language pack.")
    script = Path(__file__).with_name("ocr_windows.ps1")
    if not script.is_file():
        raise OcrError(f"The OCR helper is missing: {script.name}")
    system_root = Path(os.environ.get("SystemRoot", r"C:\Windows"))
    powershell = system_root / "System32" / "WindowsPowerShell" / "v1.0" / "powershell.exe"
    command = [str(powershell), "-NoLogo", "-NoProfile", "-NonInteractive",
               "-ExecutionPolicy", "Bypass", "-File", str(script), "-InputPath", str(source)]
    if language:
        command.extend(["-Language", language])
    try:
        completed = subprocess.run(
            command, capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=600, check=False, creationflags=subprocess.CREATE_NO_WINDOW,
        )
    except subprocess.TimeoutExpired as exc:
        raise OcrError("OCR took too long. Split the bill into fewer pages and try again.") from exc
    except OSError as exc:
        raise OcrError(f"Could not start Windows OCR: {exc}") from exc
    output = completed.stdout.lstrip("\ufeff").strip()
    try:
        result = json.loads(output)
    except (json.JSONDecodeError, ValueError) as exc:
        detail = (completed.stderr or output).strip()[:1200]
        raise OcrError("Windows OCR did not return a readable result. " + detail) from exc
    if completed.returncode != 0 or not result.get("ok"):
        raise OcrError(str(result.get("error") or "Windows OCR failed to read this bill."))
    text = result.get("text", "")
    if not isinstance(text, str) or not text.strip():
        raise OcrError("No text was found. Try a clearer scan.")
    return text


def main() -> int:
    parser = argparse.ArgumentParser(description="Read a bill locally using Windows OCR.")
    parser.add_argument("path", type=Path)
    parser.add_argument("--language", default=None, help="Installed OCR language tag, e.g. en-US")
    arguments = parser.parse_args()
    try:
        text = extract_text(arguments.path, language=arguments.language)
    except OcrError as exc:
        print(f"OCR error: {exc}", file=sys.stderr)
        return 1
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8")
    print(text)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
