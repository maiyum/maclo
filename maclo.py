#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
maclo — Convert legacy Word documents to .docx on macOS via LibreOffice.

The key insight: calling ``soffice --headless`` directly crashes on macOS
(``_ＣGSDefaultConnection() is NULL``), but ``open -a LibreOffice --args``
provides the WindowServer connection that headless mode needs.

Usage::

    import maclo
    result = maclo.convert("document.doc", "/tmp/out/")
    # → "/tmp/out/document.docx"

Or from the command line::

    python -m maclo document.doc -o /tmp/out/
"""

import os
import re
import subprocess
import time
from pathlib import Path

__version__ = "1.0.0"
__all__ = ["convert", "convert_many", "find_libreoffice", "LibreOfficeError"]

# Formats LibreOffice can convert (all → .docx)
_SUPPORTED_EXTENSIONS = {".doc", ".dot", ".wps", ".rtf", ".odt"}

# Output format
_DEFAULT_TARGET = "docx"


class LibreOfficeError(Exception):
    """Raised when LibreOffice conversion fails."""


def find_libreoffice():
    """Return the path to the LibreOffice executable, or ``None`` if not found."""
    candidates = [
        "/Applications/LibreOffice.app/Contents/MacOS/soffice",
        "/opt/homebrew/bin/soffice",
        "/usr/local/bin/soffice",
    ]
    for c in candidates:
        if os.path.exists(c):
            return c
    for cmd in ["soffice", "libreoffice"]:
        try:
            result = subprocess.run(
                ["which", cmd], capture_output=True, text=True, timeout=5
            )
            if result.returncode == 0 and result.stdout.strip():
                return result.stdout.strip()
        except Exception:
            pass
    return None


# ── internal helpers ────────────────────────────────────────────

def _cleanup_soffice(*, force=False):
    """Terminate any running LibreOffice processes."""
    try:
        sig = "-9" if force else "-f"  # pkill flags
        subprocess.run(["pkill", sig, "soffice"], capture_output=True, timeout=5)
    except Exception:
        pass


def _safe_stem(filepath):
    """Return a filesystem-safe stem from *filepath*."""
    stem = Path(filepath).stem
    return re.sub(r'[\\/:*?"<>|]', "_", stem)


def _find_output(work_dir, safe_stem, timeout_start):
    """
    Find the converted .docx file in *work_dir*.

    Tries exact match first, then falls back to fuzzy matching for files
    created within the last 10 seconds (handles Chinese / special characters).
    """
    # Exact match
    expected = os.path.join(work_dir, f"{safe_stem}.docx")
    if os.path.isfile(expected) and os.path.getsize(expected) > 0:
        return expected

    # Fuzzy match — recently created .docx files
    for name in sorted(os.listdir(work_dir)):
        if not name.endswith(".docx"):
            continue
        fpath = os.path.join(work_dir, name)
        if not os.path.isfile(fpath) or os.path.getsize(fpath) == 0:
            continue
        if time.time() - os.path.getmtime(fpath) > 10:
            continue
        if safe_stem[:10] in name or name.startswith(safe_stem[:8]):
            return fpath

    return None


# ── public API ──────────────────────────────────────────────────

def convert(filepath, out_dir, *, timeout=90):
    """
    Convert a legacy document to .docx using LibreOffice on macOS.

    Parameters
    ----------
    filepath : str or Path
        Path to the source document.  Supported formats:
        ``.doc``, ``.dot``, ``.wps``, ``.rtf``, ``.odt``.
    out_dir : str or Path
        Directory to write the converted ``.docx`` file into.
    timeout : int, optional
        Maximum seconds to wait for conversion (default 90).

    Returns
    -------
    str
        Absolute path to the converted ``.docx`` file.

    Raises
    ------
    FileNotFoundError
        If LibreOffice is not installed or the source file is missing.
    LibreOfficeError
        If the conversion times out or fails.
    """
    filepath = str(filepath)
    out_dir = str(out_dir)

    # Validate inputs
    ext = os.path.splitext(filepath)[1].lower()
    if ext not in _SUPPORTED_EXTENSIONS:
        raise ValueError(
            f"Unsupported format: {ext}. Supported: {', '.join(sorted(_SUPPORTED_EXTENSIONS))}"
        )

    if not os.path.isfile(filepath):
        raise FileNotFoundError(f"Source file not found: {filepath}")

    lo_path = find_libreoffice()
    if not lo_path:
        raise FileNotFoundError(
            "LibreOffice not found. Install it with:\n"
            "    brew install --cask libreoffice\n"
            "Or download from https://www.libreoffice.org/download"
        )

    os.makedirs(out_dir, exist_ok=True)
    safe_stem = _safe_stem(filepath)

    # ── Kill stale LO processes (open -a can't talk to an existing headless instance) ──
    _cleanup_soffice()
    time.sleep(0.5)

    # ── Launch conversion via open -a ──
    #     This is the key workaround: open -a gives the child process a WindowServer
    #     connection, which LibreOffice headless requires on macOS.
    try:
        subprocess.Popen(
            [
                "open",
                "-a",
                "LibreOffice",
                "--args",
                "--headless",
                "--convert-to",
                _DEFAULT_TARGET,
                "--outdir",
                out_dir,
                filepath,
            ],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
        )
    except Exception as exc:
        raise LibreOfficeError(f"Failed to launch LibreOffice: {exc}") from exc

    # ── Poll for the output file ──
    for _ in range(timeout):
        time.sleep(1)
        result = _find_output(out_dir, safe_stem, time.time())
        if result:
            time.sleep(0.3)  # Let the file finish writing
            _cleanup_soffice()
            return result

    # Timeout
    _cleanup_soffice(force=True)
    raise LibreOfficeError(
        f"LibreOffice conversion timed out after {timeout} s.\n"
        "The source file may be too large, corrupted, or in an unusual format.\n"
        "Try opening it in Word / WPS and re-saving as .docx manually."
    )


def convert_many(filepaths, out_dir, *, timeout=90):
    """
    Convert multiple files.  Returns a dict of ``{input_path: output_path}``.
    Failed conversions are recorded as ``{input_path: None}`` — the function
    does **not** raise on individual failures.
    """
    results = {}
    for fp in filepaths:
        try:
            results[fp] = convert(fp, out_dir, timeout=timeout)
        except Exception:
            results[fp] = None
    return results


# ── CLI ─────────────────────────────────────────────────────────

def _main():
    import argparse

    parser = argparse.ArgumentParser(
        description="Convert legacy Word documents (.doc/.dot/.wps/.rtf/.odt) → .docx on macOS."
    )
    parser.add_argument(
        "files", nargs="+", help="One or more files to convert."
    )
    parser.add_argument(
        "-o",
        "--out-dir",
        default=None,
        help="Output directory (default: same as input file).",
    )
    parser.add_argument(
        "-t",
        "--timeout",
        type=int,
        default=90,
        help="Timeout in seconds (default: 90).",
    )
    parser.add_argument(
        "--version", action="version", version=f"maclo {__version__}"
    )
    args = parser.parse_args()

    for filepath in args.files:
        out_dir = args.out_dir or os.path.dirname(os.path.abspath(filepath))
        try:
            result = convert(filepath, out_dir, timeout=args.timeout)
            print(f"✅ {filepath} → {result}")
        except Exception as exc:
            print(f"❌ {filepath}: {exc}")


if __name__ == "__main__":
    _main()
