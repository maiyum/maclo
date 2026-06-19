# maclo — LibreOffice `.doc` → `.docx` on macOS

A single-file Python module that reliably converts legacy Word documents (`.doc`, `.dot`, `.wps`, `.rtf`, `.odt`) to `.docx` on macOS — without Microsoft Word.

## The problem

Calling LibreOffice headless directly on macOS crashes with:

```
_ＣGSDefaultConnection() is NULL
```

**This affects every tool** that runs `soffice --headless`: unoserver, MarkItDown, Magic-Doc, Haystack LibreOffice Converter, and countless scripts. LibreOffice headless on macOS requires a WindowServer connection, but direct subprocess invocation doesn't provide one. Setting `SＡL_USE_VCLPLUGIN`, `SECURITYSESSIONID`, or using `launchctl asuser` doesn't fix it. The issue persists in LibreOffice 26.x.

## The fix

Use `open -a LibreOffice --args` to launch the headless conversion. The `open -a` command gives the child process a proper GUI-session WindowServer connection, and headless mode then works normally.

## Install

```bash
# Requires LibreOffice (free)
brew install --cask libreoffice
```

Then copy `maclo.py` into your project, or install as a package:

```bash
pip install maclo
```

## Usage

### As a Python library

```python
import maclo

# Convert a single file
result = maclo.convert("legacy_document.doc", "/tmp/output/")
# → "/tmp/output/legacy_document.docx"
```

### As a CLI tool

```bash
python -m maclo legacy_document.doc -o /tmp/output/
```

### Batch conversion

```python
import maclo

files = ["contract.doc", "report.dot", "memo.wps"]
for f in files:
    result = maclo.convert(f, "./converted/")
    print(f"Converted: {result}")
```

## How it works

1. Cleans up any stale LibreOffice processes
2. Runs `open -a LibreOffice --args --headless --convert-to docx --outdir <dir> <file>`
3. Polls for the output file (up to 90 s timeout)
4. Cleans up the LibreOffice process when done

## Requirements

- **macOS only** (tested on macOS 26.x)
- **LibreOffice** installed in `/Applications` (tested with LibreOffice 26.x)

## Known limitations

- **Kills existing LibreOffice processes** — Before each conversion, the module terminates any running `soffice` process. If you have LibreOffice open with unsaved work, save it first.
- **Not for server use** — The process kill / `open -a` approach is designed for single conversions. For server use, run the conversions in a container (Docker) where the Linux headless mode works correctly.
- **Timeout** — Files larger than ~500 MB may exceed the 90-second timeout. Adjust with `maclo.convert(filepath, outdir, timeout=300)`.

## Alternatives (when this doesn't fit)

| Scenario | Solution |
|----------|----------|
| Linux server | `soffice --headless --convert-to docx` works directly |
| Windows | `soffice --headless` or Word COM (`win32com`) |
| Docker / CI | Run LibreOffice in a Linux container |
| Need to keep LO running | Use `unoserver` on Linux (macOS: see "The problem" above) |

## License

MIT
