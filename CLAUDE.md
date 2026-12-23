# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

@AGENTS.md

The notes below add to AGENTS.md. Where the two disagree, this file matches the code's actual behavior.

## Running from source

`pip install -e .` does not install `oletools`, and `converter.py` imports every converter eagerly, so without it the whole CLI fails, not just XLSX:

```bash
pip install -e . oletools
```

The `file2md` command runs whichever checkout was last installed with `-e`, which may not be this one (e.g. in a git worktree). To be sure you are running this checkout's code, from the repo root:

```powershell
$env:PYTHONPATH = "src"; python -m file2md path\to\file.docx --stdout
```

There are no tests; verify changes by converting a sample file with `--stdout`.

## Converter contract

Each converter is a function `convert_<format>(filepath) -> str` returning the complete Markdown. Converters never write files or print; `cli.py` does all output. To add a format, write the converter and register its extensions in `HANDLERS` in `converter.py`; directory scanning picks them up from there.

`cli.py` stops the whole run at the first conversion that raises, so converters swallow errors in optional extras (OCR, VBA, shapes) and only let failures of the main content propagate.

## Cross-module coupling

- **Tesseract path**: `image.py` sets pytesseract's global `tesseract_cmd` at import time. `docx.py` and `xlsx.py` call pytesseract directly and rely on `converter.py` having imported `image.py`. Importing either one on its own skips the Windows path fallback.
- **OCR is implemented three times**, in `image.py`, `docx.py` and `xlsx.py`. Only `image.py` reports missing Tesseract in the output; the other two drop OCR text silently.
- **DOCX and XLSX read the file twice**: through their library, and as a raw zip for what the library doesn't expose (images, VML/drawing shapes).

## Format details that are easy to break

- **DOCX lists are buffered** in `list_items`; call `flush_list()` before appending anything else to `parts`, or the output order changes.
- **DOCX images inside table cells are not output**: tables are rendered from `cell.text` only.
- **XLSX drawing part numbers don't follow sheet order**: resolve them through relationships with `_get_sheet_drawings`, never by building `drawing{N}.xml` from the sheet index.
