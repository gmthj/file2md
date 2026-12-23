# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

@AGENTS.md

The notes below add to AGENTS.md. Where the two disagree, this file matches the code's actual behavior.

## Running from source

The `file2md` command runs whichever checkout was last installed with `-e`, which may not be this one (e.g. in a git worktree). To be sure you are running this checkout's code, from the repo root:

```powershell
$env:PYTHONPATH = "src"; python -m file2md path\to\file.docx --stdout
```

## Tests

```bash
pip install -e ".[dev]"
pytest
pytest tests/test_docx.py::test_numbered_and_nested_lists   # single test
```

Tests always run against this checkout's `src`. They build their input files on the fly and replace OCR with a stub (`tests/conftest.py`), so real Tesseract output is only exercised by running the CLI on a sample file.

## Converter contract

Each converter is a function `convert_<format>(filepath) -> str` returning the complete Markdown. Converters never write files or print; `cli.py` does all output. To add a format, write the converter and register its extensions in `HANDLERS` in `converter.py`; directory scanning picks them up from there.

`cli.py` reports a converter that raises and moves on to the next file. Converters should therefore raise when the main content can't be read, but swallow errors in optional extras (OCR, VBA, shapes, charts) so the rest of the file is still output.

All OCR goes through `converters/common.py`, which also sets the Tesseract path on import. Don't call pytesseract from a converter. Build tables with `markdown_table`, which escapes pipes and flattens newlines in cells.

## Format details that are easy to break

- **DOCX content is read by walking the XML** (`_walk`, `_iter_blocks`), because python-docx's `runs` and `paragraphs` skip hyperlinks, content controls and images. Tracked deletions and the table of contents are skipped on purpose.
- **DOCX lists are buffered** in `list_items`; call `flush_list()` before appending anything else to `parts`, or the output order changes.
- **XLSX workbooks are read three ways**: openpyxl for values, openpyxl for formulas, and the raw zip for images and shapes.
- **XLSX drawing part numbers don't follow sheet order**: resolve them through relationships with `_get_sheet_drawings`, never by building `drawing{N}.xml` from the sheet index.
- **PDF pages are only OCR'd when they have no text layer**, so text inside images on ordinary pages is not extracted.
