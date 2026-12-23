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

Each converter is a function `convert_<module>(filepath) -> str` returning the complete Markdown. Converters never write files or print; `cli.py` does all output. To add a format, write the converter and add its extensions to `HANDLERS` in `converter.py`; directory scanning picks them up from there.

`cli.py` reports a converter that raises and moves on to the next file. Converters should therefore raise when the main content can't be read, but swallow errors in optional extras (OCR, VBA, shapes, charts) so the rest of the file is still output.

## Performance design

- **Imports are lazy.** `converter.py` imports a converter only when a file needs it, and pytesseract and oletools load on first use. A top-level import of a format library in `cli.py`, `converter.py` or `ocr.py` slows down every run (a test guards this).
- **Files run in worker processes, OCR in threads.** PyMuPDF is not thread-safe, so files are never converted in threads. `ocr.py` settings are per process; `cli.py` passes them to workers through the pool initializer.
- **OCR is asynchronous.** `EmbeddedImages.markdown` may return a `Future`, so put its result in a list and combine with `join_parts`, not `str.join`. The queue is bounded: code running inside the OCR pool must not submit to it, or it can deadlock.

## Format details that are easy to break

- **DOCX is read from the raw XML** (`_walk`, `_iter_children`), because python-docx skips hyperlinks, content controls, notes and images, and is slow on styles and tables. Tracked deletions and the table of contents are skipped on purpose.
- **DOCX lists are buffered** in `list_items`; call `_flush_list()` before appending anything else to `parts`, or the output order changes.
- **XLSX cells come from `ws._cells`**, not `iter_rows()`, which creates every cell up to the furthest one and can take minutes.
- **XLSX part numbers don't follow sheet order**: resolve parts through relationships as `xlsx_package.Package` does, never by building `drawing{N}.xml` from the sheet index.
- **PDF pages are OCR'd only if they look like scans** (`_is_scan`), so text inside images on ordinary pages is not extracted. PyMuPDF's table finder prints an advert to stdout, which `pdf.py` turns off.
