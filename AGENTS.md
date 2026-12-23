# AGENTS.md

## Project
Python CLI tool that converts PDF, DOCX, PPTX, XLSX/XLSM, and images to Markdown. Entry point: `file2md` command (registered via `pyproject.toml` → `file2md.cli:main`).

## Setup
```bash
pip install -e .
```
Requires Python 3.9+. Tests: `pip install -e ".[dev]"`, then `pytest`. No lint/typecheck tooling configured.

## Dependencies
- **Tesseract OCR**: Must be installed separately for image conversion. Windows paths are hardcoded in `src/file2md/converters/ocr.py` (`C:\Program Files\Tesseract-OCR\tesseract.exe`, `C:\Program Files (x86)\Tesseract-OCR\tesseract.exe`). If not found in PATH, these are tried automatically.
- **oletools**: Used by the XLSX converter for VBA macro extraction.

## Architecture
- `src/file2md/cli.py` — argparse CLI, handles file collection and output routing
- `src/file2md/converter.py` — dispatcher; maps file extensions to converter functions
- `src/file2md/converters/` — one module per format: `pdf.py`, `docx.py`, `pptx.py`, `xlsx.py`, `image.py`; `ocr.py` and `markdown.py` are shared; `docx_styles.py`, `docx_math.py`, `xlsx_package.py` and `vba.py` are helpers for one format

## Usage
```bash
file2md report.pdf                        # outputs report.pdf.md alongside source
file2md slides.pptx -o summary.md         # custom output path (single file only)
file2md document.docx --stdout            # print to stdout
file2md ./folder/                         # recursive conversion of all supported files
```

## Quirks
- **Output filename**: Original extension is preserved (`file.pdf` → `file.pdf.md`)
- **DOCX converter**: Keeps all elements (text, tables, images) in original document order; performs OCR on embedded images
- **XLSX converter**: Loads the workbook once with openpyxl for formulas and reads calculated values from the sheet XML; extracts VBA macros, shapes, and performs OCR on embedded images
- **`--stdout` with multiple files**: adds separators with filenames between outputs
- **Image OCR**: Skips if Tesseract is not installed (no error, just a note in output)
- **Failures**: a file that fails to convert is reported on stderr and the rest still run; exit code is 1 if any failed
