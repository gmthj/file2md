# file2md

Convert files to lightweight Markdown for efficient LLM token usage.

## Supported Formats

| Format | Extension | Notes |
|---|---|---|
| PDF | `.pdf` | Text by page, headings, ruled tables, OCR for scanned pages |
| Word | `.docx` | Headings, paragraphs, links, lists, tables, equations (LaTeX), footnotes, comments, images (OCR) in original order |
| PowerPoint | `.pptx`, `.pptm` | Slides as sections, bullets as lists, tables, charts, SmartArt, images (OCR), speaker notes |
| Excel | `.xlsx`, `.xlsm` | Tables, formulas, comments, charts, VBA macros, shapes, images (OCR) |
| Images | `.jpg`, `.jpeg`, `.png`, `.bmp`, `.tiff`, `.tif`, `.webp`, `.gif` | OCR text + metadata |

## Install

```bash
pip install -e .
```

### Image OCR

OCR of images, embedded pictures and scanned PDF pages uses [Tesseract](https://github.com/tesseract-ocr/tesseract). Install it separately for your OS:

```bash
# Windows
# https://github.com/UB-Mannheim/tesseract/wiki

# macOS
brew install tesseract

# Ubuntu
sudo apt install tesseract-ocr
```

## Usage

```bash
# Single file
file2md report.pdf

# Custom output path
file2md slides.pptx -o summary.md

# Print to stdout
file2md document.docx --stdout

# Directory — recursively converts all supported files
file2md ./folder/

# Mixed files, directories and wildcards
file2md report.pdf ./data/ "scans/*.png"

# Skip OCR, or OCR another language (needs its Tesseract language pack)
file2md ./folder/ --no-ocr
file2md scan.pdf --ocr-lang deu

# Limit how many files are converted at the same time
file2md ./folder/ -j 2
```

## Output

Converted `.md` files are written alongside the source file, preserving the original extension:

```
report.pdf  ->  report.pdf.md
slides.pptx ->  slides.pptx.md
document.docx -> document.docx.md
```

### Word (.docx)

The DOCX converter:
- Preserves original document order (text, tables, images interleaved)
- Performs OCR on embedded images
- Formats headings, lists, and tables appropriately

### Excel (.xlsx / .xlsm)

The Excel converter captures:
- **Cell values** and **formulas** (displayed after values)
- **Cell comments** and **charts** (title and data ranges)
- Runs of empty rows or columns are shortened to one
- **Shapes & controls** (buttons, rectangles, textboxes) with assigned macros
- **Embedded images** with OCR text extraction
- **VBA macro source code** extracted from the workbook
