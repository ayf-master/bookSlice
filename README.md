# bookSlice — Local Ebook and Textbook Slicing Tool

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Python](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](https://www.python.org/)

English | [简体中文](README.zh-CN.md)

Extract only the chapters and sections you need from long textbooks, ebooks, and scanned PDFs. All processing runs locally on your computer, and files are never uploaded to a cloud service.

Supported export formats:

- **Word (`.docx`)**: keeps the original layout, images, tables, headers, and footers for Word documents. For scanned PDFs, bookSlice removes running headers and page numbers, rebuilds paragraphs, detects multi-level headings, and preserves figures and tables as cropped images.
- **PDF**: slices by chapter boundaries, including precise intra-page cuts when multiple sections appear on the same page.
- **TXT / Markdown**: clean plain text for reading, searching, or further processing with AI tools.
- **Page images**: rendered slice pages packaged as a ZIP archive.

## Key Features

- Local web interface with drag-and-drop upload, chapter search, and three-state tree selection.
- Supports `.docx` and `.pdf` files.
- Detects Word headings, TOC fields, Chinese heading styles, and font-based heading heuristics.
- Reads PDF outlines and bookmarks.
- Uses the built-in Windows OCR engine for scanned PDFs, including table-of-contents pages, footer page numbers, and body text.
- Expands deeper headings on demand in scanned PDFs, including `3.1.1`, `1.`, `（1）`, and textbook section labels.
- Every heading level can be selected independently.
- Uses intra-page anchors, so two sections beginning on the same page can still be cut precisely.
- Caches OCR line layouts inside each session for faster repeated expansion and export.

## Local Startup

### Recommended: Cross-Platform Launcher

```bash
python start.py
```

The launcher automatically:

1. Checks whether the current Python environment already has the required runtime dependencies.
2. Creates `.venv` and installs `requirements.txt` if dependencies are missing.
3. Checks whether the selected port is available.
4. Starts a local server using Waitress when available, with Flask as a fallback.
5. Opens the browser automatically.
6. Listens only on `127.0.0.1:5000` by default.

Common options:

```bash
python start.py --port 5001      # Use a different port
python start.py --no-browser     # Do not open the browser automatically
python start.py --host 0.0.0.0   # Allow LAN access; verify your network environment first
```

### Windows Shortcut

- Double-click `run.bat`. It calls the same `start.py` launcher.
- You can also run `python start.py` in a terminal.
- For convenient access, create a desktop shortcut targeting `run.bat` or your Python launcher.

### macOS / Linux

```bash
./start.sh
```

You can also run:

```bash
python3 start.py
```

### Manual Dependency Installation

```bash
python -m pip install -r requirements.txt
python app.py
```

## System Requirements

- Python 3.10 or newer.
- Windows 10/11: full support for scanned PDF OCR and Word COM image rendering.
- macOS / Linux: supports Word parsing and slicing, regular PDFs, and text exports. Windows OCR and Word COM rendering are skipped automatically.
- Microsoft Word is required only when rendering `.docx` slices to page images. Open Word once manually before use so activation is complete.

## How to Use

1. Run `python start.py` or double-click `run.bat`.
2. Open the local address shown in the terminal.
3. Upload a `.docx` or `.pdf` file.
4. Select chapters in the tree. Nodes marked with **＋** in scanned PDFs can be expanded to discover deeper headings.
5. Choose the export formats and download the result.

## Table of Contents Detection

### Word (`.docx`)

| Mode | Trigger |
|---|---|
| `styles` | The document uses heading styles such as Heading 1–9, 标题 1–9, or 一级标题 |
| `toc` | No heading styles are present, but a Word TOC field exists |
| `heuristic` | No heading styles are present; headings are inferred from explicit font size and bold formatting |
| `plain` | All automatic modes fail; the interface falls back to paragraph-by-paragraph selection |

### PDF

| Case | Behavior |
|---|---|
| PDF with bookmarks | Builds the chapter tree directly from bookmarks |
| PDF without bookmarks but with a text layer | Falls back to page-by-page selection and shows a short preview for each page |
| Scanned PDF | Uses Windows OCR to recognize the table of contents, footer page numbers, and physical page mapping. Body headings are detected when a tree node is expanded |
| Scanned PDF with failed TOC recognition | Falls back to page-by-page selection |

OCR notes:

- Initial parsing recognizes footer page numbers and usually takes about 30–60 seconds for a scanned book.
- OCR may contain occasional recognition errors, especially in uncommon characters, punctuation, or formulas.
- On-demand expansion only scans pages within the selected section.
- Layout results are cached and reused for later expansion and export operations.

Printed tables of contents usually contain only chapter and section levels. In bookSlice, nodes marked with **＋** can be expanded to discover deeper headings in scanned PDFs:

- Multi-level numbering such as `3.1.1` and `3.2.4`
- Single-level numbering such as `1.` and `2.`
- Parenthesized numbering such as `（1）` and `（2）`
- Textbook labels such as “问题与讨论”, “实践与体验”, “拓展链接”, and “思考与练习”

Each heading records both its PDF page and its vertical position on that page. After selecting any heading:

- Word, TXT, and Markdown output start at the heading position and stop before the next heading.
- PDF output applies a crop box to preserve the exact page range without re-encoding the original scanned image.
- Sections sharing the same page can be separated precisely.

## Privacy and Temporary Files

- The server listens only on `127.0.0.1` by default.
- Uploaded files and generated slices are stored locally under `tmp/` and cleaned automatically after 24 hours.
- The repository does not commit `tmp/`, `out/`, or any user-uploaded textbooks and generated slices.
- Do not upload complete copyrighted textbooks in GitHub Issues or Pull Requests.

## Testing

Install development dependencies:

```bash
python -m pip install -r requirements-dev.txt
```

Run the tests:

```bash
python -m pytest tests/ -q
```

The tests use synthetic documents and do not depend on copyrighted textbooks.

## Project Structure

```text
start.py                       Cross-platform launcher: virtualenv, dependencies, server, browser
run.bat / start.sh             Windows / macOS / Linux launchers
app.py                         Flask routes, selection handling, and lazy-expansion API
config.py                      Upload limits, DPI, cleanup interval, and other settings
services/
  docx_parser.py               Word heading detection and chapter tree construction
  pdf_tools.py                 PDF bookmarks, page-range and intra-page slicing, text export
  pdf_ocr.py                   Windows OCR, TOC parsing, footer mapping, layout cache
  pdf_heading_discovery.py     Multi-level body heading discovery and intra-page anchors
  pdf_docx_builder.py          Scanned PDF to structured Word / TXT / Markdown
  slicer.py                    Word document slicing
  text_exporter.py             Word to TXT / Markdown export
  renderer.py / render_worker.py  Word COM rendering to PDF / PNG
  cleanup.py                   Temporary-file cleanup
templates/ static/             Frontend pages and assets
tests/                         Synthetic fixtures and automated tests
```

## Known Limitations

- Word slicing copies the original document and removes elements outside the selection. Cross-references pointing to removed content may display “undefined bookmark”.
- List numbering may restart when content across removed paragraphs is combined.
- OCR is powered by the built-in Windows OCR engine. A small number of uncommon characters, punctuation marks, and formulas may still be recognized incorrectly.
- Figures and complex tables are preserved as cropped page images in Word rather than converted into editable Word tables.
- Deep heading detection in scanned PDFs runs on demand. The first expansion performs OCR on the selected section’s pages; later operations reuse the cached layout.
- Legacy `.doc` files are not supported.
- The default maximum upload size is 200 MB.

## Contributing

Issues and Pull Requests are welcome. See [CONTRIBUTING.md](CONTRIBUTING.md) for development setup, testing, and contribution guidelines.

## License

This project is licensed under the [MIT License](LICENSE).
