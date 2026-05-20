# DocConsolidator

Convert all Word (`.docx`) and PDF files in a folder into a **single Markdown file**, ready to upload to Claude or any other AI tool for literary analysis.

---

## Download

**No Python needed.** Grab the latest pre-built `.exe` from the [Releases page](https://github.com/intpw/DocConsolidator/releases/latest) and run it directly — no install required.

---

## Features

- Scans a folder (and all subfolders) for `.pdf` and `.docx` files
- Preserves headings (H1–H4), paragraphs, and tables from Word documents
- Separates PDF pages with dividers
- Merges everything into one clean `.md` file
- Live progress log in the UI
- Works on locked-down corporate PCs — single `.exe`, zero dependencies

---

## Usage

1. Launch `DocConsolidator.exe`
2. **Source Folder** — pick the folder containing your documents
3. **Output File** — choose where to save the result (e.g. `analysis.md`)
4. Click **Convert & Consolidate**
5. Upload the `.md` file to Claude

---

## Supported formats

| Format | Notes |
|--------|-------|
| `.pdf` | Text-based PDFs. Scanned/image PDFs will be blank — run OCR first. |
| `.docx` | Word 2007 and newer. |
| `.doc` | ❌ Not supported. Open in Word → Save As `.docx` first. |

---

## Install as a Python package

```bash
pip install git+https://github.com/intpw/DocConsolidator.git
docconsolidator          # launches the GUI
python -m docconsolidator  # alternative
```

Or clone and install in editable mode:

```bash
git clone https://github.com/intpw/DocConsolidator.git
cd DocConsolidator
pip install -e ".[dev]"
```

---

## Build the `.exe` yourself

Requires Python 3.8+ and pip:

```bat
build.bat
```

The finished `DocConsolidator.exe` will appear in `dist\`. Copy it anywhere.

---

## How releases work

Pushing a version tag triggers GitHub Actions to build the `.exe` on a
Windows runner and publish it as a GitHub Release automatically:

```bash
git tag v1.0.1
git push origin v1.0.1
```

---

## License

MIT
