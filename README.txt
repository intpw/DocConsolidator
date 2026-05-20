DocConsolidator
===============
Converts all Word (.docx) and PDF files in a folder into one Markdown file,
ready to upload to Claude or any other AI tool for literary analysis.

---------------------------------------------------------------------------
WHICH OPTION IS RIGHT FOR ME?
---------------------------------------------------------------------------

  Situation A — Python IS installed on your PC (or a PC you control):
    -> Run build.bat once. It produces DocConsolidator.exe in "dist\".
       Copy that .exe to any PC, no install needed there.

  Situation B — Python is NOT installed anywhere you can access:
    -> Download Python from python.org (no-admin "user install" works).
       Run build.bat, then copy the .exe.
       Alternatively: ask a developer colleague to build it for you.

  Situation C — You just want to run it with Python each time:
    -> pip install pymupdf python-docx
    -> python app.py

---------------------------------------------------------------------------
BUILD STEPS (run once, on any PC with Python 3.8+)
---------------------------------------------------------------------------
  1. Double-click build.bat
  2. Wait ~1-2 minutes while PyInstaller bundles everything
  3. Find DocConsolidator.exe in the new "dist\" subfolder
  4. Copy that ONE .exe file to any Windows PC — it is fully self-contained

  NOTE: The .exe bundles Python internally. The target PC needs nothing
  installed. It runs from a USB drive, network share, or Downloads folder.
  No admin rights required to run it.

---------------------------------------------------------------------------
USAGE
---------------------------------------------------------------------------
  1. Launch DocConsolidator.exe (or python app.py)
  2. Click Browse next to "Source Folder"  — pick the folder with your docs
     (subfolders are included automatically)
  3. Click Browse next to "Output File"    — choose where to save the result
     (name it something like "analysis.md")
  4. Click "Convert & Consolidate"
  5. Upload the resulting .md file directly to Claude

---------------------------------------------------------------------------
SUPPORTED FILE TYPES
---------------------------------------------------------------------------
  .pdf   — PDF documents (text-based PDFs only; scanned image PDFs will
            appear blank — use OCR software first if needed)
  .docx  — Word documents (Office 2007 and newer)

  NOT SUPPORTED: .doc (old Word 97-2003 format)
    Fix: in Word, open the file > File > Save As > Word Document (.docx)

---------------------------------------------------------------------------
OUTPUT FORMAT
---------------------------------------------------------------------------
The output is a single Markdown (.md) file with:
  - A header showing source folder, date, and file count
  - Each document as its own labeled section
  - Word headings (H1-H4) preserved as Markdown headings
  - Tables preserved as Markdown tables
  - PDF pages separated by horizontal rules

---------------------------------------------------------------------------
TIPS FOR CLAUDE
---------------------------------------------------------------------------
  - Upload the .md file directly via the paperclip button in Claude
  - Markdown processes faster than PDF in Claude
  - If the output is very large (500+ pages of content), consider running
    the tool on subfolders separately to keep each file manageable
  - Typical novel-length texts (80-120k words) fit well in one file

---------------------------------------------------------------------------
FILES IN THIS FOLDER
---------------------------------------------------------------------------
  app.py          — full source code (Python 3.8+)
  build.bat       — builds DocConsolidator.exe (needs Python + pip)
  requirements.txt— exact library versions
  README.txt      — this file

---------------------------------------------------------------------------
