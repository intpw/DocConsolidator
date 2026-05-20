#!/usr/bin/env python3
"""
DocConsolidator - Convert and merge Word & PDF documents into a single Markdown file
"""

import os
import sys
import threading
from pathlib import Path
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from datetime import datetime


# ---------------------------------------------------------------------------
# Text extraction
# ---------------------------------------------------------------------------

def _heading_prefix(style_val: str) -> str:
    """Map a Word heading style XML value to a Markdown heading prefix."""
    v = (style_val or "").lower().replace(" ", "")
    for level, prefix in [(1, "# "), (2, "## "), (3, "### "), (4, "#### ")]:
        if v == f"heading{level}":
            return prefix
    return ""


def extract_docx(filepath: Path) -> str:
    from docx import Document  # type: ignore

    NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

    def _texts(elem):
        return "".join(n.text or "" for n in elem.iter(f"{{{NS}}}t"))

    def _cell_text(tc):
        lines = []
        for p in tc.findall(f".//{{{NS}}}p"):
            t = _texts(p).strip()
            if t:
                lines.append(t)
        return " ".join(lines)

    doc = Document(str(filepath))
    parts = []

    for elem in doc.element.body:
        tag = elem.tag.split("}")[-1] if "}" in elem.tag else elem.tag

        if tag == "p":
            text = _texts(elem).strip()
            if not text:
                continue
            style_elem = elem.find(f".//{{{NS}}}pStyle")
            style_val = ""
            if style_elem is not None:
                style_val = style_elem.get(f"{{{NS}}}val", "")
            prefix = _heading_prefix(style_val)
            parts.append(f"{prefix}{text}")

        elif tag == "tbl":
            rows = elem.findall(f".//{{{NS}}}tr")
            md_rows = []
            for i, row in enumerate(rows):
                cells = [_cell_text(tc) for tc in row.findall(f"{{{NS}}}tc")]
                if not cells:
                    continue
                md_rows.append("| " + " | ".join(cells) + " |")
                if i == 0:
                    md_rows.append("| " + " | ".join(["---"] * len(cells)) + " |")
            if md_rows:
                parts.append("\n".join(md_rows))

    return "\n\n".join(parts)


def extract_pdf(filepath: Path) -> str:
    import fitz  # type: ignore  (PyMuPDF)

    doc = fitz.open(str(filepath))
    pages = []
    for page in doc:
        text = page.get_text().strip()
        if text:
            pages.append(text)
    doc.close()
    return "\n\n---\n\n".join(pages)


# ---------------------------------------------------------------------------
# Consolidation worker (runs on a background thread)
# ---------------------------------------------------------------------------

SUPPORTED_SUFFIXES = {".pdf", ".docx"}


def find_files(folder: str) -> list:
    found = []
    for root, _, files in os.walk(folder):
        for f in sorted(files):
            p = Path(root) / f
            if p.suffix.lower() in SUPPORTED_SUFFIXES:
                found.append(p)
            elif p.suffix.lower() == ".doc":
                found.append(("DOC_UNSUPPORTED", p))
    return found


def consolidate(source_folder: str, output_path: str, log_fn, done_fn):
    try:
        raw = find_files(source_folder)
        if not raw:
            log_fn("No supported files found (.pdf, .docx)")
            log_fn("Tip: .doc (old Word format) must be converted to .docx first.")
            done_fn(False)
            return

        # Separate supported files from unsupported (.doc) entries
        files = []
        unsupported = []
        for item in raw:
            if isinstance(item, tuple):
                unsupported.append(item[1])
            else:
                files.append(item)

        total = len(files)
        log_fn(f"Found {total} supported file(s)" +
               (f", {len(unsupported)} skipped (.doc)" if unsupported else "") + "\n")

        sections = [
            f"# Consolidated Document\n\n"
            f"**Source folder:** `{source_folder}`  \n"
            f"**Generated:** {datetime.now().strftime('%Y-%m-%d %H:%M')}  \n"
            f"**Files included:** {total}\n\n"
            f"---"
        ]

        for i, fp in enumerate(files, 1):
            rel = fp.relative_to(source_folder)
            log_fn(f"[{i}/{total}] {fp.name}")
            try:
                suffix = fp.suffix.lower()
                if suffix == ".pdf":
                    content = extract_pdf(fp)
                elif suffix == ".docx":
                    content = extract_docx(fp)
                else:
                    content = f"[Unsupported format: {suffix}]"
                log_fn(f"  OK — {len(content):,} characters\n")
            except Exception as e:
                content = f"[ERROR reading file: {e}]"
                log_fn(f"  ERROR: {e}\n")

            sections.append(
                f"\n\n---\n\n"
                f"## [{i}] {fp.stem}\n\n"
                f"*Source: `{rel}`*\n\n"
                f"{content.strip()}"
            )

        if unsupported:
            skipped = "\n".join(f"- `{f.name}`" for f in unsupported)
            sections.append(
                f"\n\n---\n\n"
                f"## Skipped Files (legacy .doc format)\n\n"
                f"These files were not converted. Open each in Word and Save As .docx:\n\n"
                f"{skipped}"
            )

        output = "\n".join(sections)
        out_path = Path(output_path)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(output, encoding="utf-8")

        size_kb = out_path.stat().st_size / 1024
        log_fn(f"\nDone! Output: {out_path}")
        log_fn(f"Size: {size_kb:.1f} KB  |  {len(output):,} characters")
        done_fn(True)

    except Exception as e:
        log_fn(f"\nFATAL ERROR: {e}")
        import traceback
        log_fn(traceback.format_exc())
        done_fn(False)


# ---------------------------------------------------------------------------
# GUI
# ---------------------------------------------------------------------------

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("DocConsolidator")
        self.geometry("720x560")
        self.minsize(600, 480)
        self.configure(bg="#f0f0f0")
        self._build_ui()
        self.after(100, self._check_deps)

    # ------------------------------------------------------------------
    def _build_ui(self):
        PADX, PADY = 12, 6

        # ---- Source folder row ----
        tk.Label(self, text="Source Folder:", bg="#f0f0f0", anchor="w").pack(
            fill="x", padx=PADX, pady=(PADY * 2, 2)
        )
        src_row = tk.Frame(self, bg="#f0f0f0")
        src_row.pack(fill="x", padx=PADX)
        self.src_var = tk.StringVar()
        tk.Entry(src_row, textvariable=self.src_var, font=("Consolas", 9)).pack(
            side="left", fill="x", expand=True
        )
        tk.Button(
            src_row, text="Browse…", command=self._browse_src, width=9
        ).pack(side="right", padx=(6, 0))

        # ---- Output file row ----
        tk.Label(self, text="Output File (.md):", bg="#f0f0f0", anchor="w").pack(
            fill="x", padx=PADX, pady=(PADY, 2)
        )
        out_row = tk.Frame(self, bg="#f0f0f0")
        out_row.pack(fill="x", padx=PADX)
        self.out_var = tk.StringVar()
        tk.Entry(out_row, textvariable=self.out_var, font=("Consolas", 9)).pack(
            side="left", fill="x", expand=True
        )
        tk.Button(
            out_row, text="Browse…", command=self._browse_out, width=9
        ).pack(side="right", padx=(6, 0))

        # ---- Run button ----
        self.run_btn = tk.Button(
            self,
            text="Convert & Consolidate",
            command=self._run,
            bg="#0055bb",
            fg="white",
            activebackground="#0044aa",
            activeforeground="white",
            font=("", 11, "bold"),
            pady=10,
            relief="flat",
            cursor="hand2",
        )
        self.run_btn.pack(fill="x", padx=PADX, pady=PADY * 2)

        # ---- Progress bar ----
        self.progress = ttk.Progressbar(self, mode="indeterminate", length=200)
        self.progress.pack(fill="x", padx=PADX)

        # ---- Log area ----
        tk.Label(self, text="Log:", bg="#f0f0f0", anchor="w").pack(
            fill="x", padx=PADX, pady=(PADY, 2)
        )
        self.log = scrolledtext.ScrolledText(
            self,
            height=14,
            state="disabled",
            font=("Consolas", 9),
            bg="#1e1e1e",
            fg="#d4d4d4",
            insertbackground="white",
        )
        self.log.pack(fill="both", expand=True, padx=PADX, pady=(0, PADX))

    # ------------------------------------------------------------------
    def _check_deps(self):
        missing = []
        try:
            import fitz  # noqa: F401
        except ImportError:
            missing.append("pymupdf  — needed for PDF files")
        try:
            from docx import Document  # noqa: F401
        except ImportError:
            missing.append("python-docx  — needed for Word files")

        if missing:
            msg = (
                "One or more required libraries are missing:\n\n  "
                + "\n  ".join(missing)
                + "\n\nFix: open a terminal and run:\n\n  pip install pymupdf python-docx\n\n"
                + "Then restart the app."
            )
            messagebox.showwarning("Missing Libraries", msg)
            self._append_log("WARNING: " + msg.replace("\n\n", " | "))

    # ------------------------------------------------------------------
    def _browse_src(self):
        folder = filedialog.askdirectory(title="Select Source Folder")
        if not folder:
            return
        self.src_var.set(folder)
        if not self.out_var.get():
            default = str(Path(folder).parent / "consolidated.md")
            self.out_var.set(default)

    def _browse_out(self):
        path = filedialog.asksaveasfilename(
            title="Save Consolidated File As",
            defaultextension=".md",
            filetypes=[
                ("Markdown", "*.md"),
                ("Text file", "*.txt"),
                ("All files", "*.*"),
            ],
        )
        if path:
            self.out_var.set(path)

    # ------------------------------------------------------------------
    def _append_log(self, msg: str):
        self.log.config(state="normal")
        self.log.insert("end", msg + "\n")
        self.log.see("end")
        self.log.config(state="disabled")

    def _run(self):
        src = self.src_var.get().strip()
        out = self.out_var.get().strip()

        if not src or not Path(src).is_dir():
            messagebox.showerror("Error", "Please select a valid source folder.")
            return
        if not out:
            messagebox.showerror("Error", "Please specify an output file path.")
            return

        # Clear log and disable button
        self.log.config(state="normal")
        self.log.delete("1.0", "end")
        self.log.config(state="disabled")
        self.run_btn.config(state="disabled")
        self.progress.start(10)
        self._append_log(f"Source : {src}")
        self._append_log(f"Output : {out}\n")

        threading.Thread(
            target=consolidate,
            args=(
                src,
                out,
                lambda m: self.after(0, self._append_log, m),
                lambda ok: self.after(0, self._on_done, ok),
            ),
            daemon=True,
        ).start()

    def _on_done(self, success: bool):
        self.progress.stop()
        self.run_btn.config(state="normal")
        if success:
            messagebox.showinfo(
                "Complete",
                f"All done!\n\nOutput file:\n{self.out_var.get()}"
            )
        else:
            messagebox.showerror(
                "Failed",
                "Consolidation failed — check the log for details."
            )


# ---------------------------------------------------------------------------

if __name__ == "__main__":
    App().mainloop()
