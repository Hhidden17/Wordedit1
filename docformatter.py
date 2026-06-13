"""
DocFormatter — Herman's Word Document Formatting Tool
======================================================
Modes:
  1. Type & Export  — write text in the app, export as a formatted .docx
  2. Reformat Existing — load any .docx and apply the standard preset

Preset:
  - Font:             Times New Roman, 12pt
  - Line spacing:     1.15 (multiple)
  - Para spacing:     0pt before / 6pt after  (visual gap between paragraphs)
  - Margins:          2.54 cm all sides
  - Alignment:        Justified
  - Text colour:      Black (overrides any coloured text)

Text Cleanup (applied automatically):
  - Double spaces collapsed to single
  - Trailing spaces stripped from each line
  - More than one consecutive blank paragraph collapsed to one

Requirements:
  pip install python-docx
"""

import os
import re
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    from docx import Document
    from docx.shared import Pt, Cm, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("ERROR: python-docx is not installed.")
    print("Run:  pip install python-docx")
    input("Press Enter to exit.")
    raise SystemExit


# ─────────────────────────────────────────────────────────────────────────────
# Formatting Constants
# ─────────────────────────────────────────────────────────────────────────────
FONT_NAME    = "Times New Roman"
FONT_SIZE    = Pt(12)
LINE_SPACING = 1.15
MARGIN       = Cm(2.54)
PARA_AFTER   = Pt(6)          # Space after each paragraph (visual separation)
BLACK        = RGBColor(0, 0, 0)


# ─────────────────────────────────────────────────────────────────────────────
# Text Cleanup
# ─────────────────────────────────────────────────────────────────────────────

def clean_plain_text(text):
    """
    Clean raw text before creating a document from it.
    - Collapses multiple spaces to one
    - Strips trailing spaces from each line
    - Collapses 2+ consecutive blank lines to one
    """
    # Collapse multiple spaces (but not newlines) to one
    text = re.sub(r'[ \t]{2,}', ' ', text)

    # Strip trailing whitespace from every line
    lines = [line.rstrip() for line in text.split('\n')]

    # Collapse consecutive blank lines to at most one
    cleaned = []
    prev_blank = False
    for line in lines:
        is_blank = (line.strip() == '')
        if is_blank and prev_blank:
            continue          # skip the extra blank
        cleaned.append(line)
        prev_blank = is_blank

    return '\n'.join(cleaned)


def clean_run_text(run):
    """Collapse double spaces inside a run's text."""
    if run.text:
        run.text = re.sub(r'[ \t]{2,}', ' ', run.text)


def remove_excess_blank_paragraphs(doc):
    """
    In an existing document, remove consecutive blank paragraphs,
    keeping at most one blank paragraph between blocks of text.
    """
    paragraphs = doc.paragraphs
    prev_blank = False
    to_remove = []
    for para in paragraphs:
        is_blank = (para.text.strip() == '')
        if is_blank and prev_blank:
            to_remove.append(para)
        prev_blank = is_blank

    for para in to_remove:
        p = para._element
        p.getparent().remove(p)


# ─────────────────────────────────────────────────────────────────────────────
# Core Formatting Logic
# ─────────────────────────────────────────────────────────────────────────────

def _set_run_font(run):
    """Force Times New Roman 12pt black on a run, including the XML theme font."""
    run.font.name  = FONT_NAME
    run.font.size  = FONT_SIZE
    run.font.color.rgb = BLACK

    # Also write directly to XML so Word's theme doesn't override it
    rpr = run._r.get_or_add_rPr()
    rFonts = rpr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rpr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"),    FONT_NAME)
    rFonts.set(qn("w:hAnsi"),    FONT_NAME)
    rFonts.set(qn("w:cs"),       FONT_NAME)
    rFonts.set(qn("w:eastAsia"), FONT_NAME)


def _apply_para_format(para):
    """Apply spacing, alignment, and line spacing to a paragraph."""
    fmt = para.paragraph_format
    fmt.alignment         = WD_ALIGN_PARAGRAPH.JUSTIFY
    fmt.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    fmt.line_spacing      = LINE_SPACING
    fmt.space_before      = Pt(0)
    fmt.space_after       = PARA_AFTER


def apply_preset(doc):
    """Apply the full formatting preset to a Document object."""

    # 1. Remove excess blank paragraphs first
    remove_excess_blank_paragraphs(doc)

    # 2. Page margins
    for section in doc.sections:
        section.top_margin    = MARGIN
        section.bottom_margin = MARGIN
        section.left_margin   = MARGIN
        section.right_margin  = MARGIN

    # 3. Body paragraphs
    for para in doc.paragraphs:
        _apply_para_format(para)
        for run in para.runs:
            clean_run_text(run)
            _set_run_font(run)

    # 4. Text inside table cells
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    _apply_para_format(para)
                    for run in para.runs:
                        clean_run_text(run)
                        _set_run_font(run)

    return doc


def create_from_text(text, output_path):
    """Create a new .docx from plain text with cleanup applied."""
    text = clean_plain_text(text)

    doc = Document()

    # Remove the default empty paragraph Word adds
    for para in doc.paragraphs:
        p = para._element
        p.getparent().remove(p)

    for line in text.split('\n'):
        doc.add_paragraph(line)

    apply_preset(doc)
    doc.save(output_path)


def reformat_existing(input_path, output_path):
    """Load an existing .docx, clean it up, and apply the formatting preset."""
    doc = Document(input_path)
    apply_preset(doc)
    doc.save(output_path)


# ─────────────────────────────────────────────────────────────────────────────
# GUI
# ─────────────────────────────────────────────────────────────────────────────

BG     = "#f5f5f5"
ACCENT = "#1a4f8a"
GREEN  = "#1a6b3c"
BTN_FG = "white"
PAD    = 10


class FormatterApp:
    def __init__(self, root):
        self.root = root
        self.root.title("DocFormatter")
        self.root.geometry("720x560")
        self.root.minsize(600, 480)
        self.root.configure(bg=BG)

        self._build_header()
        self._build_notebook()
        self._build_status_bar()

    # ── Header ────────────────────────────────────────────────────────────────
    def _build_header(self):
        header = tk.Frame(self.root, bg=ACCENT, pady=8)
        header.pack(fill="x")
        tk.Label(
            header,
            text="  DocFormatter",
            font=("Helvetica", 14, "bold"),
            bg=ACCENT, fg="white", anchor="w"
        ).pack(side="left", padx=PAD)
        tk.Label(
            header,
            text="Times New Roman 12 · 1.15 spacing · Black text · Clean",
            font=("Helvetica", 9),
            bg=ACCENT, fg="#cce0ff", anchor="e"
        ).pack(side="right", padx=PAD)

    # ── Notebook ──────────────────────────────────────────────────────────────
    def _build_notebook(self):
        style = ttk.Style()
        style.theme_use("clam")
        style.configure("TNotebook",     background=BG, borderwidth=0)
        style.configure("TNotebook.Tab", padding=[12, 5], font=("Helvetica", 10))
        style.configure("TFrame",        background=BG)

        nb = ttk.Notebook(self.root)
        nb.pack(fill="both", expand=True, padx=PAD, pady=(PAD, 0))

        self.tab_type     = ttk.Frame(nb)
        self.tab_reformat = ttk.Frame(nb)

        nb.add(self.tab_type,     text="  ✏  Type & Export  ")
        nb.add(self.tab_reformat, text="  📂  Reformat Existing  ")

        self._build_type_tab()
        self._build_reformat_tab()

    # ── Tab 1: Type & Export ──────────────────────────────────────────────────
    def _build_type_tab(self):
        f = self.tab_type

        tk.Label(f, text="Type or paste your text here:",
                 bg=BG, anchor="w", font=("Helvetica", 10)).pack(
            fill="x", padx=PAD, pady=(PAD, 2))

        text_frame = tk.Frame(f, bg=BG)
        text_frame.pack(fill="both", expand=True, padx=PAD)

        sb = tk.Scrollbar(text_frame)
        sb.pack(side="right", fill="y")

        self.text_area = tk.Text(
            text_frame, wrap="word",
            font=("Georgia", 11),
            yscrollcommand=sb.set,
            padx=10, pady=10,
            relief="solid", bd=1,
            bg="white"
        )
        self.text_area.pack(fill="both", expand=True)
        sb.config(command=self.text_area.yview)

        btn_row = tk.Frame(f, bg=BG)
        btn_row.pack(fill="x", padx=PAD, pady=PAD)

        tk.Button(
            btn_row, text="Clear", width=10,
            command=self._clear_text,
            bg="#e0e0e0", relief="flat", cursor="hand2"
        ).pack(side="left")

        tk.Button(
            btn_row, text="Export to .docx  →", width=18,
            command=self._export_text,
            bg=GREEN, fg=BTN_FG, relief="flat", cursor="hand2",
            font=("Helvetica", 10, "bold")
        ).pack(side="right")

    # ── Tab 2: Reformat Existing ──────────────────────────────────────────────
    def _build_reformat_tab(self):
        f = self.tab_reformat
        self.selected_file = None

        # File picker
        file_box = tk.LabelFrame(f, text=" 1. Select your .docx file ",
                                  bg=BG, padx=PAD, pady=8)
        file_box.pack(fill="x", padx=PAD, pady=(PAD, 6))

        self.file_label_var = tk.StringVar(value="No file selected")
        tk.Label(file_box, textvariable=self.file_label_var,
                 bg=BG, fg="gray", anchor="w", wraplength=580).pack(fill="x")

        tk.Button(
            file_box, text="  Browse…  ", command=self._browse_file,
            bg=ACCENT, fg=BTN_FG, relief="flat", cursor="hand2"
        ).pack(anchor="w", pady=(6, 0))

        # Preset info
        info_box = tk.LabelFrame(f, text=" 2. Formatting preset that will be applied ",
                                  bg=BG, padx=PAD, pady=8)
        info_box.pack(fill="x", padx=PAD, pady=6)

        presets = [
            ("Font",              "Times New Roman, 12 pt"),
            ("Line spacing",      "1.15 (multiple)"),
            ("Para spacing",      "0 pt before  /  6 pt after"),
            ("Page margins",      "2.54 cm all sides"),
            ("Text alignment",    "Justified"),
            ("Text colour",       "Black (all coloured text overridden)"),
            ("Text cleanup",      "Double spaces, trailing spaces, excess blank lines removed"),
        ]
        for label, value in presets:
            row = tk.Frame(info_box, bg=BG)
            row.pack(fill="x", pady=1)
            tk.Label(row, text=f"{label}:", width=18, anchor="w",
                     bg=BG, font=("Helvetica", 9, "bold")).pack(side="left")
            tk.Label(row, text=value, anchor="w", bg=BG,
                     wraplength=440, justify="left").pack(side="left")

        # Output option
        out_box = tk.LabelFrame(f, text=" 3. Output ",
                                 bg=BG, padx=PAD, pady=8)
        out_box.pack(fill="x", padx=PAD, pady=6)

        self.overwrite_var = tk.BooleanVar(value=False)
        tk.Checkbutton(
            out_box,
            text="Overwrite the original file  (leave unchecked to save as a new file)",
            variable=self.overwrite_var,
            bg=BG, anchor="w"
        ).pack(fill="x")

        tk.Button(
            f, text="  Reformat Document  →  ", command=self._reformat,
            bg=ACCENT, fg=BTN_FG, relief="flat", cursor="hand2",
            font=("Helvetica", 11, "bold"), pady=6
        ).pack(pady=(4, PAD))

    # ── Status bar ────────────────────────────────────────────────────────────
    def _build_status_bar(self):
        self.status_var = tk.StringVar(value="Ready")
        bar = tk.Label(
            self.root, textvariable=self.status_var,
            bd=1, relief="sunken", anchor="w",
            bg="#e8e8e8", fg="#555", font=("Helvetica", 9)
        )
        bar.pack(fill="x", side="bottom")

    # ── Actions ───────────────────────────────────────────────────────────────
    def _clear_text(self):
        self.text_area.delete("1.0", tk.END)
        self.status_var.set("Text cleared.")

    def _export_text(self):
        text = self.text_area.get("1.0", tk.END).strip()
        if not text:
            messagebox.showwarning("Empty", "Please type some text before exporting.")
            return

        path = filedialog.asksaveasfilename(
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx")],
            title="Save formatted document as"
        )
        if not path:
            return

        try:
            self.status_var.set("Working…")
            self.root.update_idletasks()
            create_from_text(text, path)
            self.status_var.set(f"Saved → {os.path.basename(path)}")
            messagebox.showinfo("Done", f"Document saved successfully:\n{path}")
        except Exception as e:
            self.status_var.set("Error.")
            messagebox.showerror("Error", f"Could not save document:\n{e}")

    def _browse_file(self):
        path = filedialog.askopenfilename(
            filetypes=[("Word Documents", "*.docx"), ("All Files", "*.*")],
            title="Select a .docx file to reformat"
        )
        if path:
            self.selected_file = path
            self.file_label_var.set(path)
            self.status_var.set(f"Loaded: {os.path.basename(path)}")

    def _reformat(self):
        if not self.selected_file:
            messagebox.showwarning("No file", "Please select a .docx file first.")
            return

        if self.overwrite_var.get():
            output_path = self.selected_file
        else:
            base, ext = os.path.splitext(self.selected_file)
            output_path = filedialog.asksaveasfilename(
                defaultextension=".docx",
                filetypes=[("Word Document", "*.docx")],
                initialfile=os.path.basename(base) + "_formatted" + ext,
                title="Save reformatted document as"
            )
            if not output_path:
                return

        try:
            self.status_var.set("Reformatting…")
            self.root.update_idletasks()
            reformat_existing(self.selected_file, output_path)
            self.status_var.set(f"Done → {os.path.basename(output_path)}")
            messagebox.showinfo("Done", f"Document reformatted and saved:\n{output_path}")
        except Exception as e:
            self.status_var.set("Error.")
            messagebox.showerror("Error", f"Could not reformat document:\n{e}")


# ─────────────────────────────────────────────────────────────────────────────
# Entry Point
# ─────────────────────────────────────────────────────────────────────────────
if __name__ == "__main__":
    root = tk.Tk()
    app = FormatterApp(root)
    root.mainloop()
