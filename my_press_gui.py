# -*- coding: utf-8 -*-
"""
My Press Engine - Graphical User Interface (GUI)
Author: Ferencz Lazar-Mand
Year: 2026

Desktop publishing suite for writers, editors, and journalists. Supports
single Obsidian Master files or multi-file chapter/notes assembly with custom
ordering, standard and custom millimeter page layouts, selectable typefaces,
polymorphic annotations, and multilingual LanguageTool proofreading reports.
"""

import os
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement, ns

from styles_config import (
    initialize_document,
    configure_all_styles,
    enable_auto_hyphenation,
    AVAILABLE_FONTS
)
from md_assembler import assemble_markdown_stream
from md_parser import parse_markdown_to_docx
from proofreader import run_editorial_proofread, SUPPORTED_LANGUAGES


def force_word_field_updates(doc):
    """Forces Microsoft Word to auto-update TOC and PAGE fields upon opening."""
    try:
        settings = doc.settings._element
        update_fields = OxmlElement('w:updateFields')
        update_fields.set(ns.qn('w:val'), 'true')
        settings.append(update_fields)
    except Exception:
        pass


class MyPressEngineGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("My Press Engine v2.1 — Editorial Publishing & Proofreading Suite")
        self.root.geometry("680x690")
        self.root.resizable(False, False)

        self.selected_files = []

        # --- Header ---
        header_frame = ttk.Frame(root, padding="15 12 15 5")
        header_frame.pack(fill="x")
        ttk.Label(
            header_frame,
            text="My Press Engine (Markdown & Obsidian Publishing Suite)",
            font=("Segoe UI", 13, "bold")
        ).pack(anchor="w")
        ttk.Label(
            header_frame,
            text="Assemble Obsidian vaults or separate .md files into print-ready, Kindle, or custom layouts.",
            foreground="#555555"
        ).pack(anchor="w")

        # --- Step 1: Multi-File Source Selection & Ordering ---
        file_frame = ttk.LabelFrame(
            root,
            text=" 1. Source Markdown Files (Master File or Ordered Chapters/Notes) ",
            padding="10"
        )
        file_frame.pack(fill="x", padx=15, pady=8)

        list_container = ttk.Frame(file_frame)
        list_container.pack(fill="x")

        self.file_listbox = tk.Listbox(list_container, height=5, selectmode=tk.SINGLE)
        self.file_listbox.pack(side="left", fill="x", expand=True)

        scrollbar = ttk.Scrollbar(list_container, orient="vertical", command=self.file_listbox.yview)
        scrollbar.pack(side="left", fill="y")
        self.file_listbox.config(yscrollcommand=scrollbar.set)

        btn_col = ttk.Frame(list_container, padding="8 0 0 0")
        btn_col.pack(side="left", fill="y")
        ttk.Button(btn_col, text="Add .md File(s)", width=15, command=self.browse_files).pack(pady=2)
        ttk.Button(btn_col, text="Move Up ↑", width=15, command=self.move_up).pack(pady=2)
        ttk.Button(btn_col, text="Move Down ↓", width=15, command=self.move_down).pack(pady=2)
        ttk.Button(btn_col, text="Clear List", width=15, command=self.clear_files).pack(pady=2)

        # --- Step 2: Layout Geometry & Typography ---
        layout_frame = ttk.LabelFrame(
            root,
            text=" 2. Page Geometry, Custom Dimensions & Typography ",
            padding="10"
        )
        layout_frame.pack(fill="x", padx=15, pady=6)

        row1 = ttk.Frame(layout_frame)
        row1.pack(fill="x", pady=4)

        ttk.Label(row1, text="Target Format:").pack(side="left")
        self.format_var = tk.StringVar(value="paperback_5x8")
        formats = ["paperback_5x8", "paperback_6x9", "A5", "A4", "kindle", "custom"]
        self.format_combo = ttk.Combobox(
            row1, textvariable=self.format_var, values=formats, state="readonly", width=16
        )
        self.format_combo.pack(side="left", padx=(6, 18))
        self.format_combo.bind("<<ComboboxSelected>>", self.on_format_change)

        ttk.Label(row1, text="Typeface:").pack(side="left")
        self.font_var = tk.StringVar(value="Georgia")
        self.font_combo = ttk.Combobox(
            row1, textvariable=self.font_var, values=AVAILABLE_FONTS, state="readonly", width=18
        )
        self.font_combo.pack(side="left", padx=(6, 18))

        ttk.Label(row1, text="Size (pt):").pack(side="left")
        self.size_var = tk.StringVar(value="11")
        sizes = ["9", "9.5", "10", "10.5", "11", "11.5", "12", "13", "14"]
        self.size_combo = ttk.Combobox(
            row1, textvariable=self.size_var, values=sizes, width=5
        )
        self.size_combo.pack(side="left", padx=6)

        # Custom Dimensions Row (Enabled when 'custom' is selected)
        row2 = ttk.Frame(layout_frame)
        row2.pack(fill="x", pady=6)

        ttk.Label(row2, text="Custom Width (mm):").pack(side="left")
        self.width_var = tk.StringVar(value="210")
        self.width_entry = ttk.Entry(row2, textvariable=self.width_var, width=8, state="disabled")
        self.width_entry.pack(side="left", padx=(6, 15))

        ttk.Label(row2, text="Custom Height (mm):").pack(side="left")
        self.height_var = tk.StringVar(value="297")
        self.height_entry = ttk.Entry(row2, textvariable=self.height_var, width=8, state="disabled")
        self.height_entry.pack(side="left", padx=(6, 15))

        self.mirror_var = tk.BooleanVar(value=True)
        self.mirror_check = ttk.Checkbutton(
            row2, text="Mirrored Margins (Print)", variable=self.mirror_var, state="disabled"
        )
        self.mirror_check.pack(side="left")

        # Typographic Checkboxes
        self.notes_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            layout_frame,
            text="Enable Annotations (Print Footnotes / Kindle Hyperlinked Endnotes)",
            variable=self.notes_var
        ).pack(anchor="w", pady=2)

        self.hyph_var = tk.BooleanVar(value=True)
        ttk.Checkbutton(
            layout_frame,
            text="Enable Automatic Hyphenation (Recommended for Justified Print)",
            variable=self.hyph_var
        ).pack(anchor="w", pady=2)

        self.skip_fm_var = tk.BooleanVar(value=False)
        ttk.Checkbutton(
            layout_frame,
            text="Skip dedicated Print Front Matter files when compiling for Kindle",
            variable=self.skip_fm_var
        ).pack(anchor="w", pady=2)

        # --- Step 3: Multilingual Editorial Proofreader (LanguageTool) ---
        lt_frame = ttk.LabelFrame(
            root,
            text=" 3. Editorial Proofreading & Correction Report (LanguageTool) ",
            padding="10"
        )
        lt_frame.pack(fill="x", padx=15, pady=6)

        lt_row1 = ttk.Frame(lt_frame)
        lt_row1.pack(fill="x", pady=3)
        ttk.Label(lt_row1, text="Proofreading Language:").pack(side="left")
        self.lang_var = tk.StringVar(value="None (Skip Proofreading)")
        self.lang_combo = ttk.Combobox(
            lt_row1,
            textvariable=self.lang_var,
            values=list(SUPPORTED_LANGUAGES.keys()),
            state="readonly",
            width=30
        )
        self.lang_combo.pack(side="left", padx=8)

        lt_row2 = ttk.Frame(lt_frame)
        lt_row2.pack(fill="x", pady=4)
        ttk.Label(lt_row2, text="Ignore Words (comma-separated):").pack(side="left")
        self.ignore_var = tk.StringVar(value="Gatsby, Buchanan, Apuseni, Nara")
        ttk.Entry(lt_row2, textvariable=self.ignore_var, width=48).pack(side="left", padx=8, fill="x", expand=True)

        # --- Step 4: Compile Action ---
        action_frame = ttk.Frame(root, padding="15 10 15 15")
        action_frame.pack(fill="both", expand=True)

        self.compile_btn = ttk.Button(
            action_frame,
            text="Compile Manuscript (.docx) & Run Selected Audits",
            command=self.compile_book
        )
        self.compile_btn.pack(fill="x", ipady=8)

        self.status_label = ttk.Label(action_frame, text="Ready.", font=("Segoe UI", 9, "italic"))
        self.status_label.pack(anchor="w", pady=(8, 0))

    def on_format_change(self, event=None):
        fmt = self.format_var.get()
        if fmt == "kindle":
            self.hyph_var.set(False)
            self.size_var.set("12")
        else:
            self.hyph_var.set(True)
            if self.size_var.get() == "12":
                self.size_var.set("11")

        if fmt == "custom":
            self.width_entry.config(state="normal")
            self.height_entry.config(state="normal")
            self.mirror_check.config(state="normal")
        else:
            self.width_entry.config(state="disabled")
            self.height_entry.config(state="disabled")
            self.mirror_check.config(state="disabled")

    def _refresh_listbox(self):
        self.file_listbox.delete(0, tk.END)
        for idx, path in enumerate(self.selected_files, 1):
            self.file_listbox.insert(tk.END, f"{idx}. {os.path.basename(path)}")

    def browse_files(self):
        files = filedialog.askopenfilenames(
            title="Select Obsidian Master File or Separate Markdown Files",
            filetypes=[("Markdown Files", "*.md"), ("All Files", "*.*")]
        )
        if files:
            sorted_new = sorted(list(files), key=lambda p: os.path.basename(p).lower())
            for f in sorted_new:
                if f not in self.selected_files:
                    self.selected_files.append(f)
            self._refresh_listbox()

    def move_up(self):
        sel = self.file_listbox.curselection()
        if not sel or sel[0] == 0:
            return
        idx = sel[0]
        self.selected_files[idx - 1], self.selected_files[idx] = (
            self.selected_files[idx],
            self.selected_files[idx - 1]
        )
        self._refresh_listbox()
        self.file_listbox.selection_set(idx - 1)

    def move_down(self):
        sel = self.file_listbox.curselection()
        if not sel or sel[0] >= len(self.selected_files) - 1:
            return
        idx = sel[0]
        self.selected_files[idx + 1], self.selected_files[idx] = (
            self.selected_files[idx],
            self.selected_files[idx + 1]
        )
        self._refresh_listbox()
        self.file_listbox.selection_set(idx + 1)

    def clear_files(self):
        self.selected_files = []
        self._refresh_listbox()

    def compile_book(self):
        if not self.selected_files:
            messagebox.showwarning("Missing Input", "Please add at least one .md file first.")
            return

        target_format = self.format_var.get()
        font_name = self.font_var.get()

        try:
            base_font_size = float(self.size_var.get())
            custom_w = float(self.width_var.get())
            custom_h = float(self.height_var.get())
        except ValueError:
            messagebox.showerror("Invalid Number", "Font size and custom dimensions must be valid numbers.")
            return

        first_file = self.selected_files[0]
        base_name = os.path.splitext(os.path.basename(first_file))[0]
        default_out = f"{base_name}_{target_format}.docx"

        output_path = filedialog.asksaveasfilename(
            title="Save Compiled Document As",
            initialdir=os.path.dirname(first_file),
            initialfile=default_out,
            defaultextension=".docx",
            filetypes=[("Word Document", "*.docx")]
        )
        if not output_path:
            return

        try:
            self.status_label.config(text="Step 1/4: Assembling Markdown files & resolving Obsidian links...")
            self.root.update()
            unified_lines = assemble_markdown_stream(
                self.selected_files,
                target_format=target_format,
                skip_front_matter_on_kindle=self.skip_fm_var.get()
            )

            self.status_label.config(text="Step 2/4: Applying page geometry & typography...")
            self.root.update()
            doc = initialize_document(
                target_format=target_format,
                custom_width_mm=custom_w,
                custom_height_mm=custom_h,
                custom_mirror=self.mirror_var.get()
            )
            if target_format != "kindle":
                doc.sections[0].start_type = WD_SECTION_START.ODD_PAGE
                enable_auto_hyphenation(doc, enable=self.hyph_var.get())

            configure_all_styles(
                doc,
                target_format=target_format,
                font_name=font_name,
                base_font_size=base_font_size
            )

            self.status_label.config(text="Step 3/4: Parsing Markdown & compiling annotations...")
            self.root.update()
            parse_markdown_to_docx(
                doc,
                unified_lines,
                target_format=target_format,
                enable_notes=self.notes_var.get()
            )

            force_word_field_updates(doc)
            doc.save(output_path)

            lang_label = self.lang_var.get()
            lang_code = SUPPORTED_LANGUAGES.get(lang_label)
            report_msg = ""

            if lang_code:
                self.status_label.config(text=f"Step 4/4: Running LanguageTool editorial audit ({lang_code})...")
                self.root.update()
                report_path = os.path.splitext(output_path)[0] + f"_proofread_{lang_code}.md"
                ignore_list = [w.strip() for w in self.ignore_var.get().split(",") if w.strip()]
                issues = run_editorial_proofread(
                    unified_lines,
                    language_code=lang_code,
                    output_report_path=report_path,
                    ignore_words=ignore_list
                )
                report_msg = f"\n\nEditorial Proofread Report ({issues} issues):\n{os.path.basename(report_path)}"

            self.status_label.config(text=f"Done! Saved {os.path.basename(output_path)}")
            messagebox.showinfo(
                "Compilation Complete",
                f"Document successfully generated:\n{output_path}{report_msg}"
            )

        except Exception as e:
            self.status_label.config(text="Error during compilation.")
            messagebox.showerror("Compilation Error", f"An error occurred:\n{str(e)}")


if __name__ == "__main__":
    root = tk.Tk()
    app = MyPressEngineGUI(root)
    root.mainloop()
