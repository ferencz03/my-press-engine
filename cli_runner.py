# -*- coding: utf-8 -*-
"""
My Press Engine - Command-Line Interface (CLI) Runner
Author: Ferencz Lazar-Mand
Year: 2026

Allows rapid compilation of Obsidian Master files or standalone .md files
from the terminal, supporting standard publishing presets, custom millimeter
dimensions, selectable typefaces/sizes, and multilingual LanguageTool audits.
"""

import os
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


def select_md_file(directory="."):
    """Lists .md files across the directory and its subfolders for selection."""
    md_files = []
    for root, _, files in os.walk(directory):
        for f in files:
            if f.lower().endswith(".md"):
                rel_path = os.path.relpath(os.path.join(root, f), directory)
                md_files.append(rel_path)

    if not md_files:
        print("[ERROR] No .md files found in the directory or subfolders.")
        return None

    print("\n--- SELECT MASTER OR STANDALONE MARKDOWN FILE ---")
    for idx, fname in enumerate(md_files, 1):
        print(f"{idx} -> {fname}")

    while True:
        choice = input("Enter file number: ").strip()
        if choice.isdigit() and 1 <= int(choice) <= len(md_files):
            return os.path.join(directory, md_files[int(choice) - 1])
        print("[SYSTEM] Invalid choice. Try again.")


def main():
    print("=" * 64)
    print("   MY PRESS ENGINE v2.1 - MARKDOWN & OBSIDIAN CLI COMPILER")
    print("=" * 64)

    # 1. Target Format Selection
    print("\nSelect target publishing format:")
    print("1 -> Kindle (Fluid eBook + Hyperlinked Endnotes)")
    print("2 -> Paperback 5x8 (Mirrored Margins + Odd Pages + Native Footnotes)")
    print("3 -> Paperback 6x9 (Mirrored Margins + Odd Pages + Native Footnotes)")
    print("4 -> A4 Print")
    print("5 -> A5 Print")
    print("6 -> Custom Dimensions (mm) — Newspapers, Magazines & Custom Layouts")

    format_map = {
        "1": "kindle",
        "2": "paperback_5x8",
        "3": "paperback_6x9",
        "4": "A4",
        "5": "A5",
        "6": "custom"
    }
    opt = input("Enter choice (1-6) [Default: 2]: ").strip()
    target_format = format_map.get(opt, "paperback_5x8")

    custom_w, custom_h, custom_mirror = 210.0, 297.0, True
    if target_format == "custom":
        w_in = input("  Custom Width in mm [Default: 210]: ").strip()
        h_in = input("  Custom Height in mm [Default: 297]: ").strip()
        m_in = input("  Use Mirrored Margins for Print? (Y/N) [Default: Y]: ").strip().lower()
        custom_w = float(w_in) if w_in else 210.0
        custom_h = float(h_in) if h_in else 297.0
        custom_mirror = m_in not in ["n", "no", "nu"]

    # 2. Typography Selection
    print("\nAvailable Typefaces:")
    for idx, fname in enumerate(AVAILABLE_FONTS, 1):
        print(f"  {idx} -> {fname}")
    f_choice = input("Select font number [Default: 1 (Georgia)]: ").strip()
    font_name = (
        AVAILABLE_FONTS[int(f_choice) - 1]
        if f_choice.isdigit() and 1 <= int(f_choice) <= len(AVAILABLE_FONTS)
        else "Georgia"
    )

    default_sz = "12" if target_format == "kindle" else "11"
    sz_in = input(f"Base body font size in pt [Default: {default_sz}]: ").strip()
    base_font_size = float(sz_in) if sz_in else float(default_sz)

    # 3. Annotations & Hyphenation
    notes_opt = input("\nEnable annotations/footnotes? (Y/N) [Default: Y]: ").strip().lower()
    enable_notes = notes_opt not in ["n", "no", "nu"]

    use_hyphenation = False
    if target_format != "kindle":
        hyph_opt = input("Enable automatic hyphenation for print? (Y/N) [Default: Y]: ").strip().lower()
        use_hyphenation = hyph_opt not in ["n", "no", "nu"]

    # 4. Multilingual Proofreading Option
    print("\nEditorial Proofreading (LanguageTool):")
    lang_keys = list(SUPPORTED_LANGUAGES.keys())
    for idx, label in enumerate(lang_keys, 1):
        print(f"  {idx} -> {label}")
    l_choice = input("Select proofreading language [Default: 1 (Skip)]: ").strip()
    lang_code = None
    if l_choice.isdigit() and 1 <= int(l_choice) <= len(lang_keys):
        lang_code = SUPPORTED_LANGUAGES[lang_keys[int(l_choice) - 1]]

    ignore_words = []
    if lang_code:
        raw_ignore = input("Comma-separated words to ignore (optional): ").strip()
        if raw_ignore:
            ignore_words = [w.strip() for w in raw_ignore.split(",") if w.strip()]

    # 5. Source File & Output Path
    selected_file = select_md_file(".")
    if not selected_file:
        return

    base_name = os.path.splitext(os.path.basename(selected_file))[0]
    default_out = f"{base_name}_{target_format}.docx"
    custom_out = input(f"\nOutput filename [Press ENTER for '{default_out}']: ").strip()
    output_file = custom_out if custom_out else default_out
    if not output_file.lower().endswith(".docx"):
        output_file += ".docx"

    # 6. Execute Pipeline
    print(f"\n[1/4] Assembling Markdown & resolving Obsidian links from '{os.path.basename(selected_file)}'...")
    unified_lines = assemble_markdown_stream(
        [selected_file],
        target_format=target_format,
        skip_front_matter_on_kindle=False
    )

    print(f"[2/4] Initializing '{target_format}' geometry ({font_name}, {base_font_size}pt)...")
    doc = initialize_document(
        target_format=target_format,
        custom_width_mm=custom_w,
        custom_height_mm=custom_h,
        custom_mirror=custom_mirror
    )
    if target_format != "kindle":
        doc.sections[0].start_type = WD_SECTION_START.ODD_PAGE
        enable_auto_hyphenation(doc, enable=use_hyphenation)

    configure_all_styles(
        doc,
        target_format=target_format,
        font_name=font_name,
        base_font_size=base_font_size
    )

    print("[3/4] Parsing Markdown & compiling polymorphic annotations...")
    parse_markdown_to_docx(
        doc,
        unified_lines,
        target_format=target_format,
        enable_notes=enable_notes
    )

    force_word_field_updates(doc)
    doc.save(output_file)

    if lang_code:
        report_path = os.path.splitext(output_file)[0] + f"_proofread_{lang_code}.md"
        print(f"[4/4] Running LanguageTool audit ({lang_code})...")
        issues_count = run_editorial_proofread(
            unified_lines,
            language_code=lang_code,
            output_report_path=report_path,
            ignore_words=ignore_words
        )
        print(f"      Editorial report saved: {report_path} ({issues_count} issues flagged)")
    else:
        print("[4/4] Proofreading skipped.")

    print("\n" + "=" * 64)
    print(f"[SUCCESS] Compiled book saved as: {output_file}")
    print("=" * 64)


if __name__ == "__main__":
    main()
