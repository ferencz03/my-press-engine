# -*- coding: utf-8 -*-
"""
My Press Engine - Semantic Markdown & Obsidian Parser (Part 1: OpenXML Engine)
Author: Ferencz Lazar-Mand
Year: 2026
"""

import re
from xml.sax.saxutils import escape
import docx
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION_START
from docx.oxml import OxmlElement, ns, parse_xml
from docx.opc.part import XmlPart
from docx.opc.packuri import PackURI

_BASE_SCHEMA = "http://" + "schemas.openxmlformats.org"
W_NS = f"{_BASE_SCHEMA}/wordprocessingml/2006/main"
FN_REL = f"{_BASE_SCHEMA}/officeDocument/2006/relationships/footnotes"


class NativeFootnoteManager:
    """
    Injects true Word Footnotes (word/footnotes.xml) via pure OpenXML 
    manipulation using parse_xml so Word renders footnote text reliably.
    """
    def __init__(self, doc):
        self.doc = doc
        self.footnotes_xml = None
        self.next_id = 1
        self._init_footnotes_part()

    def _init_footnotes_part(self):
        main_part = self.doc.part
        for rel in main_part.rels.values():
            if rel.reltype == FN_REL:
                self.footnotes_xml = rel.target_part._element
                return

        xml_str = (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<w:footnotes xmlns:w="{W_NS}">'
            f'<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>'
            f'<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
            f'</w:footnotes>'
        )
        footnotes_el = parse_xml(xml_str.encode('utf-8'))
        content_type = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"
        partname = PackURI("/word/footnotes.xml")
        fn_part = XmlPart(partname, content_type, footnotes_el, main_part.package)
        main_part.relate_to(fn_part, FN_REL)
        self.footnotes_xml = fn_part._element
    
    # Restart footnote numbering at each new section (e.g., Romanian edition)
        settings = self.doc.settings._element
        fn_pr = parse_xml(f'<w:footnotePr xmlns:w="{W_NS}"><w:numRestart w:val="eachSect"/></w:footnotePr>')
        settings.append(fn_pr)

    def add_footnote(self, paragraph, note_text):
        fn_id = self.next_id
        self.next_id += 1
        
    # 1. Insert pronounced superscript reference marker inside the body paragraph
        ref_xml = (
            f'<w:r xmlns:w="{W_NS}">'
            f'  <w:rPr>'
            f'    <w:rStyle w:val="FootnoteReference"/>'
            f'    <w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>'
            f'    <w:sz w:val="20"/>'
            f'    <w:szCs w:val="20"/>'
            f'    <w:position w:val="6"/>'
            f'    <w:vertAlign w:val="superscript"/>'
            f'  </w:rPr>'
            f'  <w:footnoteReference w:id="{fn_id}"/>'
            f'</w:r>'
        )
        paragraph._p.append(parse_xml(ref_xml))





        # 2. Build footnote body inside word/footnotes.xml
        safe_text = escape(note_text)
        fn_xml = (
            f'<w:footnote xmlns:w="{W_NS}" w:id="{fn_id}">'
            f'  <w:p>'
            f'    <w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>'
            f'    <w:r>'
            f'      <w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
            f'      <w:footnoteRef/>'
            f'    </w:r>'
            f'    <w:r>'
            f'      <w:rPr>'
            f'        <w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/>'
            f'        <w:sz w:val="18"/>'
            f'      </w:rPr>'
            f'      <w:t xml:space="preserve"> {safe_text}</w:t>'
            f'    </w:r>'
            f'  </w:p>'
            f'</w:footnote>'
        )
        self.footnotes_xml.append(parse_xml(fn_xml))



def add_global_toc(doc, target_format, toc_title="Table of Contents"):
    """Injects a native Word TOC field via OpenXML."""
    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = Pt(24)
    p_title.paragraph_format.space_after = Pt(12)
    run_t = p_title.add_run(toc_title)
    run_t.font.name = 'Georgia'
    run_t.font.size = Pt(14)
    run_t.font.bold = True

    p = doc.add_paragraph()
    run = p.add_run()
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(ns.qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.set(ns.qn('xml:space'), 'preserve')
    instrText.text = 'TOC \\o "1-2" \\h \\n' if target_format == "kindle" else 'TOC \\o "1-2" \\h \\z \\u'
    fldChar3 = OxmlElement('w:fldChar')
    fldChar3.set(ns.qn('w:fldCharType'), 'end')
    run._r.extend([fldChar1, instrText, fldChar3])

def _add_page_number_field(run):
    """Injects dynamic PAGE field into footer."""
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(ns.qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.set(ns.qn('xml:space'), 'preserve')
    instrText.text = "PAGE"
    fldChar3 = OxmlElement('w:fldChar')
    fldChar3.set(ns.qn('w:fldCharType'), 'end')
    run._r.extend([fldChar1, instrText, fldChar3])



def add_odd_page_section(doc, target_format, reset_to_one=False, show_page_numbers=True):
    """
    Forces a new section starting on an ODD (right-hand) page for Print.
    On Kindle, behaves as a standard fluid page break.
    """
    if target_format == "kindle":
        doc.add_page_break()
        return None

    sec = doc.add_section(WD_SECTION_START.ODD_PAGE)
    sec.footer.is_linked_to_previous = False
    sec.even_page_footer.is_linked_to_previous = False

    if reset_to_one:
        pgNumType = OxmlElement('w:pgNumType')
        pgNumType.set(ns.qn('w:start'), '1')
        sec._sectPr.append(pgNumType)

    # Restart footnotes from 1 at the start of each language edition (Prologue / Prolog)
        fnPr = OxmlElement('w:footnotePr')
        numRestart = OxmlElement('w:numRestart')
        numRestart.set(ns.qn('w:val'), 'eachSect')
        fnPr.append(numRestart)
        sec._sectPr.append(fnPr)



    if show_page_numbers:
        sec.different_first_page_header_footer = False
        for f in [sec.footer, sec.even_page_footer]:
            p_f = f.paragraphs[0] if f.paragraphs else f.add_paragraph()
            p_f.text = ""
            p_f.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run_f = p_f.add_run()
            run_f.font.name = 'Georgia'
            run_f.font.size = Pt(10)
            _add_page_number_field(run_f)
    else:
        sec.different_first_page_header_footer = True
        for f in [sec.footer, sec.even_page_footer]:
            if f.paragraphs:
                f.paragraphs[0].text = ""
            else:
                f.add_paragraph().text = ""

    return sec


def add_hyperlink(paragraph, text_link, anchor_name, is_bold=False):
    """Creates an internal clickable XML hyperlink for Kindle Endnotes."""
    hyperlink = OxmlElement('w:hyperlink')
    hyperlink.set(ns.qn('w:anchor'), anchor_name)
    hyperlink.set(ns.qn('w:history'), '1')
    run = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    rFonts = OxmlElement('w:rFonts')
    rFonts.set(ns.qn('w:ascii'), 'Georgia')
    rFonts.set(ns.qn('w:hAnsi'), 'Georgia')
    color = OxmlElement('w:color')
    color.set(ns.qn('w:val'), '0056B3')
    rPr.extend([rFonts, color])
    if is_bold:
        rPr.append(OxmlElement('w:b'))
    run.append(rPr)
    t = OxmlElement('w:t')
    t.text = text_link
    run.append(t)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def add_bookmark(paragraph, bookmark_name, bm_id):
    """Inserts a hidden XML bookmark target for bidirectional navigation."""
    b_start = OxmlElement('w:bookmarkStart')
    b_start.set(ns.qn('w:id'), str(bm_id))
    b_start.set(ns.qn('w:name'), bookmark_name)
    b_end = OxmlElement('w:bookmarkEnd')
    b_end.set(ns.qn('w:id'), str(bm_id))
    paragraph._p.extend([b_start, b_end])


#Part 2a

def _append_formatted_runs(paragraph, text_segment):
    """Parses inline Markdown (**bold** and *italic*) into native Word runs."""
    tokens = re.split(r'(\*\*.*?\*\*|\*[^\*]+?\*)', text_segment)
    for tok in tokens:
        if not tok:
            continue
        if tok.startswith('**') and tok.endswith('**') and len(tok) > 4:
            r = paragraph.add_run(tok[2:-2])
            r.font.bold = True
        elif tok.startswith('*') and tok.endswith('*') and len(tok) > 2:
            r = paragraph.add_run(tok[1:-1])
            r.font.italic = True
        else:
            paragraph.add_run(tok)


def _extract_notes_and_clean_lines(lines):
    """
    Pre-scans the unified Markdown stream to extract Obsidian block notes (^nota1en)
    and standard Markdown footnotes ([^1]: ...), removing raw note definitions 
    from the narrative flow.
    """
    notes_dict = {}
    cleaned_lines = []
    i = 0
    while i < len(lines):
        line = lines[i].strip()

        # Case 1: Obsidian note heading like '###' followed by text ending with '^nota1en'
        if re.match(r'^###\s*\[\d+\]\s*$', line):
            if i + 1 < len(lines):
                next_line = lines[i + 1].strip()
                m_block = re.search(r'\^([a-zA-Z0-9_-]+)\s*$', next_line)
                if m_block:
                    note_id = m_block.group(1)
                    explanation = next_line[:m_block.start()].strip()
                    notes_dict[note_id] = explanation
                    i += 2
                    continue

        # Case 2: Standalone Obsidian block note line ending with '^nota1en'
        m_block_single = re.search(r'\^(nota\d+[a-zA-Z]*)\s*$', line)
        if m_block_single:
            note_id = m_block_single.group(1)
            explanation = line[:m_block_single.start()].strip()
            notes_dict[note_id] = explanation
            i += 1
            continue

        # Case 3: Standard Markdown footnote '[^1]: Explanation...'
        m_std = re.match(r'^\[\^([a-zA-Z0-9_-]+)\]:\s*(.*)', line)
        if m_std:
            notes_dict[m_std.group(1)] = m_std.group(2).strip()
            i += 1
            continue

        cleaned_lines.append(lines[i])
        i += 1

    return cleaned_lines, notes_dict


def _flush_kindle_endnotes(doc, used_notes_order, notes_dict, bm_counter, section_label="Notes"):
    """Appends hyperlinked Endnotes at the end of a language edition for Kindle."""
    if not used_notes_order:
        return bm_counter

    doc.add_page_break()
    p_head = doc.add_paragraph(style='Heading 2')
    p_head.add_run(section_label)

    for idx, note_id in enumerate(used_notes_order, 1):
        explanation = notes_dict.get(note_id, "")
        p_n = doc.add_paragraph(style='small_print')
        p_n.paragraph_format.left_indent = Cm(0.5)
        add_bookmark(p_n, f"target_{note_id}", bm_counter)
        bm_counter += 1
        add_hyperlink(p_n, f"[{idx}]", f"source_{note_id}", is_bold=True)
        p_n.add_run(" ")
        _append_formatted_runs(p_n, explanation)

    return bm_counter

#part 2b

def parse_markdown_to_docx(doc, unified_lines, target_format="paperback_5x8", enable_notes=True):
    """
    Core semantic parser. Converts Markdown + custom editorial tags into 
    print-ready or Kindle-ready Word structures with polymorphic annotations.
    """
    clean_lines, notes_dict = _extract_notes_and_clean_lines(unified_lines)
    fn_manager = NativeFootnoteManager(doc) if (target_format != "kindle" and enable_notes) else None

    state = {
        "is_first_paragraph": True,
        "used_notes": [],
        "bm_counter": 10
    }

    note_ref_pattern = re.compile(r'(\[\[.*?#\^([a-zA-Z0-9_-]+)(?:\|.*?)?\]+\s*|\[\^([a-zA-Z0-9_-]+)\])')

    for raw_line in clean_lines:
        line = raw_line.strip()
        if not line or line == "---":
            continue

        # 1. Explicit Page Breaks
        if line == "[PAGE_BREAK]":
            doc.add_page_break()
            continue

        if line == "[ODD_PAGE_BREAK]":
            if target_format != "kindle":
                add_odd_page_section(doc, target_format, reset_to_one=False, show_page_numbers=False)
            else:
                doc.add_page_break()
            continue


        if line == "[TOC_GENERAL]":
            if target_format != "kindle":
                add_odd_page_section(doc, target_format, reset_to_one=False, show_page_numbers=False)
            else:
                doc.add_page_break()
            add_global_toc(doc, target_format, "Table of Contents")
            continue


        # 2. Front Matter Editorial Tags
        if line.startswith("[TITLE]"):
            text_val = line.replace("[TITLE]", "").strip()
            if target_format == "kindle" and state["used_notes"]:
                state["bm_counter"] = _flush_kindle_endnotes(doc, state["used_notes"], notes_dict, state["bm_counter"], "Notes")
                state["used_notes"] = []
                doc.add_page_break()
            doc.add_paragraph(text_val, style='title_center')
            continue

        if line.startswith("[SUBTITLE]"):
            doc.add_paragraph(line.replace("[SUBTITLE]", "").strip(), style='subtitle')
            continue

        if line.startswith("[AUTHOR]"):
            doc.add_paragraph(line.replace("[AUTHOR]", "").strip(), style='author')
            continue

        if line.startswith("[TAGLINE]"):
            doc.add_paragraph(line.replace("[TAGLINE]", "").strip(), style='tagline')
            continue

        if line.startswith("[SMALL]"):
            doc.add_paragraph(line.replace("[SMALL]", "").strip(), style='small_print')
            continue

        if line.startswith("[DEDICATION]"):
            p = doc.add_paragraph(style='dedication')
            for idx, part in enumerate(line.replace("[DEDICATION]", "").strip().split(r"\n")):
                if idx > 0:
                    p.add_run().add_break(docx.text.run.WD_BREAK.LINE)
                p.add_run(part.strip())
            continue

        if line.startswith("[MOTTO]"):
            p = doc.add_paragraph(style='motto')
            for idx, part in enumerate(line.replace("[MOTTO]", "").strip().split(r"\n")):
                if idx > 0:
                    p.add_run().add_break(docx.text.run.WD_BREAK.LINE)
                p.add_run(part.strip())
            continue

                # 3. Markdown Headings (# H1, ## H2) and Legacy [H2]
        if line.startswith("# ") and not line.startswith("## "):
            h1_text = line[2:].strip()
            doc.add_page_break()
            doc.add_paragraph(h1_text, style='Heading 1')
            state["is_first_paragraph"] = True
            continue

        if line.startswith("## ") or line.startswith("[H2]"):
            h2_text = line[3:].strip() if line.startswith("## ") else line.replace("[H2]", "").strip()
            is_prologue = any(k in h2_text.lower() for k in ["prologue", "prolog"])
            if is_prologue and target_format != "kindle":
                add_odd_page_section(doc, target_format, reset_to_one=True, show_page_numbers=True)
            else:
                last_p = doc.paragraphs[-1] if doc.paragraphs else None
                has_trailing_break = False
                if last_p is not None:
                    xml_str = last_p._p.xml
                    if 'w:type="page"' in xml_str or last_p.style.name == 'Heading 1':
                        has_trailing_break = True
                if len(doc.paragraphs) > 0 and not has_trailing_break:
                    doc.add_page_break()
            doc.add_paragraph(h2_text, style='Heading 2')
            state["is_first_paragraph"] = True
            continue



        # 4. Scene Breaks
        if line in ["***", "* * *"]:
            doc.add_paragraph("* * *", style='Star')
            state["is_first_paragraph"] = True
            continue

        # 5. Narrative Body Paragraphs (with optional [BFI] and inline notes)
        force_no_indent = line.startswith("[BFI]")
        line = line.replace("[BFI]", "").replace("[SMALL]", "").strip()

        p_style = 'body_no_indent' if (state["is_first_paragraph"] or force_no_indent) else 'body'
        p = doc.add_paragraph(style=p_style)
        state["is_first_paragraph"] = False

        pos = 0
        for match in note_ref_pattern.finditer(line):
            text_before = line[pos:match.start()].rstrip()
            if text_before:
                _append_formatted_runs(p, text_before)

            note_id = match.group(2) or match.group(3)
            if enable_notes and note_id in notes_dict:
                if target_format != "kindle":
                    fn_manager.add_footnote(p, notes_dict[note_id])
                    rest = line[match.end():].lstrip()
                    if rest and rest[0] not in ".,;:!?":
                        p.add_run(" ")
                else:
                    if note_id not in state["used_notes"]:
                        state["used_notes"].append(note_id)
                    display_num = state["used_notes"].index(note_id) + 1
                    add_bookmark(p, f"source_{note_id}", state["bm_counter"])
                    state["bm_counter"] += 1
                    add_hyperlink(p, f"[{display_num}]", f"target_{note_id}")
                    rest = line[match.end():].lstrip()
                    if rest and rest[0] not in ".,;:!?":
                        p.add_run(" ")
            pos = match.end()


        remaining_text = line[pos:].lstrip()
        if remaining_text:
            _append_formatted_runs(p, remaining_text)

    if target_format == "kindle" and state["used_notes"]:
        _flush_kindle_endnotes(doc, state["used_notes"], notes_dict, state["bm_counter"], "Note explicative / Notes")