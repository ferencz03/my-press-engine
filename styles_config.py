# -*- coding: utf-8 -*-
"""
My Press Engine - Page Geometry & Typographic Styles Configuration
Author: Ferencz Lazar-Mand
Year: 2026

Initializes the Word (.docx) document, injects native OpenXML rules for print
geometries (including w:mirrorMargins and w:autoHyphenation), supports standard
publishing presets as well as custom dimensions (in millimeters), and defines
a scalable typographic style hierarchy with user-selectable fonts and sizes.
"""

import docx
from docx.shared import Pt, Cm, Mm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml import OxmlElement, ns


AVAILABLE_FONTS = [
    "Georgia",
    "Garamond",
    "Times New Roman",
    "Palatino Linotype",
    "Calibri",
    "Arial"
]


def initialize_document(
    target_format="paperback_5x8",
    custom_width_mm=210.0,
    custom_height_mm=297.0,
    custom_mirror=True
):
    """
    Creates a new Word document configured with exact page geometry and margins
    for standard publishing presets or custom millimeter dimensions.
    """
    doc = docx.Document()

    profiles = {
        "paperback_5x8": {
            "width": Cm(12.7), "height": Cm(20.32),
            "top": Cm(1.9), "bottom": Cm(1.9), "inside": Cm(1.9), "outside": Cm(1.5),
            "mirror": True
        },
        "paperback_6x9": {
            "width": Cm(15.24), "height": Cm(22.86),
            "top": Cm(2.0), "bottom": Cm(2.0), "inside": Cm(2.1), "outside": Cm(1.6),
            "mirror": True
        },
        "A4": {
            "width": Cm(21.0), "height": Cm(29.7),
            "top": Cm(2.0), "bottom": Cm(2.0), "inside": Cm(2.5), "outside": Cm(2.0),
            "mirror": True
        },
        "A5": {
            "width": Cm(14.8), "height": Cm(21.0),
            "top": Cm(1.8), "bottom": Cm(1.8), "inside": Cm(2.0), "outside": Cm(1.5),
            "mirror": True
        },
        "kindle": {
            "width": Cm(15.24), "height": Cm(22.86),
            "top": Cm(1.8), "bottom": Cm(1.8), "inside": Cm(1.8), "outside": Cm(1.8),
            "mirror": False
        },
        "custom": {
            "width": Mm(float(custom_width_mm)),
            "height": Mm(float(custom_height_mm)),
            "top": Cm(2.0),
            "bottom": Cm(2.0),
            "inside": Cm(2.2 if custom_mirror else 2.0),
            "outside": Cm(1.8 if custom_mirror else 2.0),
            "mirror": bool(custom_mirror)
        }
    }

    cfg = profiles.get(target_format, profiles["paperback_5x8"])

    for section in doc.sections:
        section.page_width = cfg["width"]
        section.page_height = cfg["height"]
        section.top_margin = cfg["top"]
        section.bottom_margin = cfg["bottom"]
        section.left_margin = cfg["inside"]
        section.right_margin = cfg["outside"]
        section.gutter = Cm(0)

        if cfg["mirror"]:
            sectPr = section._sectPr
            mirror_el = OxmlElement('w:mirrorMargins')
            sectPr.append(mirror_el)

        section.different_first_page_header_footer = True

    return doc


def enable_auto_hyphenation(doc, enable=True):
    """
    Injects native OpenXML automatic hyphenation (<w:autoHyphenation>) into
    document settings for justified print layouts.
    """
    if not enable:
        return
    try:
        settings = doc.settings._element
        auto_hyph = OxmlElement('w:autoHyphenation')
        auto_hyph.set(ns.qn('w:val'), 'true')
        settings.append(auto_hyph)
    except Exception:
        pass


def _fix_font_internals(style_obj, font_name):
    """
    Forces Word to apply the chosen typeface across ASCII, High-ANSI,
    and Complex Script (CS) XML schemas.
    """
    try:
        rPr = style_obj._element.get_or_add_rPr()
        rFonts = rPr.get_or_add_rFonts()
        rFonts.set(ns.qn('w:ascii'), font_name)
        rFonts.set(ns.qn('w:hAnsi'), font_name)
        rFonts.set(ns.qn('w:cs'), font_name)
    except Exception:
        pass


def create_paragraph_style(
    styles, name, base_name='Normal', font_name='Georgia',
    size_pt=11, bold=False, italic=False, align=None,
    indent_cm=0.0, space_before=0, space_after=0, line_spacing=1.15
):
    """
    Creates or updates a paragraph style in the document collection with
    strict typographic parameters.
    """
    if name in styles:
        style_obj = styles[name]
    else:
        style_obj = styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        style_obj.base_style = styles[base_name]

    font = style_obj.font
    font.name = font_name
    _fix_font_internals(style_obj, font_name)
    font.size = Pt(size_pt)
    font.bold = bold
    font.italic = italic
    font.color.rgb = RGBColor(0, 0, 0)

    p_format = style_obj.paragraph_format
    if align:
        p_format.alignment = align
    p_format.space_before = Pt(space_before)
    p_format.space_after = Pt(space_after)
    p_format.line_spacing = line_spacing
    p_format.first_line_indent = Cm(indent_cm) if indent_cm > 0 else Cm(0)

    return style_obj


def configure_all_styles(
    doc,
    target_format="paperback_5x8",
    font_name="Georgia",
    base_font_size=None
):
    """
    Assembles the complete typographic style hierarchy, scaling headings
    and front matter proportionally to the user-selected body font size.
    """
    styles = doc.styles

    if base_font_size is not None:
        base_size = float(base_font_size)
    else:
        base_size = 12.0 if target_format == "kindle" else 11.0

    body_align = (
        WD_ALIGN_PARAGRAPH.LEFT
        if target_format == "kindle"
        else WD_ALIGN_PARAGRAPH.JUSTIFY
    )

    # 1. Core Narrative Body Styles
    create_paragraph_style(styles, 'Normal', font_name=font_name, size_pt=base_size)
    style_body = create_paragraph_style(
        styles, 'body', font_name=font_name, size_pt=base_size,
        align=body_align, indent_cm=0.5, line_spacing=1.15
    )
    style_bfi = create_paragraph_style(
        styles, 'body_no_indent', font_name=font_name, size_pt=base_size,
        align=body_align, indent_cm=0.0, line_spacing=1.15
    )

    # Scene Separator (* * *)
    star_align = (
        WD_ALIGN_PARAGRAPH.LEFT
        if target_format == "kindle"
        else WD_ALIGN_PARAGRAPH.CENTER
    )
    style_star = create_paragraph_style(
        styles, 'Star', font_name=font_name, size_pt=base_size,
        align=star_align, space_before=14, space_after=14
    )

    # 2. Structural Headings (Proportional to base_size)
    size_h1 = base_size + 4.0
    size_h2 = base_size + 1.5
    style_h1 = create_paragraph_style(
        styles, 'Heading 1', font_name=font_name, size_pt=size_h1, bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER, space_before=24, space_after=18
    )
    style_h2 = create_paragraph_style(
        styles, 'Heading 2', font_name=font_name, size_pt=size_h2, bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER, space_before=18, space_after=14
    )

    style_star.next_paragraph_style = style_bfi
    style_h1.next_paragraph_style = style_bfi
    style_h2.next_paragraph_style = style_bfi

    # 3. Front Matter Styles
    size_t = base_size * 2.0
    size_s = base_size + 2.0
    create_paragraph_style(
        styles, 'title_center', font_name=font_name, size_pt=size_t, bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER, space_before=36, space_after=10
    )
    create_paragraph_style(
        styles, 'subtitle', font_name=font_name, size_pt=size_s, italic=True,
        align=WD_ALIGN_PARAGRAPH.CENTER, space_before=6, space_after=24
    )
    create_paragraph_style(
        styles, 'author', font_name=font_name, size_pt=size_h1, bold=True,
        align=WD_ALIGN_PARAGRAPH.CENTER, space_before=12, space_after=12
    )
    create_paragraph_style(
        styles, 'tagline', font_name=font_name, size_pt=base_size, italic=True,
        align=WD_ALIGN_PARAGRAPH.CENTER, space_before=12, space_after=12
    )
    create_paragraph_style(
        styles, 'dedication', font_name=font_name, size_pt=size_h2, italic=True,
        align=WD_ALIGN_PARAGRAPH.CENTER, space_before=48, space_after=12
    )
    create_paragraph_style(
        styles, 'motto', font_name=font_name, size_pt=base_size, italic=True,
        align=WD_ALIGN_PARAGRAPH.RIGHT, space_before=36, space_after=12
    )
    create_paragraph_style(
        styles, 'small_print', font_name=font_name, size_pt=max(8.5, base_size - 1.5),
        line_spacing=1.05, align=WD_ALIGN_PARAGRAPH.LEFT, space_after=4
    )

    # 4. Footnote Styles (For Print Profiles)
    if target_format != "kindle":
        for st_name, f_size, is_super in [('Footnote Reference', 8, True), ('Footnote Text', 9, False)]:
            try:
                st = styles[st_name] if st_name in styles else styles.add_style(st_name, WD_STYLE_TYPE.CHARACTER if is_super else WD_STYLE_TYPE.PARAGRAPH)
                st.font.name = font_name
                _fix_font_internals(st, font_name)
                st.font.size = Pt(f_size)
                if is_super:
                    st.font.superscript = True
                else:
                    st.paragraph_format.line_spacing = 1.0
            except Exception:
                pass
