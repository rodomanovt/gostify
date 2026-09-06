"""Стили абзацев, таблиц и страниц документа."""

from copy import deepcopy

from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from .config import (BODY_FIRST_LINE, BODY_FONT_SIZE, CAPTION_SIZE, CODE_SIZE,
                     FONT_CODE, FONT_MAIN, H1_SIZE, H2_SIZE, H3_SIZE,
                     MARGIN_BOTTOM, MARGIN_LEFT, MARGIN_RIGHT, MARGIN_TOP)


def set_paragraph_format(para, font_name=FONT_MAIN, font_size=BODY_FONT_SIZE,
                         bold=False, italic=False, all_caps=False,
                         alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         first_line_indent=BODY_FIRST_LINE, space_before=Pt(0),
                         space_after=Pt(0), line_spacing=None,
                         keep_with_next=False, page_break_before=False):
    pf = para.paragraph_format
    pf.alignment = alignment
    pf.first_line_indent = first_line_indent
    pf.space_before = space_before
    pf.space_after = space_after
    if line_spacing is not None:
        pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        pf.line_spacing = line_spacing
    pf.keep_with_next = keep_with_next
    pf.page_break_before = page_break_before
    for run in para.runs:
        run.font.name = font_name
        run.font.size = font_size
        run.font.bold = bold
        run.font.italic = italic
        run.font.all_caps = all_caps
        run.font.color.rgb = RGBColor(0, 0, 0)


def _style_paragraph(para, *, font_name=FONT_MAIN, font_size=BODY_FONT_SIZE, **kwargs):
    set_paragraph_format(para, font_name=font_name, font_size=font_size, **kwargs)


def apply_body_style(para):
    para.style = "Normal"
    _style_paragraph(para, font_size=BODY_FONT_SIZE,
                     alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                     first_line_indent=BODY_FIRST_LINE, line_spacing=1.5)


def apply_heading_style(para, level):
    config = {
        1: dict(size=H1_SIZE, space_before=Pt(0), space_after=Pt(12), all_caps=True, page_break_before=True),
        2: dict(size=H2_SIZE, space_before=Pt(24), space_after=Pt(12), all_caps=False, page_break_before=False),
        3: dict(size=H3_SIZE, space_before=Pt(24), space_after=Pt(12), all_caps=False, page_break_before=False),
    }
    cfg = config.get(level, config[3])
    _style_paragraph(para, font_size=cfg["size"], bold=True, all_caps=cfg["all_caps"],
                     alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, first_line_indent=BODY_FIRST_LINE,
                     space_before=cfg["space_before"], space_after=cfg["space_after"],
                     line_spacing=1.5, keep_with_next=True,
                     page_break_before=cfg["page_break_before"])


def _apply_caption_style(para, *, alignment, bold=False, italic=False,
                         space_before=Pt(0), space_after=Pt(0)):
    _style_paragraph(para, font_size=CAPTION_SIZE, bold=bold, italic=italic,
                     alignment=alignment, first_line_indent=Cm(0),
                     space_before=space_before, space_after=space_after, line_spacing=1.0)


def apply_caption_figure_style(para):
    _apply_caption_style(para, alignment=WD_ALIGN_PARAGRAPH.CENTER, bold=True, space_after=Pt(6))


def apply_caption_table_style(para):
    _apply_caption_style(para, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, italic=True, space_before=Pt(6))


def apply_caption_listing_style(para):
    _apply_caption_style(para, alignment=WD_ALIGN_PARAGRAPH.LEFT, italic=True, space_before=Pt(6))


def apply_code_style(para):
    _style_paragraph(para, font_name=FONT_CODE, font_size=CODE_SIZE,
                     alignment=WD_ALIGN_PARAGRAPH.LEFT, first_line_indent=Cm(0),
                     space_before=Pt(0), space_after=Pt(0), line_spacing=1.0)


def add_border_to_paragraph(para):
    p_bdr = OxmlElement("w:pBdr")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "4")
        el.set(qn("w:color"), "000000")
        p_bdr.append(el)
    para._p.get_or_add_pPr().append(p_bdr)


def clear_paragraph_background(para):
    p_pr = para._p.get_or_add_pPr()
    for old in p_pr.findall(qn("w:shd")):
        p_pr.remove(old)
    shading = OxmlElement("w:shd")
    shading.set(qn("w:val"), "clear")
    shading.set(qn("w:color"), "auto")
    shading.set(qn("w:fill"), "auto")
    p_pr.append(shading)
    for run in para.runs:
        r_pr = run._r.get_or_add_rPr()
        for tag in ("w:shd", "w:highlight"):
            for old in r_pr.findall(qn(tag)):
                r_pr.remove(old)
        r_pr.append(deepcopy(shading))


def set_page_margins(doc):
    for section in doc.sections:
        section.left_margin, section.right_margin = MARGIN_LEFT, MARGIN_RIGHT
        section.top_margin, section.bottom_margin = MARGIN_TOP, MARGIN_BOTTOM


def add_page_numbers(doc):
    for section in doc.sections:
        footer = section.footer
        footer.is_linked_to_previous = False
        para = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run()
        run.font.name, run.font.size = FONT_MAIN, BODY_FONT_SIZE
        for field_type, text in (("begin", None), (None, "PAGE"), ("separate", None), ("end", None)):
            element = OxmlElement("w:fldChar" if field_type else "w:instrText")
            if field_type:
                element.set(qn("w:fldCharType"), field_type)
            else:
                element.text = text
            run._r.append(element)


def format_tables(doc):
    for table in doc.tables:
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        for row_index, row in enumerate(table.rows):
            alignment = WD_ALIGN_PARAGRAPH.CENTER if row_index == 0 else WD_ALIGN_PARAGRAPH.LEFT
            for cell in row.cells:
                for para in cell.paragraphs:
                    _style_paragraph(para, font_size=CAPTION_SIZE, alignment=alignment,
                                     first_line_indent=Cm(0), space_before=Pt(0),
                                     space_after=Pt(0), line_spacing=1.0)
