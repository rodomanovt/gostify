"""Генерация поля оглавления и связанных стилей Word."""

from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from .config import BODY_FONT_SIZE, FONT_MAIN, HEADING_STYLE_ID
from .styles import apply_heading_style


def set_heading_xml_style(para, level):
    p_pr = para._p.get_or_add_pPr()
    for old in p_pr.findall(qn("w:pStyle")):
        p_pr.remove(old)
    style = OxmlElement("w:pStyle"); style.set(qn("w:val"), HEADING_STYLE_ID[level]); p_pr.insert(0, style)
    outline = OxmlElement("w:outlineLvl"); outline.set(qn("w:val"), str(level - 1)); p_pr.append(outline)


def _get_or_create_style(doc, name):
    return doc.styles[name] if name in doc.styles else doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)


def setup_toc_styles(doc):
    for index in range(1, 4):
        style = _get_or_create_style(doc, f"TOC {index}")
        style.font.name = FONT_MAIN; style.font.size = BODY_FONT_SIZE
        style.font.color.rgb = RGBColor(0, 0, 0); style.font.bold = False; style.font.italic = False
        fmt = style.paragraph_format; fmt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        fmt.line_spacing = 1.5; fmt.space_before = fmt.space_after = Pt(0); fmt.first_line_indent = Pt(0)


def _make_toc_field_paragraph():
    paragraph = OxmlElement("w:p"); p_pr = OxmlElement("w:pPr")
    for tag, attrs in (("w:jc", {"w:val": "both"}), ("w:ind", {"w:firstLine": "0"}),
                       ("w:spacing", {"w:line": "360", "w:lineRule": "auto", "w:before": "0", "w:after": "0"})):
        element = OxmlElement(tag)
        for key, value in attrs.items(): element.set(qn(key), value)
        p_pr.append(element)
    run = OxmlElement("w:r")
    begin = OxmlElement("w:fldChar"); begin.set(qn("w:fldCharType"), "begin"); begin.set(qn("w:dirty"), "true")
    instr = OxmlElement("w:instrText"); instr.set(qn("xml:space"), "preserve"); instr.text = ' TOC \\o "1-3" \\h \\z \\u '
    separate = OxmlElement("w:fldChar"); separate.set(qn("w:fldCharType"), "separate")
    end = OxmlElement("w:fldChar"); end.set(qn("w:fldCharType"), "end")
    run.extend([begin, instr, separate, end]); paragraph.extend([p_pr, run])
    return paragraph


def insert_toc(doc):
    body = doc.element.body
    # Сначала создаём обычный абзац, затем применяем к нему стиль Heading 1.
    title_para = doc.add_paragraph("СОДЕРЖАНИЕ")
    apply_heading_style(title_para, 1)
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    title_para.paragraph_format.first_line_indent = Pt(0)
    title_para.paragraph_format.page_break_before = False
    title_para.paragraph_format.keep_with_next = True

    # Заголовок оформлен как Heading 1, но исключён из собственного оглавления.
    p_pr = title_para._p.get_or_add_pPr()
    p_style = p_pr.find(qn("w:pStyle"))
    if p_style is None:
        p_style = OxmlElement("w:pStyle")
        p_pr.insert(0, p_style)
    p_style.set(qn("w:val"), HEADING_STYLE_ID[1])
    outline = p_pr.find(qn("w:outlineLvl"))
    if outline is None:
        outline = OxmlElement("w:outlineLvl")
        p_pr.append(outline)
    outline.set(qn("w:val"), "9")

    page_break = OxmlElement("w:p"); br = OxmlElement("w:br"); br.set(qn("w:type"), "page"); page_break.append(br)
    body.remove(title_para._p)
    body.insert(0, title_para._p)
    body.insert(1, _make_toc_field_paragraph())
    body.insert(2, page_break)
