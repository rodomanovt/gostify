import re
import sys
from copy import deepcopy

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ---------------------------------------------------------------------------
# Константы
# ---------------------------------------------------------------------------
FONT_MAIN = "Times New Roman"
FONT_CODE = "Courier New"

MARGIN_LEFT   = Cm(3.0)
MARGIN_RIGHT  = Cm(1.0)
MARGIN_TOP    = Cm(2.0)
MARGIN_BOTTOM = Cm(2.0)

BODY_FONT_SIZE  = Pt(14)
BODY_FIRST_LINE = Cm(1.25)
H1_SIZE = Pt(18)
H2_SIZE = Pt(16)
H3_SIZE = Pt(14)
CAPTION_SIZE = Pt(12)
CODE_SIZE = Pt(10)

# ---------------------------------------------------------------------------
# Базовые функции форматирования
# ---------------------------------------------------------------------------

def set_paragraph_format(para, font_name=FONT_MAIN, font_size=BODY_FONT_SIZE, bold=False, 
                         italic=False, all_caps=False, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                         first_line_indent=BODY_FIRST_LINE, space_before=Pt(0), 
                         space_after=Pt(0), line_spacing=None, keep_with_next=False, 
                         page_break_before=False):
    pf = para.paragraph_format
    pf.alignment = alignment
    pf.first_line_indent = first_line_indent
    pf.space_before = space_before
    pf.space_after = space_after
    if line_spacing:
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

def apply_body_style(para):
    set_paragraph_format(para, font_size=BODY_FONT_SIZE, line_spacing=1.5)


def apply_heading_style(para, level):
    size = {1: Pt(18), 2: Pt(16), 3: Pt(14)}.get(level, Pt(14))
    set_paragraph_format(para, font_size=size, bold=True, all_caps=(level==1), 
                         space_before=Pt(24) if level > 1 else Pt(0), space_after=Pt(12))
    
    # 1. Назначаем стиль Heading N
    pPr = para._p.get_or_add_pPr()
    for old in pPr.findall(qn("w:pStyle")): pPr.remove(old)
    pStyle = OxmlElement("w:pStyle")
    pStyle.set(qn("w:val"), f"Heading{level}")
    pPr.insert(0, pStyle)
    
    # 2. Назначаем уровень структуры (Outline Level) для оглавления
    outline = OxmlElement("w:outlineLvl")
    outline.set(qn("w:val"), str(level - 1)) # H1=0, H2=1, H3=2
    pPr.append(outline)

def apply_caption_figure_style(para):
    set_paragraph_format(para, font_size=CAPTION_SIZE, bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER, 
                         first_line_indent=Cm(0), space_after=Pt(6), line_spacing=1.0)

def apply_caption_table_style(para):
    set_paragraph_format(para, font_size=CAPTION_SIZE, italic=True, first_line_indent=Cm(0), space_before=Pt(6), line_spacing=1.0)

def apply_code_style(para):
    set_paragraph_format(para, font_name=FONT_CODE, font_size=CODE_SIZE, first_line_indent=Cm(0), line_spacing=1.0)

def add_border_to_paragraph(para):
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single"); el.set(qn("w:sz"), "4"); el.set(qn("w:space"), "4"); el.set(qn("w:color"), "000000")
        pBdr.append(el)
    pPr.append(pBdr)

# ---------------------------------------------------------------------------
# Вспомогательные утилиты
# ---------------------------------------------------------------------------

def has_image(para):
    return len(para._element.xpath('.//pic:pic')) > 0

def clean_caption_text(text):
    return re.sub(r"^Рисунок\s+\d+[\d\.]*\s*[-—]\s*", "", text, flags=re.IGNORECASE).strip()

def _set_heading_xml_style(para, level):
    pPr = para._p.get_or_add_pPr()
    for old in pPr.findall(qn("w:pStyle")): pPr.remove(old)
    pStyle = OxmlElement("w:pStyle")
    pStyle.set(qn("w:val"), f"Heading{level}")
    pPr.insert(0, pStyle)

def rewrite_paragraph(para, text, style_func, level=None):
    para.clear()
    para.add_run(text)
    if level: style_func(para, level)
    else: style_func(para)

# ---------------------------------------------------------------------------
# Оглавление и окружение
# ---------------------------------------------------------------------------

def insert_toc(doc):
    body = doc.element.body
    
    # 1. Заголовок "СОДЕРЖАНИЕ"
    title_p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")
    jc = OxmlElement("w:jc"); jc.set(qn("w:val"), "center")
    pPr.append(jc)
    title_p.append(pPr)
    
    r = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    b = OxmlElement("w:b") # Bold
    caps = OxmlElement("w:caps") # All caps
    rPr.extend([b, caps])
    
    t = OxmlElement("w:t"); t.text = "СОДЕРЖАНИЕ"
    r.append(rPr); r.append(t)
    title_p.append(r)
    
    # 2. Поле TOC
    toc_p = OxmlElement("w:p")
    r_toc = OxmlElement("w:r")
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText"); instr.text = ' TOC \\o "1-3" \\h \\z \\u '
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    r_toc.extend([fld_begin, instr, fld_sep, fld_end])
    toc_p.append(r_toc)
    
    # 3. Разрыв страницы
    pb = OxmlElement("w:p")
    r_pb = OxmlElement("w:r"); br = OxmlElement("w:br"); br.set(qn("w:type"), "page")
    r_pb.append(br); pb.append(r_pb)
    
    # Вставка в начало
    body.insert(0, pb)
    body.insert(0, toc_p)
    body.insert(0, title_p)

# ---------------------------------------------------------------------------
# Основная логика
# ---------------------------------------------------------------------------

HEADING_RE = re.compile(r"^(#{1,3})\s+(.*)")
FIGURE_CAPTION_RE = re.compile(r"^Рисунок\s+\d", re.IGNORECASE)

def format_document(input_path, output_path):
    doc = Document(input_path)
    
    # Поля
    for section in doc.sections:
        section.left_margin, section.right_margin = MARGIN_LEFT, MARGIN_RIGHT
        section.top_margin, section.bottom_margin = MARGIN_TOP, MARGIN_BOTTOM
    
    current_section = 1
    fig_counters = {}
    in_listing = False
    has_headings = False
    
    # Итерируемся по списку, так как будем менять документ "на лету"
    paragraphs = list(doc.paragraphs)
    
    for i, para in enumerate(paragraphs):
        text = para.text.strip()

         # Обработка заголовков
        m = re.match(r"^(#{1,3})\s+(.*)", text)
        if m:
            has_headings = True
            level = len(m.group(1))
            content = m.group(2).strip()
            
            para.text = content
            apply_heading_style(para, level)
            _set_heading_xml_style(para, level)
            continue
        
        # 1. Листинги
        if text.startswith("```"):
            in_listing = not in_listing
            p = para._element
            p.getparent().remove(p)
            continue
        
        if in_listing:
            apply_code_style(para)
            add_border_to_paragraph(para)
            continue
            
        # 2. Картинки (сохраняем, но добавляем подпись)
        if has_image(para):
            fig_counters[current_section] = fig_counters.get(current_section, 0) + 1
            caption_text = f"Рисунок {current_section}.{fig_counters[current_section]} — "
            
            # Если следующий абзац похож на подпись, переоформляем его
            next_idx = i + 1
            if next_idx < len(paragraphs) and FIGURE_CAPTION_RE.match(paragraphs[next_idx].text):
                target_para = paragraphs[next_idx]
                rewrite_paragraph(target_para, f"{caption_text}{clean_caption_text(target_para.text)}", apply_caption_figure_style)
            else:
                new_para = doc.add_paragraph(caption_text)
                apply_caption_figure_style(new_para)
                para._p.addnext(new_para._p)
            continue
            
        # 3. Заголовки
        m = HEADING_RE.match(text)
        if m:
            has_headings = True
            level = len(m.group(1))
            content = m.group(2).strip()
            if level == 1: current_section = int(re.search(r"(\d+)", content).group(1) if re.search(r"(\d+)", content) else 1)
            
            rewrite_paragraph(para, content, apply_heading_style, level)
            _set_heading_xml_style(para, level)
            continue

        # 4. Обычный текст
        if text:
            apply_body_style(para)
            
    # Таблицы (форматирование)
    for table in doc.tables:
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    apply_caption_table_style(para)


    # Оглавление — вставляем в начало, если есть хотя бы один заголовок
    if has_headings:
        insert_toc(doc)
        print("  → Оглавление вставлено. Откройте файл в Word...")
        
    doc.save(output_path)
    print(f"Готово: {output_path}")

if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Использование: python gost_formatter.py <input.docx> <output.docx>")
    else:
        format_document(sys.argv[1], sys.argv[2])