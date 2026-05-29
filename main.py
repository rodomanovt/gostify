"""
gost_formatter.py
=================
Принимает .docx файл с markdown-подобной разметкой заголовков (# ## ###)
и генерирует новый .docx, оформленный по правилам вуза (см. Правила оформления).

Поддерживаемые элементы входного файла:
  # Заголовок        → Заголовок 1-го уровня (раздел)
  ## Заголовок       → Заголовок 2-го уровня (подраздел)
  ### Заголовок      → Заголовок 3-го уровня (пункт)
  ```...```          → Листинг программы (блок с Courier New)
  Таблицы Word       → форматируются автоматически
  Обычный абзац      → основной текст

Если документ содержит хотя бы один заголовок, перед основным текстом
автоматически вставляется раздел «СОДЕРЖАНИЕ» с полем TOC.
Поле TOC обновляется при первом открытии файла в Word (Ctrl+A → F9).

Использование:
  python gost_formatter.py input.docx output.docx
"""

import re
import sys
from copy import deepcopy

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ---------------------------------------------------------------------------
# Константы (все размеры по документу «Правила оформления»)
# ---------------------------------------------------------------------------

FONT_MAIN = "Times New Roman"
FONT_CODE = "Courier New"

# Поля страницы в сантиметрах
MARGIN_LEFT   = Cm(3.0)
MARGIN_RIGHT  = Cm(1.0)
MARGIN_TOP    = Cm(2.0)
MARGIN_BOTTOM = Cm(2.0)

# Основной текст
BODY_FONT_SIZE  = Pt(14)
BODY_FIRST_LINE = Cm(1.25)

# Заголовки
H1_SIZE = Pt(18)
H2_SIZE = Pt(16)
H3_SIZE = Pt(14)

# Подписи
CAPTION_SIZE = Pt(12)

# Листинг
CODE_SIZE = Pt(10)


# ---------------------------------------------------------------------------
# Вспомогательные функции для форматирования
# ---------------------------------------------------------------------------
from docx.oxml.ns import qn

def has_image(para):
    """Проверяет, содержит ли абзац рисунок."""
    return len(para._element.xpath('.//pic:pic')) > 0

def clean_caption_text(text):
    """Удаляет старую нумерацию вида 'Рисунок 1.2 —' из текста подписи."""
    # Регулярка ищет "Рисунок", цифры с точкой, тире и пробелы
    pattern = re.compile(r"^Рисунок\s+\d+[\d\.]*\s*[-—]\s*", re.IGNORECASE)
    match = pattern.match(text)
    if match:
        return text[len(match.group(0)):].strip()
    # Если просто "Рисунок" или другой формат, возвращаем как есть (или чистим осторожнее)
    if text.lower().startswith("рисунок"):
        return re.sub(r"^Рисунок\s+.*?\s*[-—]\s*", "", text, flags=re.IGNORECASE).strip()
    return text

def set_paragraph_format(para,
                          font_name=FONT_MAIN,
                          font_size=BODY_FONT_SIZE,
                          bold=False,
                          italic=False,
                          all_caps=False,
                          alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
                          first_line_indent=BODY_FIRST_LINE,
                          space_before=Pt(0),
                          space_after=Pt(0),
                          line_spacing=None,
                          keep_with_next=False,
                          page_break_before=False):
    """Применяет все параметры форматирования к абзацу и его runs."""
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


def apply_body_style(para):
    """Основной текст по Таблице 1.1."""
    set_paragraph_format(
        para,
        font_name=FONT_MAIN,
        font_size=BODY_FONT_SIZE,
        bold=False,
        alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_line_indent=BODY_FIRST_LINE,
        space_before=Pt(0),
        space_after=Pt(0),
        line_spacing=1.5,
    )


def apply_heading_style(para, level):
    """
    Заголовки по Таблице 2.1.
    level: 1, 2, 3
    """
    cfg = {
        1: dict(size=H1_SIZE, space_before=Pt(0),  space_after=Pt(12),
                all_caps=True, page_break_before=True,  keep_with_next=True),
        2: dict(size=H2_SIZE, space_before=Pt(24), space_after=Pt(12),
                all_caps=False, page_break_before=False, keep_with_next=True),
        3: dict(size=H3_SIZE, space_before=Pt(24), space_after=Pt(12),
                all_caps=False, page_break_before=False, keep_with_next=True),
    }
    c = cfg.get(level, cfg[3])
    set_paragraph_format(
        para,
        font_name=FONT_MAIN,
        font_size=c["size"],
        bold=True,
        all_caps=c["all_caps"],
        alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_line_indent=BODY_FIRST_LINE,
        space_before=c["space_before"],
        space_after=c["space_after"],
        line_spacing=1.5,
        keep_with_next=c["keep_with_next"],
        page_break_before=c["page_break_before"],
    )


def apply_caption_figure_style(para):
    """Подпись к иллюстрации (Таблица 7.1): полужирный, 12 пт, по центру."""
    set_paragraph_format(
        para,
        font_name=FONT_MAIN,
        font_size=CAPTION_SIZE,
        bold=True,
        alignment=WD_ALIGN_PARAGRAPH.CENTER,
        first_line_indent=Cm(0),
        space_before=Pt(0),
        space_after=Pt(6),
        line_spacing=1.0,
    )


def apply_caption_table_style(para):
    """Надпись к таблице (Таблица 6.1): курсив, 12 пт, по ширине."""
    set_paragraph_format(
        para,
        font_name=FONT_MAIN,
        font_size=CAPTION_SIZE,
        italic=True,
        alignment=WD_ALIGN_PARAGRAPH.JUSTIFY,
        first_line_indent=Cm(0),
        space_before=Pt(6),
        space_after=Pt(0),
        line_spacing=1.0,
    )


def apply_caption_listing_style(para):
    """Надпись листинга (Таблица 8.1): курсив, 12 пт, по левому краю."""
    set_paragraph_format(
        para,
        font_name=FONT_MAIN,
        font_size=CAPTION_SIZE,
        italic=True,
        alignment=WD_ALIGN_PARAGRAPH.LEFT,
        first_line_indent=Cm(0),
        space_before=Pt(6),
        space_after=Pt(0),
        line_spacing=1.0,
    )


def apply_code_style(para):
    """Содержание листинга (Таблица 8.1): Courier New, 10 пт, по левому краю."""
    set_paragraph_format(
        para,
        font_name=FONT_CODE,
        font_size=CODE_SIZE,
        bold=False,
        alignment=WD_ALIGN_PARAGRAPH.LEFT,
        first_line_indent=Cm(0),
        space_before=Pt(0),
        space_after=Pt(0),
        line_spacing=1.0,
    )


def add_border_to_paragraph(para):
    """Добавляет рамку вокруг абзаца (для листинга, п. 8.4)."""
    pPr = para._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement(f"w:{side}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "4")
        el.set(qn("w:color"), "000000")
        pBdr.append(el)
    pPr.append(pBdr)


def set_page_margins(doc):
    """Поля страницы по п. 1.5."""
    for section in doc.sections:
        section.left_margin   = MARGIN_LEFT
        section.right_margin  = MARGIN_RIGHT
        section.top_margin    = MARGIN_TOP
        section.bottom_margin = MARGIN_BOTTOM


def add_page_numbers(doc):
    """Нумерация страниц по центру внизу (п. 1.3)."""
    for section in doc.sections:
        footer = section.footer
        footer.is_linked_to_previous = False
        para = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = para.add_run()
        run.font.name = FONT_MAIN
        run.font.size = BODY_FONT_SIZE
        fldChar1 = OxmlElement("w:fldChar")
        fldChar1.set(qn("w:fldCharType"), "begin")
        instrText = OxmlElement("w:instrText")
        instrText.text = "PAGE"
        fldChar2 = OxmlElement("w:fldChar")
        fldChar2.set(qn("w:fldCharType"), "separate")
        fldChar3 = OxmlElement("w:fldChar")
        fldChar3.set(qn("w:fldCharType"), "end")
        run._r.extend([fldChar1, instrText, fldChar2, fldChar3])


def format_tables(doc):
    """
    Форматирует все таблицы документа по Таблице 6.1:
    - содержимое: Times New Roman, 12 пт, одинарный интервал
    - заголовки столбцов: по центру; ячейки строк: по левому краю
    """
    for table in doc.tables:
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        for i, row in enumerate(table.rows):
            for j, cell in enumerate(row.cells):
                for para in cell.paragraphs:
                    alignment = (
                        WD_ALIGN_PARAGRAPH.CENTER if i == 0
                        else WD_ALIGN_PARAGRAPH.LEFT
                    )
                    set_paragraph_format(
                        para,
                        font_name=FONT_MAIN,
                        font_size=CAPTION_SIZE,
                        alignment=alignment,
                        first_line_indent=Cm(0),
                        space_before=Pt(0),
                        space_after=Pt(0),
                        line_spacing=1.0,
                    )


# ---------------------------------------------------------------------------
# Встроенные стили заголовков (нужны для TOC)
# ---------------------------------------------------------------------------

# Word строит оглавление по встроенным стилям Heading1/Heading2/Heading3.
# python-docx назначает стиль через para.style, но встроенные стили могут
# отсутствовать в новом документе. Назначаем их напрямую через XML-атрибут
# <w:pStyle w:val="Heading1"> и одновременно сохраняем визуальное
# форматирование через прямые атрибуты (rPr/pPr), чтобы стиль Word не
# перекрывал наш ГОСТ-вид.

_HEADING_STYLE_ID = {1: "Heading1", 2: "Heading2", 3: "Heading3"}


def _set_heading_xml_style(para, level):
    """
    Назначает параграфу встроенный стиль HeadingN через XML.
    Это необходимо, чтобы поле TOC видело заголовок.
    """
    pPr = para._p.get_or_add_pPr()
    # Удаляем существующий <w:pStyle>, если есть
    for old in pPr.findall(qn("w:pStyle")):
        pPr.remove(old)
    pStyle = OxmlElement("w:pStyle")
    pStyle.set(qn("w:val"), _HEADING_STYLE_ID[level])
    pPr.insert(0, pStyle)


# ---------------------------------------------------------------------------
# Оглавление (TOC)
# ---------------------------------------------------------------------------

def _make_toc_field_paragraph(doc):
    r"""
    Создаёт абзац с полем TOC \o "1-3" \h \z \u.
    Параметры поля:
      \o "1-3"  — собирать заголовки уровней 1-3
      \h        — сделать записи гиперссылками
      \z        — скрыть номера в веб-макете
      \u        — использовать уровни структуры абзацев
    Поле обновится при открытии файла в Word (или Ctrl+A -> F9).
    """
    p = OxmlElement("w:p")

    # Форматирование абзаца: основной текст без отступа первой строки
    pPr = OxmlElement("w:pPr")
    jc = OxmlElement("w:jc")
    jc.set(qn("w:val"), "both")
    ind = OxmlElement("w:ind")
    ind.set(qn("w:firstLine"), "0")
    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:line"), "360")          # полуторный (240 * 1.5)
    spacing.set(qn("w:lineRule"), "auto")
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")
    pPr.extend([jc, ind, spacing])

    # run с форматированием шрифта
    rPr = OxmlElement("w:rPr")
    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), FONT_MAIN)
    rFonts.set(qn("w:hAnsi"), FONT_MAIN)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "28")   # 14 пт = 28 half-points
    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), "28")
    rPr.extend([rFonts, sz, szCs])

    r = OxmlElement("w:r")
    r.append(rPr)

    fldBegin = OxmlElement("w:fldChar")
    fldBegin.set(qn("w:fldCharType"), "begin")
    fldBegin.set(qn("w:dirty"), "true")   # пометить как «требует обновления»

    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = ' TOC \\o "1-3" \\h \\z \\u '

    fldSep = OxmlElement("w:fldChar")
    fldSep.set(qn("w:fldCharType"), "separate")

    fldEnd = OxmlElement("w:fldChar")
    fldEnd.set(qn("w:fldCharType"), "end")

    r.extend([fldBegin, instrText, fldSep, fldEnd])
    p.append(pPr)
    p.append(r)
    return p

from docx.enum.style import WD_STYLE_TYPE

def setup_toc_styles(doc):
    """
    Настраивает стили TOC 1, TOC 2, TOC 3.
    """
    for i in range(1, 4):
        style_name = f'TOC {i}'
        
        # Если стиля нет, создаем его (на случай чистого документа)
        if style_name not in doc.styles:
            style = doc.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
        else:
            style = doc.styles[style_name]
            
        # Настройка шрифта
        font = style.font
        font.name = FONT_MAIN
        font.size = BODY_FONT_SIZE
        font.color.rgb = RGBColor(0, 0, 0) # Черный цвет
        font.bold = False
        font.italic = False
        
        # Настройка абзаца
        p_format = style.paragraph_format
        p_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_format.line_spacing = 1.5
        p_format.space_before = Pt(0)
        p_format.space_after = Pt(0)
        p_format.first_line_indent = Pt(0)


def insert_toc(doc):
    """
    Вставляет страницу «СОДЕРЖАНИЕ» в начало документа:
      1. Заголовок «СОДЕРЖАНИЕ» (стиль Heading1, по центру, все прописные)
      2. Поле TOC
      3. Разрыв страницы после TOC
    """
    body = doc.element.body
    insert_pos = 0   # вставляем перед всем существующим контентом

    # --- Разрыв страницы после TOC (вставляем первым, т.к. prepend) ---
    page_break_p = OxmlElement("w:p")
    pb_pPr = OxmlElement("w:pPr")
    pb_spacing = OxmlElement("w:spacing")
    pb_spacing.set(qn("w:before"), "0")
    pb_spacing.set(qn("w:after"), "0")
    pb_pPr.append(pb_spacing)
    pb_r = OxmlElement("w:r")
    pb_fld = OxmlElement("w:br")
    pb_fld.set(qn("w:type"), "page")
    pb_r.append(pb_fld)
    page_break_p.extend([pb_pPr, pb_r])

    # --- Поле TOC ---
    toc_p = _make_toc_field_paragraph(doc)

    # --- Заголовок «СОДЕРЖАНИЕ» ---
    title_p = OxmlElement("w:p")
    t_pPr = OxmlElement("w:pPr")

    # Стиль Heading1 — чтобы сам заголовок НЕ попадал в оглавление,
    # ему нужно outlineLevel = 9 (вне диапазона TOC).
    # Используем отдельный стиль «TOCHeading» или просто прямое форматирование.
    t_jc = OxmlElement("w:jc")
    t_jc.set(qn("w:val"), "center")
    t_ind = OxmlElement("w:ind")
    t_ind.set(qn("w:firstLine"), "0")
    t_spacing = OxmlElement("w:spacing")
    t_spacing.set(qn("w:line"), "360")
    t_spacing.set(qn("w:lineRule"), "auto")
    t_spacing.set(qn("w:before"), "0")
    t_spacing.set(qn("w:after"), str(int(Pt(12).pt * 20)))  # 12 пт в twips
    # outlineLevel 9 = не включать в TOC
    t_outlineLvl = OxmlElement("w:outlineLvl")
    t_outlineLvl.set(qn("w:val"), "9")
    t_pPr.extend([t_jc, t_ind, t_spacing, t_outlineLvl])

    t_rPr = OxmlElement("w:rPr")
    t_bold = OxmlElement("w:b")
    t_caps = OxmlElement("w:caps")
    t_rFonts = OxmlElement("w:rFonts")
    t_rFonts.set(qn("w:ascii"), FONT_MAIN)
    t_rFonts.set(qn("w:hAnsi"), FONT_MAIN)
    t_sz = OxmlElement("w:sz")
    t_sz.set(qn("w:val"), "36")    # 18 пт
    t_szCs = OxmlElement("w:szCs")
    t_szCs.set(qn("w:val"), "36")
    t_rPr.extend([t_bold, t_caps, t_rFonts, t_sz, t_szCs])

    t_r = OxmlElement("w:r")
    t_r.append(t_rPr)
    t_t = OxmlElement("w:t")
    t_t.text = "СОДЕРЖАНИЕ"
    t_r.append(t_t)
    title_p.extend([t_pPr, t_r])

    # Вставляем элементы в начало body в нужном порядке:
    # title_p (индекс 0) → toc_p (индекс 1) → page_break_p (индекс 2)
    # Используем нарастающий индекс, чтобы каждый следующий шёл после предыдущего.
    body.insert(insert_pos,     title_p)
    body.insert(insert_pos + 1, toc_p)
    body.insert(insert_pos + 2, page_break_p)


# ---------------------------------------------------------------------------
# Классификация абзацев
# ---------------------------------------------------------------------------

HEADING_RE = re.compile(r"^(#{1,3})\s+(.*)")
LISTING_START_RE = re.compile(r"^```")
FIGURE_CAPTION_RE = re.compile(r"^Рисунок\s+\d", re.IGNORECASE)
TABLE_CAPTION_RE  = re.compile(r"^Таблица\s+\d", re.IGNORECASE)
LISTING_CAPTION_RE = re.compile(r"^Листинг\s+\d", re.IGNORECASE)


def classify(text):
    """Возвращает тип абзаца."""
    m = HEADING_RE.match(text)
    if m:
        level = len(m.group(1))
        return ("heading", min(level, 3), m.group(2).strip())
    if LISTING_START_RE.match(text):
        return ("listing_fence", None, text)
    if FIGURE_CAPTION_RE.match(text):
        return ("caption_figure", None, text)
    if TABLE_CAPTION_RE.match(text):
        return ("caption_table", None, text)
    if LISTING_CAPTION_RE.match(text):
        return ("caption_listing", None, text)
    return ("body", None, text)

def copy_paragraph_element(src_para, out_doc):
    """Копирует параграф из исходного документа в новый, сохраняя изображения."""
    # Создаем новый пустой параграф в целевом документе
    new_p = out_doc.add_paragraph()
    # Заменяем его XML-элемент на элемент из исходного документа
    new_p._p.getparent().replace(new_p._p, src_para._element)
    return new_p


# ---------------------------------------------------------------------------
# Основная логика форматирования
# ---------------------------------------------------------------------------

import re
import sys
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

# ... (все ваши существующие константы и функции apply_... остаются без изменений) ...

from docx.oxml import OxmlElement

def rewrite_paragraph(para, text, style_func):
    para.clear()
    para.add_run(text)
    style_func(para)

def format_document(input_path: str, output_path: str):
    doc = Document(input_path)
    set_page_margins(doc)

    current_section = 1      
    fig_counters = {}        
    in_listing = False
    has_headings = False
    
    # Чтобы корректно удалять/вставлять, итерируемся по списку
    paragraphs = list(doc.paragraphs)
    
    for i, para in enumerate(paragraphs):
        text = para.text.strip()

        # 1. Обработка Листинга
        if text.startswith("```"):
            in_listing = not in_listing
            p = para._element
            p.getparent().remove(p) # Удаляем строку с ```
            continue
            
        if in_listing:
            apply_code_style(para)
            add_border_to_paragraph(para)
            continue

        # 2. Обработка Рисунков
        if has_image(para):
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            fig_counters[current_section] = fig_counters.get(current_section, 0) + 1
            k = fig_counters[current_section]
            
            next_idx = i + 1
            caption_text = f"Рисунок {current_section}.{k} — "
            
            if next_idx < len(paragraphs) and FIGURE_CAPTION_RE.match(paragraphs[next_idx].text):
                target_para = paragraphs[next_idx]
                clean_text = clean_caption_text(target_para.text)
                rewrite_paragraph(target_para, f"{caption_text}{clean_text}", apply_caption_figure_style)
            else:
                new_para = doc.add_paragraph(caption_text)
                apply_caption_figure_style(new_para)
                # Вставляем XML-элемент сразу после картинки
                para._p.addnext(new_para._p)
            continue

        # 3. Остальные элементы
        kind, level, content = classify(text)
        
        if kind == "heading":
            has_headings = True
            if level == 1:
                match = re.match(r"(\d+)", content)
                if match: current_section = int(match.group(1))
            
            rewrite_paragraph(para, content, lambda p: apply_heading_style(p, level))
            _set_heading_xml_style(para, level) # ВАЖНО: Применяем стиль XML для TOC
            
        elif kind == "caption_table":
            rewrite_paragraph(para, content, apply_caption_table_style)
        elif kind == "caption_listing":
            rewrite_paragraph(para, content, apply_caption_listing_style)
        elif text: # Body
            rewrite_paragraph(para, content, apply_body_style)
        else: # Пустой
            p = para._element
            if p.getparent() is not None:
                p.getparent().remove(p)

    # Завершающие операции
    format_tables(doc)
    
    if has_headings:
        setup_toc_styles(doc)
        insert_toc(doc)
        print("  → Оглавление добавлено.")

    add_page_numbers(doc)
    doc.save(output_path)
    print(f"✓ Готово: {output_path}")

# Вспомогательная функция для перезаписи текста без удаления картинки
def rewrite_paragraph(para, text, style_func):
    para.clear()  
    para.add_run(text)
    style_func(para)

# Функция has_image (убедитесь, что она есть)
def has_image(para):
    return len(para._element.xpath('.//pic:pic')) > 0


def _copy_tables(src: Document, out: Document):
    """
    Копирует таблицы из src в out.
    Примечание: python-docx не умеет копировать таблицы напрямую,
    поэтому используем deepcopy XML-элемента и вставляем в body.
    """
    for tbl in src.tables:
        tbl_copy = deepcopy(tbl._tbl)
        out.element.body.append(tbl_copy)


# ---------------------------------------------------------------------------
# Точка входа
# ---------------------------------------------------------------------------

if __name__ == "__main__":
    if len(sys.argv) != 3:
        print("Использование: python gost_formatter.py")
        sys.exit(1)
    format_document(sys.argv[1], sys.argv[2])