"""Сценарий преобразования документа, собранный из отдельных компонентов."""

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX

from .document import (append_figure_reference_before,
                       is_pure_image_paragraph, prepend_document_content,
                       remove_paragraph, rewrite_paragraph,
                       split_mixed_image_paragraph)
from .parser import classify, section_number
from .styles import (add_border_to_paragraph, add_page_numbers,
                      apply_body_style, apply_caption_figure_style,
                      apply_caption_listing_style, apply_caption_table_style,
                      apply_code_style, apply_heading_style,
                      clear_paragraph_background,
                      format_tables, set_page_margins)
from .toc import insert_toc, set_heading_xml_style, setup_toc_styles


def _add_figure_caption(doc, figure_number):
    caption = doc.add_paragraph()
    caption.add_run(f"Рисунок {figure_number} — ")
    placeholder = caption.add_run("M")
    apply_caption_figure_style(caption)
    placeholder.font.highlight_color = WD_COLOR_INDEX.YELLOW
    return caption


def _add_listing_caption(doc, listing_number):
    caption = doc.add_paragraph()
    caption.add_run(f"Листинг {listing_number} — ")
    placeholder = caption.add_run("M")
    apply_caption_listing_style(caption)
    caption.paragraph_format.keep_with_next = True
    placeholder.font.highlight_color = WD_COLOR_INDEX.YELLOW
    return caption


def format_document(input_path: str, include_toc: bool = False,
                    title_path: str | None = None):
    doc = Document(input_path)
    set_page_margins(doc)
    current_section, section_seen = 1, False
    fig_counters, listing_counters = {}, {}
    in_listing, has_headings = False, False

    for para in list(doc.paragraphs):
        text = para.text.strip()
        if text.startswith("```"):
            in_listing = not in_listing
            if in_listing:
                listing_counters[current_section] = listing_counters.get(current_section, 0) + 1
                listing_number = f"{current_section}.{listing_counters[current_section]}"
                caption = _add_listing_caption(doc, listing_number)
                para._p.addnext(caption._p)
            remove_paragraph(para)
            continue
        if in_listing:
            apply_code_style(para)
            clear_paragraph_background(para)
            add_border_to_paragraph(para)
            continue
        if is_pure_image_paragraph(para):
            para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            fig_counters[current_section] = fig_counters.get(current_section, 0) + 1
            figure_number = f"{current_section}.{fig_counters[current_section]}"
            append_figure_reference_before(para, figure_number)
            caption = _add_figure_caption(doc, figure_number)
            para._p.addnext(caption._p)
            continue
        if para._element.xpath(".//pic:pic"):
            image_para = split_mixed_image_paragraph(doc, para)
            if image_para is not None:
                apply_body_style(para)
                image_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
                fig_counters[current_section] = fig_counters.get(current_section, 0) + 1
                figure_number = f"{current_section}.{fig_counters[current_section]}"
                append_figure_reference_before(image_para, figure_number)
                caption = _add_figure_caption(doc, figure_number)
                image_para._p.addnext(caption._p)
                continue
            apply_body_style(para)
            continue

        kind, level, content = classify(text)
        if kind == "heading":
            has_headings = True
            if level == 1:
                current_section = section_number(content, current_section, section_seen)
                section_seen = True
            rewrite_paragraph(para, content, apply_heading_style, level)
            set_heading_xml_style(para, level)
        elif kind == "caption_table":
            rewrite_paragraph(para, content, apply_caption_table_style)
        elif kind == "caption_listing":
            rewrite_paragraph(para, content, apply_caption_listing_style)
        elif text:
            rewrite_paragraph(para, content, apply_body_style)
        else:
            remove_paragraph(para)

    format_tables(doc)
    if include_toc and has_headings:
        setup_toc_styles(doc)
        insert_toc(doc)
        print("  -> Оглавление добавлено. Чтобы оно отобразилось, нажмите Ctrl+A, F9 в Word")
    if title_path:
        title_doc = Document(title_path)
        prepend_document_content(doc, title_doc)
        print(f"  -> Титульный лист добавлен: {title_path}")
    add_page_numbers(doc)
    output_path = input_path.replace(".docx", "") + "_gost.docx"
    doc.save(output_path)
    print(f"✓ Готово: {output_path}")
    return output_path
