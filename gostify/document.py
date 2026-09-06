"""Низкоуровневые операции с XML и абзацами python-docx."""

from copy import deepcopy
from io import BytesIO

from docx.text.paragraph import Paragraph
from docx.opc.constants import RELATIONSHIP_TYPE as RT


_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
_STYLE_REFERENCE_ELEMENTS = {"pStyle", "rStyle", "tblStyle", "basedOn", "next", "link"}


def has_image(para):
    return len(para._element.xpath(".//pic:pic")) > 0


def is_pure_image_paragraph(para):
    return has_image(para) and not para.text.strip()


def run_has_image(run):
    return bool(run._r.xpath(".//pic:pic"))


def split_mixed_image_paragraph(doc, para):
    image_runs = [run for run in para.runs if run_has_image(run)]
    if not image_runs or not para.text.strip():
        return None
    image_para = doc.add_paragraph()
    para._p.addnext(image_para._p)
    for run in image_runs:
        image_para._p.append(deepcopy(run._r))
        para._p.remove(run._r)
    return image_para


def append_figure_reference_before(figure_para, figure_number):
    """Добавляет ссылку на рисунок в конец непосредственного абзаца перед ним."""
    previous = figure_para._p.getprevious()
    if previous is None or not previous.tag.endswith("}p"):
        return False

    text_para = Paragraph(previous, figure_para._parent)
    if not text_para.text.strip():
        return False
    # При последовательных рисунках предыдущим абзацем будет подпись
    # первого рисунка, а не абзац, на который нужно добавлять ссылку.
    if text_para.text.lstrip().lower().startswith("рисунок "):
        return False

    reference = f"(Рисунок {figure_number})"
    if reference in text_para.text:
        return False

    separator = "" if text_para.text.endswith((" ", "\t", "\n")) else " "
    run = text_para.add_run(f"{separator}{reference}")

    # Ссылка должна выглядеть как продолжение исходного текста.
    if len(text_para.runs) > 1:
        formatting = text_para.runs[-2]._r.rPr
        if formatting is not None:
            run._r.insert(0, deepcopy(formatting))
    return True


def remove_paragraph(para):
    element = para._element
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)


def rewrite_paragraph(para, text, style_func, *style_args):
    para.clear()
    para.add_run(text)
    style_func(para, *style_args)


def prepend_document_content(doc, source_doc):
    """Prepend the body of ``source_doc`` to ``doc``.

    The body XML is copied as-is so that the source document's formatting,
    page breaks, tables, and drawings are retained. Relationships used by
    drawings and hyperlinks are recreated in the destination package.
    """
    source_body = source_doc.element.body
    destination_body = doc.element.body
    relationship_ids = {}
    style_ids = _copy_styles(doc, source_doc)

    for relationship in source_doc.part.rels.values():
        if relationship.reltype == RT.IMAGE:
            image_part = doc.part.package.get_or_add_image_part(
                BytesIO(relationship.target_part.blob)
            )
            relationship_ids[relationship.rId] = doc.part.relate_to(
                image_part, RT.IMAGE
            )
        elif relationship.is_external:
            relationship_ids[relationship.rId] = doc.part.relate_to(
                relationship.target_ref, relationship.reltype, is_external=True
            )

    content = [child for child in source_body if not child.tag.endswith("}sectPr")]
    relationship_attributes = {
        f"{{{_REL_NS}}}id",
        f"{{{_REL_NS}}}embed",
        f"{{{_REL_NS}}}link",
    }

    for offset, child in enumerate(content):
        copied = deepcopy(child)
        for element in copied.iter():
            if element.tag.rsplit("}", 1)[-1] == "outlineLvl":
                parent = element.getparent()
                parent.remove(element)
                continue
            if element.tag.rsplit("}", 1)[-1] in _STYLE_REFERENCE_ELEMENTS:
                style_id = element.get(f"{{{_WORD_NS}}}val")
                if style_id in style_ids:
                    element.set(f"{{{_WORD_NS}}}val", style_ids[style_id])
            for attribute in relationship_attributes:
                old_id = element.get(attribute)
                if old_id in relationship_ids:
                    element.set(attribute, relationship_ids[old_id])
        destination_body.insert(offset, copied)


def _copy_styles(doc, source_doc):
    """Copy source styles under private IDs and return old-to-new mappings."""
    destination_styles = doc.styles.element
    source_styles = source_doc.styles.element
    source_style_elements = source_styles.findall(f"{{{_WORD_NS}}}style")
    style_ids = {
        style.get(f"{{{_WORD_NS}}}styleId"): f"Ttl_{style.get(f'{{{_WORD_NS}}}styleId')}"
        for style in source_style_elements
    }

    for style in source_style_elements:
        copied = deepcopy(style)
        copied.set(f"{{{_WORD_NS}}}styleId", style_ids[copied.get(f"{{{_WORD_NS}}}styleId")])
        for element in copied.iter():
            if element.tag.rsplit("}", 1)[-1] == "outlineLvl":
                parent = element.getparent()
                parent.remove(element)
                continue
            if element.tag.rsplit("}", 1)[-1] in _STYLE_REFERENCE_ELEMENTS:
                style_id = element.get(f"{{{_WORD_NS}}}val")
                if style_id in style_ids:
                    element.set(f"{{{_WORD_NS}}}val", style_ids[style_id])
        destination_styles.append(copied)
    return style_ids
