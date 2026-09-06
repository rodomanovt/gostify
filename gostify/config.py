"""Общие параметры оформления и шаблоны распознавания входного текста."""

import re

from docx.shared import Cm, Pt

FONT_MAIN = "Times New Roman"
FONT_CODE = "Courier New"

MARGIN_LEFT = Cm(3.0)
MARGIN_RIGHT = Cm(1.0)
MARGIN_TOP = Cm(2.0)
MARGIN_BOTTOM = Cm(2.0)

BODY_FONT_SIZE = Pt(14)
BODY_FIRST_LINE = Cm(1.25)
H1_SIZE = Pt(18)
H2_SIZE = Pt(16)
H3_SIZE = Pt(14)
CAPTION_SIZE = Pt(12)
CODE_SIZE = Pt(10)

HEADING_STYLE_ID = {1: "Heading1", 2: "Heading2", 3: "Heading3"}
HEADING_RE = re.compile(r"^(#{1,3})\s+(.*)")
LISTING_START_RE = re.compile(r"^```")
FIGURE_CAPTION_RE = re.compile(r"^Рисунок\s+\d", re.IGNORECASE)
TABLE_CAPTION_RE = re.compile(r"^Таблица\s+\d", re.IGNORECASE)
LISTING_CAPTION_RE = re.compile(r"^Листинг\s+\d", re.IGNORECASE)
