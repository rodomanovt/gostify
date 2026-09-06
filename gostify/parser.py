"""Распознавание markdown-подобной разметки входного документа."""

import re

from .config import (FIGURE_CAPTION_RE, HEADING_RE, LISTING_CAPTION_RE,
                     LISTING_START_RE, TABLE_CAPTION_RE)


def classify(text):
    match = HEADING_RE.match(text)
    if match:
        return "heading", min(len(match.group(1)), 3), match.group(2).strip()
    if LISTING_START_RE.match(text):
        return "listing_fence", None, text
    if FIGURE_CAPTION_RE.match(text):
        return "caption_figure", None, text
    if TABLE_CAPTION_RE.match(text):
        return "caption_table", None, text
    if LISTING_CAPTION_RE.match(text):
        return "caption_listing", None, text
    return "body", None, text


def section_number(text, fallback, seen):
    match = re.search(r"\b(\d+)\b", text)
    if match:
        return int(match.group(1))
    return fallback + 1 if seen else 1
