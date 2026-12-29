"""Multi-slide Hebrew RTL and Python LTR presentation builder using python-pptx.

Attribution & License:
Adapted and substantially expanded from the single-slide helper pattern and
Navy/Teal palette inspiration in `4_langchain_langgraph/slide_kit.py` from
`ed-donner/agents@f940128bf4bd671159a85ff9cdecb18faebbe300` (MIT License,
Copyright 2025 Ed Donner). See ATTRIBUTION.md for full license text.

Key architectural expansion over upstream slide_kit.py:
- Upstream `build_slide(...)` creates a new Presentation() and overwrites the
  target file on every invocation.
- This module separates `add_slide(prs, slide_spec, index, total)` from
  `build_presentation(spec, output_path)`, creating ONE Presentation, rendering
  all slides across 9 distinct templates with proper OpenXML RTL/LTR attributes,
  writing speaker notes, saving once, and reopening the saved PPTX to verify
  file integrity, slide count, titles, and speaker notes.

All code and comments are in English.
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

from src.schema import DeckSpec, SlideSpec

# Slide canvas dimensions (16:9 widescreen, matching upstream slide_kit.py)
SLIDE_WIDTH_IN = 13.333
SLIDE_HEIGHT_IN = 7.5
MARGIN_X_IN = 0.45
CONTENT_WIDTH_IN = SLIDE_WIDTH_IN - (2 * MARGIN_X_IN)

# Palette (inspired by upstream Navy/Teal, adapted for high-contrast Hebrew educational slides)
NAVY = RGBColor(0x0A, 0x25, 0x40)
DEEP_NAVY = RGBColor(0x0F, 0x17, 0x2A)
TEAL = RGBColor(0x00, 0xA8, 0x96)
TEAL_BRIGHT = RGBColor(0x00, 0xC2, 0xA8)
TEAL_LIGHT = RGBColor(0xE6, 0xF7, 0xF5)
SLATE_BG = RGBColor(0xF8, 0xFA, 0xFC)
ROW_ALT_BG = RGBColor(0xF1, 0xF5, 0xF9)
CARD_BG = RGBColor(0xFF, 0xFF, 0xFF)
CARD_BORDER = RGBColor(0xCB, 0xD5, 0xE1)
TEXT_DARK = RGBColor(0x0F, 0x17, 0x2A)
TEXT_MUTED = RGBColor(0x47, 0x55, 0x69)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
MIST = RGBColor(0xB9, 0xC4, 0xD0)
CODE_TEXT = RGBColor(0xE2, 0xE8, 0xF0)
CODE_HEADER_BG = RGBColor(0x1E, 0x29, 0x3B)

GREEN_BG = RGBColor(0xEC, 0xFD, 0xF5)
GREEN_ACCENT = RGBColor(0x05, 0x96, 0x69)
BLUE_BG = RGBColor(0xEF, 0xF6, 0xFF)
BLUE_ACCENT = RGBColor(0x25, 0x63, 0xEB)
AMBER_BG = RGBColor(0xFF, 0xF7, 0xED)
AMBER_ACCENT = RGBColor(0xD9, 0x77, 0x06)

HEBREW_FONT = "Segoe UI"
CODE_FONT = "Consolas"

HEBREW_CHAR_RE = re.compile(r"[\u0590-\u05FF]")
# Split mixed Hebrew RTL strings into Hebrew (he-IL) and Latin/ASCII (en-US) OpenXML runs so
# PowerPoint shapes both scripts with Segoe UI (<a:latin> + <a:cs>) without word-boundary spacing
# collisions, reversed alphanumeric tokens, or bullets jumping past leading English identifiers.
_LTR_ATOM = r"(?:[@/]?[A-Za-z0-9_]+(?:['\"\[\]()@./:_=+-]+[A-Za-z0-9_]+)*[\]\)'\"]*)"
_LTR_BRACKETED = r"(?:\([A-Za-z0-9_@./:, +\-=]+\)|\[[A-Za-z0-9_@./:, +\-=]+\])"
LTR_SPAN_RE = re.compile(
    rf"({_LTR_BRACKETED}|{_LTR_ATOM}(?:(?:\s+|(?:\s*[/,:+=]\s*)){_LTR_ATOM})*)"
)
DOMAIN_OR_URL_RE = re.compile(r"^(?:https?://|[A-Za-z0-9.-]+\.[a-z]{2,}(?:/\S*)?)$")

# Display labels shown in Hebrew slide headers (presentation language is Hebrew)
LEVEL_BADGE_LABELS: dict[str, tuple[str, RGBColor]] = {
    "intro": ("פתיחה ומטרות", TEAL),
    "architecture": ("ארכיטקטורה כוללת", NAVY),
    "level_1_building_blocks": ("רמה 1 · אבני בניין", BLUE_ACCENT),
    "level_2_orchestration": ("רמה 2 · תזמור StateGraph", TEAL),
    "level_3_agent": ("רמה 3 · סוכן create_agent", RGBColor(0x6D, 0x28, 0xD9)),
    "level_4_deep_agent": ("רמה 4 · מסגרת עבודה Deep Agent", GREEN_ACCENT),
    "comparison": ("השוואה ובחירה", AMBER_ACCENT),
    "process": ("תהליך היצירה והבקרה", NAVY),
    "closing": ("סיכום ומקורות", TEAL),
}


def set_paragraph_rtl(para, align: str = "r") -> None:
    """Apply OpenXML RTL direction and alignment on a paragraph element."""
    pPr = para._p.get_or_add_pPr()
    pPr.set("rtl", "1")
    pPr.set("algn", align)
    if align == "r":
        para.alignment = PP_ALIGN.RIGHT
    elif align == "ctr":
        para.alignment = PP_ALIGN.CENTER
    elif align == "l":
        para.alignment = PP_ALIGN.LEFT


def set_paragraph_ltr(para, align: str = "l") -> None:
    """Apply OpenXML LTR direction and alignment on a paragraph element (used for Python code)."""
    pPr = para._p.get_or_add_pPr()
    pPr.set("rtl", "0")
    pPr.set("algn", align)
    if align == "l":
        para.alignment = PP_ALIGN.LEFT
    elif align == "ctr":
        para.alignment = PP_ALIGN.CENTER
    elif align == "r":
        para.alignment = PP_ALIGN.RIGHT


def set_table_rtl(table) -> None:
    """Enable native right-to-left column order on a PowerPoint OpenXML table."""
    tblPr = table._tbl.tblPr
    if tblPr is None:
        tblPr = OxmlElement("a:tblPr")
        table._tbl.insert(0, tblPr)
    tblPr.set("rtl", "1")


def _set_cell_margins(cell, left: float = 0.08, right: float = 0.08, top: float = 0.05, bottom: float = 0.05) -> None:
    cell.margin_left = Inches(left)
    cell.margin_right = Inches(right)
    cell.margin_top = Inches(top)
    cell.margin_bottom = Inches(bottom)
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE


def _add_rect(
    slide,
    name: str,
    left: float,
    top: float,
    width: float,
    height: float,
    fill_color: RGBColor,
    border_color: RGBColor | None = None,
    border_pt: float = 1.0,
    rounded: bool = False,
):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(
        shape_type, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    shape.name = name
    if rounded:
        shape.adjustments[0] = 0.08
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color is not None:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(border_pt)
    else:
        shape.line.fill.background()
    return shape


def _style_run_bidi(
    run,
    font_name: str,
    size: float,
    color: RGBColor,
    bold: bool,
    lang: str,
) -> None:
    """Apply both Latin and Complex Script (Hebrew) font declarations and language tag on a run."""
    run.font.name = font_name
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", lang)
    # Remove any existing <a:cs> before setting typeface so Complex Script shaping uses Segoe UI
    for existing_cs in rPr.findall("{http://schemas.openxmlformats.org/drawingml/2006/main}cs"):
        rPr.remove(existing_cs)
    cs = OxmlElement("a:cs")
    cs.set("typeface", font_name)
    rPr.append(cs)


def _add_bidi_runs(
    para,
    text: str,
    size: float,
    color: RGBColor,
    bold: bool = False,
    font_name: str = HEBREW_FONT,
) -> None:
    """Populate an RTL paragraph with language-tagged Hebrew (he-IL) and Latin/ASCII (en-US) runs."""
    if not text:
        run = para.add_run()
        run.text = ""
        _style_run_bidi(run, font_name, size, color, bold, "he-IL")
        return

    for part in LTR_SPAN_RE.split(text):
        if not part:
            continue
        run = para.add_run()
        run.text = part
        lang = "en-US" if LTR_SPAN_RE.fullmatch(part) else "he-IL"
        _style_run_bidi(run, font_name, size, color, bold, lang)


def _add_rtl_textbox(
    slide,
    name: str,
    left: float,
    top: float,
    width: float,
    height: float,
    lines: list[str],
    size: float,
    color: RGBColor,
    bold: bool = False,
    align: str = "r",
    line_spacing: float = 1.15,
    space_after_pt: float = 4.0,
    vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
    bullet_prefix: str = "",
):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    box.name = name
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = vertical_anchor
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.03)

    safe_lines = lines if lines else [""]
    for idx, line in enumerate(safe_lines):
        para = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        set_paragraph_rtl(para, align=align)
        para.line_spacing = line_spacing
        if idx < len(safe_lines) - 1:
            para.space_after = Pt(space_after_pt)
        full_text = f"{bullet_prefix}{line}" if bullet_prefix else line
        _add_bidi_runs(para, full_text, size=size, color=color, bold=bold)
    return box


def _add_ltr_code_textbox(
    slide,
    name: str,
    left: float,
    top: float,
    width: float,
    height: float,
    code_text: str,
    size: float = 10.5,
    color: RGBColor = CODE_TEXT,
    bold: bool = False,
    vertical_anchor: MSO_ANCHOR = MSO_ANCHOR.TOP,
):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    box.name = name
    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = vertical_anchor
    tf.margin_left = Inches(0.10)
    tf.margin_right = Inches(0.10)
    tf.margin_top = Inches(0.06)
    tf.margin_bottom = Inches(0.06)

    code_lines = code_text.splitlines() or [""]
    for idx, line in enumerate(code_lines):
        para = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        set_paragraph_ltr(para, align="l")
        para.line_spacing = 1.12
        run = para.add_run()
        # Preserve leading indentation visually with non-collapsing text
        run.text = line if line else " "
        run.font.name = CODE_FONT
        run.font.size = Pt(size)
        run.font.color.rgb = color
        run.font.bold = bold
    return box


def _apply_canvas_background(slide, color: RGBColor) -> None:
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = color


def _render_standard_chrome(slide, spec: SlideSpec, index: int, total: int, scenario_name: str) -> None:
    """Render consistent top header, level badge, divider line, and bottom footer."""
    _apply_canvas_background(slide, SLATE_BG)

    # Top accent bar
    _add_rect(slide, "chrome_top_bar", 0.0, 0.0, SLIDE_WIDTH_IN, 0.08, TEAL)

    # Right-aligned level badge pill
    badge_text, badge_color = LEVEL_BADGE_LABELS.get(spec.level_or_topic, ("תוכן קורס", NAVY))
    pill_w = 3.55
    pill_x = SLIDE_WIDTH_IN - MARGIN_X_IN - pill_w
    pill = _add_rect(slide, "header_badge_bg", pill_x, 0.18, pill_w, 0.32, badge_color, rounded=True)
    tf = pill.text_frame
    tf.word_wrap = False
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    para = tf.paragraphs[0]
    set_paragraph_rtl(para, align="ctr")
    _add_bidi_runs(para, badge_text, size=10.5, color=WHITE, bold=True)

    # Slide ID badge on the left edge of header
    _add_rtl_textbox(
        slide,
        "header_slide_id",
        MARGIN_X_IN,
        0.18,
        1.2,
        0.32,
        [spec.id],
        size=10.5,
        color=TEXT_MUTED,
        bold=True,
        align="l",
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )

    # Title (Hebrew RTL, >= 24pt)
    _add_rtl_textbox(
        slide,
        "header_title",
        MARGIN_X_IN,
        0.52,
        CONTENT_WIDTH_IN,
        0.50,
        [spec.title],
        size=24.0,
        color=NAVY,
        bold=True,
        align="r",
        line_spacing=1.05,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )

    # Subtitle (Hebrew RTL)
    if spec.subtitle:
        _add_rtl_textbox(
            slide,
            "header_subtitle",
            MARGIN_X_IN,
            1.02,
            CONTENT_WIDTH_IN,
            0.34,
            [spec.subtitle],
            size=13.0,
            color=TEXT_MUTED,
            bold=False,
            align="r",
            line_spacing=1.05,
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        )

    # Subtle separator line
    _add_rect(slide, "chrome_header_rule", MARGIN_X_IN, 1.40, CONTENT_WIDTH_IN, 0.02, CARD_BORDER)

    # Footer separator & metadata
    _add_rect(slide, "chrome_footer_rule", MARGIN_X_IN, 6.96, CONTENT_WIDTH_IN, 0.015, CARD_BORDER)
    sources_str = ", ".join(spec.source_ids)
    _add_rtl_textbox(
        slide,
        "footer_sources",
        3.2,
        7.02,
        9.68,
        0.34,
        [f"מקורות: [{sources_str}]  |  {scenario_name}"],
        size=9.5,
        color=TEXT_MUTED,
        align="r",
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    _add_rtl_textbox(
        slide,
        "footer_page_num",
        MARGIN_X_IN,
        7.02,
        2.5,
        0.34,
        [f"{index} / {total}"],
        size=9.5,
        color=TEXT_MUTED,
        bold=True,
        align="l",
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )


def _render_cover_slide(slide, spec: SlideSpec, deck: DeckSpec, index: int, total: int) -> None:
    _apply_canvas_background(slide, NAVY)

    # Vertical teal accent stripe on the right side (RTL cover design)
    _add_rect(slide, "cover_right_accent", SLIDE_WIDTH_IN - 0.28, 0.0, 0.28, SLIDE_HEIGHT_IN, TEAL_BRIGHT)

    # Top course tag
    _add_rtl_textbox(
        slide,
        "cover_tag",
        MARGIN_X_IN,
        0.65,
        12.1,
        0.45,
        ["ארכיטקטורת סוכני AI  ·  LangChain · LangGraph · Deep Agents"],
        size=13.5,
        color=TEAL_BRIGHT,
        bold=True,
        align="r",
    )

    # Hero title
    _add_rtl_textbox(
        slide,
        "content_cover_title",
        MARGIN_X_IN,
        1.45,
        12.1,
        1.45,
        [spec.title],
        size=34.0,
        color=WHITE,
        bold=True,
        align="r",
        line_spacing=1.15,
    )

    # Teal underline bar on right
    _add_rect(slide, "cover_rule", SLIDE_WIDTH_IN - 0.78 - 2.6, 3.05, 2.6, 0.06, TEAL_BRIGHT)

    # Hero subtitle
    subtitle_text = spec.subtitle or deck.deck_subtitle
    _add_rtl_textbox(
        slide,
        "content_cover_subtitle",
        MARGIN_X_IN,
        3.35,
        12.1,
        0.95,
        [subtitle_text],
        size=16.5,
        color=MIST,
        align="r",
        line_spacing=1.25,
    )

    # Bottom scenario + bullets card
    banner_lines = spec.bullets[:3] if spec.bullets else [f"תרחיש מלווה: {deck.scenario_name}"]
    _add_rect(slide, "cover_panel_bg", MARGIN_X_IN, 4.70, 12.1, 1.85, DEEP_NAVY, border_color=TEAL, border_pt=1.2, rounded=True)
    _add_rtl_textbox(
        slide,
        "content_cover_highlights",
        MARGIN_X_IN + 0.25,
        4.85,
        11.6,
        1.55,
        banner_lines,
        size=14.0,
        color=WHITE,
        align="r",
        line_spacing=1.3,
        space_after_pt=6.0,
        bullet_prefix="▪  ",
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )

    # Cover footer (split left page number + right RTL scenario/sources matching slides 2..N)
    sources_str = ", ".join(spec.source_ids)
    _add_rtl_textbox(
        slide,
        "footer_cover_meta",
        2.95,
        6.88,
        9.60,
        0.38,
        [f"תרחיש מלווה: {deck.scenario_name}  |  מקורות: [{sources_str}]"],
        size=10.0,
        color=MIST,
        align="r",
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )
    _add_rtl_textbox(
        slide,
        "footer_page_num",
        MARGIN_X_IN,
        6.88,
        2.3,
        0.38,
        [f"{index} / {total}"],
        size=10.0,
        color=MIST,
        bold=True,
        align="l",
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )


def _render_explanation_slide(slide, spec: SlideSpec) -> None:
    top_y = 1.58
    avail_h = 5.20

    if spec.cards:
        cards = spec.cards[:4]
        has_bottom_bullets = bool(spec.bullets)
        cards_h = 3.70 if has_bottom_bullets else avail_h
        n = len(cards)
        accent_cycle = [TEAL, BLUE_ACCENT, NAVY, GREEN_ACCENT]

        if n <= 3:
            gap = 0.25
            card_w = (CONTENT_WIDTH_IN - gap * (n - 1)) / n
            # Place cards right-to-left so card 0 appears on the right for Hebrew readers
            for idx, card in enumerate(cards):
                x = SLIDE_WIDTH_IN - MARGIN_X_IN - card_w - idx * (card_w + gap)
                _draw_info_card(
                    slide,
                    f"content_card_{idx}",
                    x,
                    top_y,
                    card_w,
                    cards_h,
                    card.heading,
                    card.body,
                    accent_cycle[idx % len(accent_cycle)],
                    badge=card.badge,
                )
        else:
            # 2x2 grid placed right-to-left, top-to-bottom
            gap_x = 0.25
            gap_y = 0.22
            card_w = (CONTENT_WIDTH_IN - gap_x) / 2
            card_h = (cards_h - gap_y) / 2
            for idx, card in enumerate(cards):
                row = idx // 2
                col = idx % 2
                x = SLIDE_WIDTH_IN - MARGIN_X_IN - card_w - col * (card_w + gap_x)
                y = top_y + row * (card_h + gap_y)
                _draw_info_card(
                    slide,
                    f"content_card_{idx}",
                    x,
                    y,
                    card_w,
                    card_h,
                    card.heading,
                    card.body,
                    accent_cycle[idx % len(accent_cycle)],
                    badge=card.badge,
                )

        if has_bottom_bullets:
            strip_y = top_y + cards_h + 0.18
            strip_h = avail_h - cards_h - 0.18
            _add_rect(
                slide,
                "content_takeaway_bg",
                MARGIN_X_IN,
                strip_y,
                CONTENT_WIDTH_IN,
                strip_h,
                TEAL_LIGHT,
                border_color=TEAL,
                border_pt=1.0,
                rounded=True,
            )
            _add_rtl_textbox(
                slide,
                "content_takeaway_text",
                MARGIN_X_IN + 0.20,
                strip_y + 0.08,
                CONTENT_WIDTH_IN - 0.40,
                strip_h - 0.16,
                spec.bullets[:3],
                size=12.5,
                color=NAVY,
                bold=False,
                align="r",
                line_spacing=1.18,
                space_after_pt=4.0,
                bullet_prefix="▪  ",
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            )
    else:
        # Clean RTL structured list with right-side teal markers (RTL mirror of upstream slide_kit.py)
        bullets = spec.bullets[:5]
        count = max(1, len(bullets))
        row_gap = 0.18
        row_h = min(1.05, (avail_h - row_gap * (count - 1)) / count)
        for idx, text in enumerate(bullets):
            y = top_y + idx * (row_h + row_gap)
            _add_rect(
                slide,
                f"content_bullet_card_{idx}",
                MARGIN_X_IN,
                y,
                CONTENT_WIDTH_IN,
                row_h,
                CARD_BG,
                border_color=CARD_BORDER,
                border_pt=1.0,
                rounded=True,
            )
            _add_rect(
                slide,
                f"content_bullet_marker_{idx}",
                SLIDE_WIDTH_IN - MARGIN_X_IN - 0.22,
                y + 0.14,
                0.10,
                row_h - 0.28,
                TEAL,
            )
            _add_rtl_textbox(
                slide,
                f"content_bullet_text_{idx}",
                MARGIN_X_IN + 0.20,
                y + 0.06,
                CONTENT_WIDTH_IN - 0.56,
                row_h - 0.12,
                [text],
                size=14.0,
                color=TEXT_DARK,
                align="r",
                line_spacing=1.18,
                vertical_anchor=MSO_ANCHOR.MIDDLE,
            )


def _draw_info_card(
    slide,
    name_prefix: str,
    left: float,
    top: float,
    width: float,
    height: float,
    heading: str,
    body: list[str],
    accent: RGBColor,
    badge: str | None = None,
) -> None:
    _add_rect(slide, f"{name_prefix}_bg", left, top, width, height, CARD_BG, border_color=CARD_BORDER, border_pt=1.0, rounded=True)
    _add_rect(slide, f"{name_prefix}_accent", left + 0.12, top, width - 0.24, 0.07, accent)

    heading_top = top + 0.14
    if badge:
        _add_rtl_textbox(
            slide,
            f"{name_prefix}_badge",
            left + 0.16,
            heading_top,
            width - 0.32,
            0.28,
            [badge],
            size=10.5,
            color=accent,
            bold=True,
            align="r",
        )
        heading_top += 0.28

    _add_rtl_textbox(
        slide,
        f"{name_prefix}_title",
        left + 0.16,
        heading_top,
        width - 0.32,
        0.42,
        [heading],
        size=14.5,
        color=NAVY,
        bold=True,
        align="r",
        line_spacing=1.08,
    )

    body_top = heading_top + 0.44
    body_h = max(0.5, (top + height) - body_top - 0.12)
    font_size = 12.5 if height >= 2.2 else 12.0
    _add_rtl_textbox(
        slide,
        f"{name_prefix}_body",
        left + 0.16,
        body_top,
        width - 0.32,
        body_h,
        body[:4],
        size=font_size,
        color=TEXT_DARK,
        align="r",
        line_spacing=1.18,
        space_after_pt=5.0,
        bullet_prefix="•  ",
    )


def _render_architecture_slide(slide, spec: SlideSpec) -> None:
    diagram = spec.diagram_block
    assert diagram is not None
    nodes = diagram.nodes[:6]
    top_y = 1.56
    callout_h = 0.68 if diagram.callout else 0.0
    stack_h = 5.20 - (callout_h + 0.16 if callout_h else 0.0)

    # Left vertical trade-off axis panel
    axis_w = 2.15
    axis_x = MARGIN_X_IN
    _add_rect(slide, "content_axis_bg", axis_x, top_y, axis_w, stack_h, BLUE_BG, border_color=BLUE_ACCENT, border_pt=1.0, rounded=True)
    _add_rtl_textbox(
        slide,
        "content_axis_top",
        axis_x + 0.12,
        top_y + 0.18,
        axis_w - 0.24,
        0.85,
        ["אוטומציה גבוהה יותר", "תשתית מובנית מוכנה"],
        size=12.0,
        color=NAVY,
        bold=True,
        align="ctr",
    )
    _add_rect(slide, "content_axis_line", axis_x + axis_w / 2 - 0.03, top_y + 1.15, 0.06, stack_h - 2.30, BLUE_ACCENT)
    _add_rtl_textbox(
        slide,
        "content_axis_bottom",
        axis_x + 0.12,
        top_y + stack_h - 1.05,
        axis_w - 0.24,
        0.90,
        ["שליטה מפורשת יותר", "פחות הסתרה ו־overhead"],
        size=12.0,
        color=NAVY,
        bold=True,
        align="ctr",
    )

    # Right stacked architecture layers
    layers_x = axis_x + axis_w + 0.28
    layers_w = CONTENT_WIDTH_IN - axis_w - 0.28
    gap = 0.14
    n = len(nodes)
    layer_h = (stack_h - gap * (n - 1)) / n
    layer_colors = [GREEN_ACCENT, RGBColor(0x6D, 0x28, 0xD9), TEAL, BLUE_ACCENT, NAVY, AMBER_ACCENT]

    for idx, node in enumerate(nodes):
        y = top_y + idx * (layer_h + gap)
        color = layer_colors[idx % len(layer_colors)]
        _add_rect(slide, f"content_layer_{idx}_bg", layers_x, y, layers_w, layer_h, CARD_BG, border_color=color, border_pt=1.5, rounded=True)
        _add_rect(slide, f"content_layer_{idx}_stripe", layers_x + layers_w - 0.18, y + 0.08, 0.10, layer_h - 0.16, color)

        if node.api:
            # Left API pill inside the layer
            api_w = 2.55
            pill = _add_rect(
                slide,
                f"content_layer_{idx}_api_bg",
                layers_x + 0.16,
                y + (layer_h - 0.42) / 2,
                api_w,
                0.42,
                DEEP_NAVY,
                rounded=True,
            )
            tf = pill.text_frame
            tf.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = tf.paragraphs[0]
            set_paragraph_ltr(p, align="ctr")
            r = p.add_run()
            r.text = node.api
            r.font.name = CODE_FONT
            r.font.size = Pt(11.0)
            r.font.bold = True
            r.font.color.rgb = TEAL_BRIGHT
            text_left = layers_x + api_w + 0.30
            text_w = layers_w - api_w - 0.62
        else:
            text_left = layers_x + 0.20
            text_w = layers_w - 0.52

        _add_rtl_textbox(
            slide,
            f"content_layer_{idx}_label",
            text_left,
            y + 0.08,
            text_w,
            0.38,
            [node.label],
            size=14.5,
            color=NAVY,
            bold=True,
            align="r",
        )
        _add_rtl_textbox(
            slide,
            f"content_layer_{idx}_detail",
            text_left,
            y + 0.46,
            text_w,
            max(0.35, layer_h - 0.54),
            [node.detail],
            size=12.5,
            color=TEXT_DARK,
            align="r",
        )

    if diagram.callout:
        cy = top_y + stack_h + 0.16
        _add_rect(slide, "content_arch_callout_bg", MARGIN_X_IN, cy, CONTENT_WIDTH_IN, callout_h, TEAL_LIGHT, border_color=TEAL, border_pt=1.2, rounded=True)
        _add_rtl_textbox(
            slide,
            "content_arch_callout_text",
            MARGIN_X_IN + 0.20,
            cy + 0.08,
            CONTENT_WIDTH_IN - 0.40,
            callout_h - 0.16,
            [diagram.callout],
            size=13.0,
            color=NAVY,
            bold=True,
            align="r",
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        )


def _render_code_example_slide(slide, spec: SlideSpec) -> None:
    cb = spec.code_block
    assert cb is not None

    top_y = 1.56
    avail_h = 5.24
    gutter = 0.28
    left_w = 7.45
    right_w = CONTENT_WIDTH_IN - left_w - gutter
    left_x = MARGIN_X_IN
    right_x = left_x + left_w + gutter

    # --- LEFT COLUMN: Dark LTR Python code panel + Sample Input card ---
    input_h = 0.86
    code_panel_h = avail_h - input_h - 0.16

    # Code panel header bar (concise prefix + dynamic height so long dependencies never clip)
    header_text = f"PYTHON | {cb.depends_on}"
    header_h = 0.56 if len(header_text) > 82 else 0.40
    _add_rect(slide, "code_header_bg", left_x, top_y, left_w, header_h, CODE_HEADER_BG)
    _add_ltr_code_textbox(
        slide,
        "code_header_label",
        left_x + 0.08,
        top_y + 0.02,
        left_w - 0.16,
        header_h - 0.04,
        header_text,
        size=10.0,
        color=TEAL_BRIGHT,
        bold=True,
        vertical_anchor=MSO_ANCHOR.MIDDLE,
    )

    # Dark code body box
    code_body_y = top_y + header_h
    code_body_h = code_panel_h - header_h
    _add_rect(slide, "code_body_bg", left_x, code_body_y, left_w, code_body_h, DEEP_NAVY, border_color=CODE_HEADER_BG, border_pt=1.0)

    line_count = len(cb.code.splitlines())
    code_font_pt = 10.5 if line_count <= 13 else 10.0
    _add_ltr_code_textbox(
        slide,
        "code_body_text",
        left_x + 0.06,
        code_body_y + 0.04,
        left_w - 0.12,
        code_body_h - 0.08,
        cb.code,
        size=code_font_pt,
        color=CODE_TEXT,
    )

    # Sample Input card below code panel (LTR)
    input_y = top_y + code_panel_h + 0.16
    _add_rect(slide, "code_input_bg", left_x, input_y, left_w, input_h, CARD_BG, border_color=NAVY, border_pt=1.0, rounded=True)
    _add_rtl_textbox(
        slide,
        "code_input_title",
        left_x + left_w - 2.1,
        input_y + 0.04,
        1.95,
        0.30,
        ["קלט הדוגמה"],
        size=11.0,
        color=NAVY,
        bold=True,
        align="r",
    )
    _add_ltr_code_textbox(
        slide,
        "code_input_text",
        left_x + 0.08,
        input_y + 0.32,
        left_w - 0.16,
        input_h - 0.36,
        cb.sample_input,
        size=10.5,
        color=TEXT_DARK,
    )

    # --- RIGHT COLUMN: Output Provenance card + Hebrew RTL Explanation card ---
    is_measured = cb.output_type == "measured_local"
    out_bg = GREEN_BG if is_measured else BLUE_BG
    out_accent = GREEN_ACCENT if is_measured else BLUE_ACCENT
    out_badge = "פלט שנמדד בריצה מקומית (measured_local)" if is_measured else "פלט המחשה של מודל (illustrative_llm)"

    out_h = 1.95
    _add_rect(slide, "content_output_bg", right_x, top_y, right_w, out_h, out_bg, border_color=out_accent, border_pt=1.3, rounded=True)
    _add_rect(slide, "content_output_bar", right_x + 0.10, top_y, right_w - 0.20, 0.07, out_accent)
    _add_rtl_textbox(
        slide,
        "content_output_badge",
        right_x + 0.14,
        top_y + 0.12,
        right_w - 0.28,
        0.34,
        [out_badge],
        size=11.5,
        color=out_accent,
        bold=True,
        align="r",
    )
    if HEBREW_CHAR_RE.search(cb.expected_output):
        _add_rtl_textbox(
            slide,
            "content_expected_output",
            right_x + 0.14,
            top_y + 0.50,
            right_w - 0.28,
            out_h - 0.58,
            [cb.expected_output],
            size=12.0,
            color=TEXT_DARK,
            align="r",
            line_spacing=1.22,
        )
    else:
        _add_ltr_code_textbox(
            slide,
            "code_expected_output",
            right_x + 0.10,
            top_y + 0.48,
            right_w - 0.20,
            out_h - 0.56,
            cb.expected_output,
            size=10.5,
            color=TEXT_DARK,
        )

    # Explanation bullets card (Hebrew RTL)
    exp_y = top_y + out_h + 0.18
    exp_h = avail_h - out_h - 0.18
    points = cb.explanation_points or spec.bullets or ["הדוגמה ממחישה את השימוש ב־API של רמה זו על קטלוג הקורסים."]
    _draw_info_card(
        slide,
        "content_code_notes",
        right_x,
        exp_y,
        right_w,
        exp_h,
        "מה חשוב להבין בקוד",
        points[:4],
        NAVY,
    )


def _render_outcome_limitation_slide(slide, spec: SlideSpec) -> None:
    ob = spec.outcome_block
    assert ob is not None

    top_y = 1.56
    # Top full-width Expected Result banner
    banner_h = 0.96
    _add_rect(slide, "content_result_bg", MARGIN_X_IN, top_y, CONTENT_WIDTH_IN, banner_h, NAVY, rounded=True)
    _add_rtl_textbox(
        slide,
        "content_result_label",
        MARGIN_X_IN + 0.22,
        top_y + 0.08,
        CONTENT_WIDTH_IN - 0.44,
        0.30,
        ["תוצאה צפויה"],
        size=12.0,
        color=TEAL_BRIGHT,
        bold=True,
        align="r",
    )
    _add_rtl_textbox(
        slide,
        "content_result_text",
        MARGIN_X_IN + 0.22,
        top_y + 0.36,
        CONTENT_WIDTH_IN - 0.44,
        0.54,
        [ob.expected_result],
        size=13.0,
        color=WHITE,
        align="r",
        line_spacing=1.15,
    )

    # 2x2 executive grid below banner
    grid_top = top_y + banner_h + 0.20
    grid_h = 5.24 - banner_h - 0.20
    gap_x = 0.26
    gap_y = 0.20
    card_w = (CONTENT_WIDTH_IN - gap_x) / 2
    card_h = (grid_h - gap_y) / 2

    quadrants = [
        ("content_saved", "מה נחסך ברמה זו", ob.what_is_saved, GREEN_BG, GREEN_ACCENT, 0, 0),
        ("content_dev_duty", "מה נשאר באחריות המפתח", ob.developer_responsibility, BLUE_BG, BLUE_ACCENT, 0, 1),
        ("content_limitation", "מגבלה וסיכון מרכזי", ob.limitation, AMBER_BG, AMBER_ACCENT, 1, 0),
        ("content_use_case", "מקרה שימוש מתאים", ob.best_use_case, TEAL_LIGHT, TEAL, 1, 1),
    ]
    for name, heading, text, bg, accent, row, col in quadrants:
        # col=0 placed on the RIGHT (RTL primary reading side), col=1 on the LEFT
        x = SLIDE_WIDTH_IN - MARGIN_X_IN - card_w - col * (card_w + gap_x)
        y = grid_top + row * (card_h + gap_y)
        _add_rect(slide, f"{name}_bg", x, y, card_w, card_h, bg, border_color=accent, border_pt=1.2, rounded=True)
        _add_rect(slide, f"{name}_bar", x + 0.14, y, card_w - 0.28, 0.07, accent)
        _add_rtl_textbox(
            slide,
            f"{name}_title",
            x + 0.18,
            y + 0.16,
            card_w - 0.36,
            0.38,
            [heading],
            size=14.0,
            color=NAVY,
            bold=True,
            align="r",
        )
        _add_rtl_textbox(
            slide,
            f"{name}_body",
            x + 0.18,
            y + 0.56,
            card_w - 0.36,
            card_h - 0.68,
            [text],
            size=13.0,
            color=TEXT_DARK,
            align="r",
            line_spacing=1.22,
        )


def _render_table_slide(slide, spec: SlideSpec, is_sources: bool = False) -> None:
    tb = spec.table_block
    assert tb is not None

    top_y = 1.56
    bottom_note = spec.bullets[0] if spec.bullets else ""
    note_h = 0.52 if bottom_note else 0.0
    table_h = 5.20 - (note_h + 0.16 if note_h else 0.0)

    n_rows = 1 + len(tb.rows)
    n_cols = len(tb.headers)

    table_shape = slide.shapes.add_table(
        n_rows, n_cols, Inches(MARGIN_X_IN), Inches(top_y), Inches(CONTENT_WIDTH_IN), Inches(table_h)
    )
    table_shape.name = "content_table"
    table = table_shape.table
    set_table_rtl(table)

    # Distribute column widths sensibly
    if is_sources and n_cols == 4:
        col_ratios = [0.09, 0.35, 0.18, 0.38]
    elif is_sources and n_cols == 3:
        col_ratios = [0.10, 0.45, 0.45]
    elif not is_sources and n_cols == 5:
        col_ratios = [0.14, 0.18, 0.22, 0.24, 0.22]
    else:
        col_ratios = [1.0 / n_cols] * n_cols

    for col_idx, ratio in enumerate(col_ratios):
        table.columns[col_idx].width = Inches(CONTENT_WIDTH_IN * ratio)

    header_size = 11.5 if is_sources else 12.5
    if is_sources and len(tb.rows) >= 10:
        body_size = 10.0
    elif is_sources:
        body_size = 10.5
    else:
        body_size = 12.0

    # Header row
    for col_idx, header_text in enumerate(tb.headers):
        cell = table.cell(0, col_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        _set_cell_margins(cell, left=0.07, right=0.07, top=0.04, bottom=0.04)
        para = cell.text_frame.paragraphs[0]
        set_paragraph_rtl(para, align="r")
        _add_bidi_runs(para, header_text, size=header_size, color=WHITE, bold=True)

    # Data rows
    for row_idx, row_vals in enumerate(tb.rows, start=1):
        bg = CARD_BG if row_idx % 2 == 1 else ROW_ALT_BG
        for col_idx, val in enumerate(row_vals):
            cell = table.cell(row_idx, col_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            _set_cell_margins(cell, left=0.07, right=0.07, top=0.03, bottom=0.03)
            para = cell.text_frame.paragraphs[0]
            is_url_or_domain = bool(DOMAIN_OR_URL_RE.match(val.strip()))
            if is_url_or_domain:
                set_paragraph_ltr(para, align="l")
                run = para.add_run()
                run.text = val
                run.font.name = CODE_FONT
                run.font.size = Pt(max(9.5, body_size - 0.5))
                run.font.bold = col_idx == 0
                run.font.color.rgb = NAVY if col_idx == 0 else TEXT_DARK
            else:
                set_paragraph_rtl(para, align="r")
                _add_bidi_runs(
                    para,
                    val,
                    size=body_size,
                    color=NAVY if col_idx == 0 else TEXT_DARK,
                    bold=(col_idx == 0),
                )

    if bottom_note:
        ny = top_y + table_h + 0.14
        _add_rect(slide, "content_table_note_bg", MARGIN_X_IN, ny, CONTENT_WIDTH_IN, note_h, TEAL_LIGHT, border_color=TEAL, border_pt=1.0, rounded=True)
        _add_rtl_textbox(
            slide,
            "content_table_note_text",
            MARGIN_X_IN + 0.18,
            ny + 0.05,
            CONTENT_WIDTH_IN - 0.36,
            note_h - 0.10,
            [bottom_note],
            size=11.5,
            color=NAVY,
            bold=True,
            align="r",
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        )


def _render_process_diagram_slide(slide, spec: SlideSpec) -> None:
    diagram = spec.diagram_block
    assert diagram is not None
    nodes = diagram.nodes[:6]
    top_y = 1.72
    callout_h = 0.85 if diagram.callout else 0.0
    card_h = 3.70 if callout_h else 4.65

    n = len(nodes)
    arrow_w = 0.28
    gap = 0.10
    total_connectors = (n - 1) * (arrow_w + 2 * gap)
    node_w = (CONTENT_WIDTH_IN - total_connectors) / n
    step_colors = [NAVY, TEAL, BLUE_ACCENT, RGBColor(0x6D, 0x28, 0xD9), GREEN_ACCENT, AMBER_ACCENT]

    # Render steps right-to-left (Step 1 on the right -> Step N on the left) for natural Hebrew flow
    for idx, node in enumerate(nodes):
        x = SLIDE_WIDTH_IN - MARGIN_X_IN - node_w - idx * (node_w + arrow_w + 2 * gap)
        accent = step_colors[idx % len(step_colors)]

        _add_rect(slide, f"content_step_{idx}_bg", x, top_y, node_w, card_h, CARD_BG, border_color=accent, border_pt=1.4, rounded=True)
        _add_rect(slide, f"content_step_{idx}_header", x, top_y, node_w, 0.44, accent)
        _add_rtl_textbox(
            slide,
            f"content_step_{idx}_num",
            x + 0.06,
            top_y + 0.04,
            node_w - 0.12,
            0.36,
            [f"שלב {idx + 1}"],
            size=12.0,
            color=WHITE,
            bold=True,
            align="ctr",
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        )
        _add_rtl_textbox(
            slide,
            f"content_step_{idx}_label",
            x + 0.10,
            top_y + 0.54,
            node_w - 0.20,
            0.66,
            [node.label],
            size=13.5,
            color=NAVY,
            bold=True,
            align="r",
            line_spacing=1.1,
        )
        if node.api:
            if HEBREW_CHAR_RE.search(node.api):
                _add_rtl_textbox(
                    slide,
                    f"content_step_{idx}_api",
                    x + 0.10,
                    top_y + 1.24,
                    node_w - 0.20,
                    0.40,
                    [node.api],
                    size=11.5,
                    color=accent,
                    bold=True,
                    align="r",
                    vertical_anchor=MSO_ANCHOR.MIDDLE,
                )
            else:
                _add_ltr_code_textbox(
                    slide,
                    f"code_step_{idx}_api",
                    x + 0.08,
                    top_y + 1.24,
                    node_w - 0.16,
                    0.42,
                    node.api,
                    size=10.0,
                    color=accent,
                    bold=True,
                )
            detail_top = top_y + 1.70
        else:
            detail_top = top_y + 1.26

        _add_rtl_textbox(
            slide,
            f"content_step_{idx}_detail",
            x + 0.10,
            detail_top,
            node_w - 0.20,
            (top_y + card_h) - detail_top - 0.12,
            [node.detail],
            size=12.0,
            color=TEXT_DARK,
            align="r",
            line_spacing=1.18,
        )

        # Leftward arrow pointing to the next step
        if idx < n - 1:
            arrow_x = x - gap - arrow_w
            arrow_y = top_y + card_h / 2 - 0.18
            arrow = slide.shapes.add_shape(
                MSO_SHAPE.LEFT_ARROW, Inches(arrow_x), Inches(arrow_y), Inches(arrow_w), Inches(0.36)
            )
            arrow.name = f"chrome_step_arrow_{idx}"
            arrow.fill.solid()
            arrow.fill.fore_color.rgb = TEAL
            arrow.line.fill.background()

    if diagram.callout:
        cy = top_y + card_h + 0.28
        _add_rect(slide, "content_proc_callout_bg", MARGIN_X_IN, cy, CONTENT_WIDTH_IN, callout_h, AMBER_BG, border_color=AMBER_ACCENT, border_pt=1.2, rounded=True)
        _add_rtl_textbox(
            slide,
            "content_proc_callout_text",
            MARGIN_X_IN + 0.20,
            cy + 0.08,
            CONTENT_WIDTH_IN - 0.40,
            callout_h - 0.16,
            [diagram.callout],
            size=13.0,
            color=NAVY,
            bold=True,
            align="r",
            vertical_anchor=MSO_ANCHOR.MIDDLE,
        )


def _render_summary_slide(slide, spec: SlideSpec) -> None:
    # Reuse the structured card or RTL bullet grid with an executive closing emphasis
    _render_explanation_slide(slide, spec)


def add_slide(prs: Presentation, spec: SlideSpec, deck: DeckSpec, index: int, total: int) -> None:
    """Append one rendered slide and its speaker notes to an existing Presentation."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # Blank layout

    if spec.slide_type == "cover":
        _render_cover_slide(slide, spec, deck, index, total)
    else:
        _render_standard_chrome(slide, spec, index, total, deck.scenario_name)
        if spec.slide_type == "explanation":
            _render_explanation_slide(slide, spec)
        elif spec.slide_type == "architecture":
            _render_architecture_slide(slide, spec)
        elif spec.slide_type == "code_example":
            _render_code_example_slide(slide, spec)
        elif spec.slide_type == "outcome_limitation":
            _render_outcome_limitation_slide(slide, spec)
        elif spec.slide_type == "comparison_table":
            _render_table_slide(slide, spec, is_sources=False)
        elif spec.slide_type == "process_diagram":
            _render_process_diagram_slide(slide, spec)
        elif spec.slide_type == "summary":
            _render_summary_slide(slide, spec)
        elif spec.slide_type == "sources":
            _render_table_slide(slide, spec, is_sources=True)
        else:
            raise ValueError(f"Unsupported slide_type: {spec.slide_type}")

    # Always write speaker notes into the PowerPoint notes slide
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = spec.speaker_notes.strip()


def _extract_slide_all_text(slide) -> str:
    parts: list[str] = []
    for shape in slide.shapes:
        if shape.has_text_frame:
            parts.append(shape.text_frame.text)
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    parts.append(cell.text_frame.text)
    return "\n".join(parts)


def verify_saved_presentation(output_path: Path, spec: DeckSpec) -> dict[str, Any]:
    """Reopen a saved PPTX file and verify existence, slide count, titles, and speaker notes."""
    if not output_path.is_file():
        return {
            "reopen_verified": False,
            "error": f"Output PPTX does not exist: {output_path}",
            "slide_count": 0,
            "titles_verified": False,
            "notes_verified": False,
        }

    reopened = Presentation(str(output_path))
    actual_count = len(reopened.slides)
    expected_count = len(spec.slides)
    count_ok = actual_count == expected_count

    missing_titles: list[str] = []
    missing_notes: list[str] = []

    for idx, expected_slide in enumerate(spec.slides):
        if idx >= actual_count:
            break
        actual_slide = reopened.slides[idx]
        slide_text = _extract_slide_all_text(actual_slide)
        if expected_slide.title.strip() not in slide_text:
            missing_titles.append(expected_slide.id)

        actual_notes = actual_slide.notes_slide.notes_text_frame.text.strip()
        if expected_slide.speaker_notes.strip() != actual_notes:
            missing_notes.append(expected_slide.id)

    titles_ok = len(missing_titles) == 0 and count_ok
    notes_ok = len(missing_notes) == 0 and count_ok

    return {
        "reopen_verified": bool(count_ok and titles_ok and notes_ok),
        "file_size_bytes": output_path.stat().st_size,
        "slide_count": actual_count,
        "expected_slide_count": expected_count,
        "titles_verified": titles_ok,
        "notes_verified": notes_ok,
        "missing_titles": missing_titles,
        "missing_notes": missing_notes,
    }


def build_presentation(spec: DeckSpec, output_path: Path) -> dict[str, Any]:
    """Create ONE Presentation, render all slides from spec, save once, and reopen for verification."""
    output_path.parent.mkdir(parents=True, exist_ok=True)

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_WIDTH_IN)
    prs.slide_height = Inches(SLIDE_HEIGHT_IN)

    total = len(spec.slides)
    for idx, slide_spec in enumerate(spec.slides, start=1):
        add_slide(prs, slide_spec, spec, index=idx, total=total)

    prs.save(str(output_path))
    return verify_saved_presentation(output_path, spec)
