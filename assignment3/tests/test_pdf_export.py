"""Deterministic tests for PowerPoint-to-PDF export fidelity and OpenXML Bidi run shaping."""

from __future__ import annotations

import pymupdf
from pptx import Presentation

from src.config import DELIVERABLES_DIR
from src.slide_kit_rtl import HEBREW_FONT, _add_bidi_runs, set_paragraph_rtl
from pptx.dml.color import RGBColor


def test_deliverable_pdf_exists_and_matches_pptx_slide_count() -> None:
    pptx_path = DELIVERABLES_DIR / "four_levels_presentation.pptx"
    pdf_path = DELIVERABLES_DIR / "four_levels_presentation.pdf"

    assert pptx_path.is_file(), f"Missing deliverable PPTX: {pptx_path}"
    assert pdf_path.is_file(), f"Missing deliverable PDF: {pdf_path}"
    assert pdf_path.stat().st_size > 50_000, "Deliverable PDF appears unexpectedly small"

    prs = Presentation(str(pptx_path))
    with pymupdf.open(str(pdf_path)) as doc:
        assert len(doc) == len(prs.slides), (
            f"PDF page count ({len(doc)}) must match PPTX slide count ({len(prs.slides)})"
        )
        assert 20 <= len(doc) <= 24

        all_pdf_text = "\n".join(page.get_text("text") for page in doc)
        # Verify core Hebrew presentation text and all 4 level APIs are present in the exported PDF
        for required_token in (
            "ארבע רמות ההפשטה",
            "ChatOpenAI",
            "course_lookup",
            "StateGraph",
            "create_agent",
            "create_deep_agent",
            "AI101",
            "DB201",
        ):
            assert required_token in all_pdf_text, (
                f"Expected token {required_token!r} missing from exported PDF text."
            )


def test_bidi_runs_emit_complex_script_font_and_language_tags() -> None:
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    tb = slide.shapes.add_textbox(0, 0, 1000000, 500000)
    para = tb.text_frame.paragraphs[0]
    set_paragraph_rtl(para, align="r")

    sample = "רמה 1: אבני בניין — ChatOpenAI, הודעות וכלים (AI101 / DB201)"
    _add_bidi_runs(para, sample, size=14.0, color=RGBColor(0x0F, 0x17, 0x2A), bold=False)

    # Exact text preservation (critical for title matching without invisible control chars)
    assert para.text == sample
    assert len(para.runs) >= 5

    langs = {run._r.rPr.get("lang") for run in para.runs}
    assert langs == {"he-IL", "en-US"}

    cs_tag = "{http://schemas.openxmlformats.org/drawingml/2006/main}cs"
    for run in para.runs:
        assert run.font.name == HEBREW_FONT
        cs_elems = run._r.rPr.findall(cs_tag)
        assert len(cs_elems) == 1
        assert cs_elems[0].get("typeface") == HEBREW_FONT
