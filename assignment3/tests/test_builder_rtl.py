"""Unit tests for the multi-slide Hebrew RTL / Python LTR presentation builder and build_deck tool."""

from __future__ import annotations

import json
from pathlib import Path

from pptx import Presentation

from src.slide_kit_rtl import CODE_FONT, HEBREW_FONT
from src.tools import make_build_deck_tool


def _sample_nine_template_spec() -> dict:
    """Build a valid 9-slide spec exercising every supported slide_type template."""
    note = (
        "הערת מרצה מפורטת לבדיקת תבנית השקופית, כתיבה תקינה של הערות בקובץ ה־PPTX, "
        "והסבר ברור על הקשר בין שכבות ההפשטה בתרחיש עוזר הקורס."
    )
    return {
        "deck_title": "ארבע רמות ההפשטה בבניית סוכני AI",
        "deck_subtitle": "מ־ChatOpenAI ו־StateGraph ועד create_agent ו־Deep Agents",
        "language": "he",
        "scenario_name": "עוזר קורס לקטלוג מקומי (AI101 / DB201)",
        "slides": [
            {
                "id": "S01",
                "title": "ארבע רמות ההפשטה בבניית סוכני AI",
                "subtitle": "מ־ChatOpenAI ו־StateGraph ועד create_agent ו־create_deep_agent",
                "level_or_topic": "intro",
                "is_substantive_level_slide": False,
                "level_role": "other",
                "slide_type": "cover",
                "bullets": [
                    "תרחיש עקבי אחד לאורך כל הרמות: עוזר קורס (AI101 / DB201).",
                    "השוואה הנדסית: מה נחסך ומה נשאר באחריות המפתח.",
                ],
                "speaker_notes": note,
                "source_ids": ["S1", "S13"],
            },
            {
                "id": "S02",
                "title": "מטרות לימוד והתרחיש המלווה",
                "subtitle": "עוזר קורס הקורא קטלוג מקומי משמש כחוט מקשר לכל ארבע הרמות",
                "level_or_topic": "intro",
                "is_substantive_level_slide": False,
                "level_role": "other",
                "slide_type": "explanation",
                "cards": [
                    {
                        "heading": "מטרות הקורס",
                        "badge": "01 · מטרות",
                        "body": [
                            "להבין את ארבע רמות ההפשטה ממודל גולמי ועד Deep Agent.",
                            "לדעת לבחור את הרמה הנכונה לפי צורך ולא כהרגל.",
                        ],
                    },
                    {
                        "heading": "קטלוג הקורסים המקומי",
                        "badge": "02 · תרחיש",
                        "body": [
                            "AI101: AI Engineering, דרישת קדם Python.",
                            "DB201: Databases, דרישת קדם SQL; קורס ZZ999 מחזיר שגיאה.",
                        ],
                    },
                ],
                "bullets": ["ברמה 4 נרחיב את אותו קטלוג ליצירת מדריך לימוד בקובץ."],
                "speaker_notes": note,
                "source_ids": ["S1", "S13"],
            },
            {
                "id": "S03",
                "title": "תרשים ארכיטקטורה — ארבע רמות ההפשטה",
                "subtitle": "כל שכבה עוטפת את קודמתה וחוסכת תזמור, בלי להחליף אחריות הנדסית",
                "level_or_topic": "architecture",
                "is_substantive_level_slide": False,
                "level_role": "other",
                "slide_type": "architecture",
                "diagram_block": {
                    "direction": "vertical_stack",
                    "nodes": [
                        {"label": "רמה 4: מסגרת עבודה לסוכן", "api": "create_deep_agent", "detail": "תכנון, FilesystemBackend, Skills והאצלה"},
                        {"label": "רמה 3: סוכן מוכן", "api": "create_agent", "detail": "לולאת כלים אוטומטית, זיכרון ו־Middleware"},
                        {"label": "רמה 2: תזמור מפורש", "api": "StateGraph", "detail": "מצב, צמתים, קשתות מותנות ו־ToolNode"},
                        {"label": "רמה 1: אבני בניין", "api": "ChatOpenAI / @tool", "detail": "הודעות, bind_tools ופלט מובנה"},
                    ],
                    "callout": "מעבר לרמה גבוהה יותר חוסך קוד חיבור, אך אינו מבטיח איכות ואינו חובה בכל מערכת.",
                },
                "speaker_notes": note,
                "source_ids": ["S1", "S2", "S3", "S4", "S13"],
            },
            {
                "id": "S05",
                "title": "רמה 1 — דוגמת קוד: כלי קטלוג ובדיקה מקומית",
                "subtitle": "מגדירים את course_lookup ובודקים אותו מקומית לפני חיבור מודל",
                "level_or_topic": "level_1_building_blocks",
                "is_substantive_level_slide": True,
                "level_role": "code_input",
                "slide_type": "code_example",
                "code_block": {
                    "code": (
                        'from langchain_core.tools import tool\n'
                        'COURSE_DATA = {\n'
                        '    "AI101": {"name": "AI Engineering", "prerequisite": "Python"},\n'
                        '    "DB201": {"name": "Databases", "prerequisite": "SQL"},\n'
                        '}\n'
                        '@tool\n'
                        'def course_lookup(code: str) -> dict:\n'
                        '    """Look up a course in the local catalog."""\n'
                        '    return COURSE_DATA.get(code.upper(), {"error": "Unknown course"})\n'
                        'print(course_lookup.invoke({"code": "ai101"}))'
                    ),
                    "depends_on": "standalone (no LLM required)",
                    "sample_input": 'course_lookup.invoke({"code": "ai101"})',
                    "expected_output": "{'name': 'AI Engineering', 'prerequisite': 'Python'}",
                    "output_type": "measured_local",
                    "runnable_local": True,
                    "explanation_points": [
                        "הדקורטור @tool חושף סכימת קלט ותיאור למודל.",
                        "נירמול אותיות קטנות מונע כשלי חיפוש מיותרים.",
                        "בדיקת יחידה מקומית מפרידה לוגיקה עסקית משיקול דעת המודל.",
                    ],
                },
                "speaker_notes": note,
                "source_ids": ["S1", "S13"],
            },
            {
                "id": "S06",
                "title": "רמה 1 — תוצאה צפויה, מגבלה ומקרה שימוש",
                "subtitle": "שליטה מרבית במחיר של מימוש ידני של לולאת הכלים והזיכרון",
                "level_or_topic": "level_1_building_blocks",
                "is_substantive_level_slide": True,
                "level_role": "output_limitation_usecase",
                "slide_type": "outcome_limitation",
                "outcome_block": {
                    "expected_result": "המודל מחזיר AIMessage עם tool_calls; הקוד מפעיל את course_lookup ומזריק ToolMessage תואם.",
                    "what_is_saved": "ממשק אחיד לקריאות מודל, הזרמה, bind_tools ופלט מובנה בין ספקים.",
                    "developer_responsibility": "כתיבת לולאת הכלים, ניהול היסטוריית הודעות, טיפול בחריגות ואימות עובדות.",
                    "limitation": "אין זיכרון בין פניות ואין לולאת ריצה מוכנה; זרימות מורכבות צומחות במהירות.",
                    "best_use_case": "חילוץ מובנה, סיווג, או צעד מודל יחיד בתוך קוד Python דטרמיניסטי.",
                },
                "speaker_notes": note,
                "source_ids": ["S1", "S13"],
            },
            {
                "id": "S16",
                "title": "טבלת השוואה בין ארבע רמות ההפשטה",
                "subtitle": "מפת החלטות הנדסית: מה מקבלים ומה עדיין חייבים לבדוק בקוד",
                "level_or_topic": "comparison",
                "is_substantive_level_slide": False,
                "level_role": "other",
                "slide_type": "comparison_table",
                "table_block": {
                    "headers": ["רמה", "API מרכזי", "מה נחסך", "באחריות המפתח", "מתי לבחור"],
                    "rows": [
                        ["אבני בניין", "ChatOpenAI / @tool", "חיבור אחיד למודל", "לולאה, זיכרון, אימות", "קריאה בודדת"],
                        ["תזמור", "StateGraph", "ניהול גרף ו־checkpoint", "צמתים וניתוב מפורש", "תהליך ענפי מבוקר"],
                        ["סוכן", "create_agent", "לולאת model-tools", "הרשאות ומגבלות", "עוזר אינטראקטיבי"],
                        ["מסגרת עבודה", "create_deep_agent", "תכנון, קבצים ו־Skills", "אבטחת כלים ובדיקות", "הפקת תוצרים ארוכה"],
                    ],
                },
                "bullets": ["בחירת הרמה תלויה במורכבות המשימה — לא בכלל שככל שגבוה יותר כך טוב יותר."],
                "speaker_notes": note,
                "source_ids": ["S1", "S2", "S3", "S4", "S13"],
            },
            {
                "id": "S19",
                "title": "תהליך היצירה האוטומטי של המצגת",
                "subtitle": "מ־brief קצר דרך Deep Agent ו־SKILL.md ועד בדיקות קבלה ותיקון מוגבל",
                "level_or_topic": "process",
                "is_substantive_level_slide": False,
                "level_role": "other",
                "slide_type": "process_diagram",
                "diagram_block": {
                    "direction": "horizontal_flow",
                    "nodes": [
                        {"label": "קריאת הקלט", "api": "brief.json + SKILL.md", "detail": "קריאת דרישות ומקורות"},
                        {"label": "בניית מפרט", "api": "outline_vN.json", "detail": "תכנון 22 שקופיות מובנות"},
                        {"label": "יצירת מצגת", "api": "build_deck", "detail": "בנייה ופתיחה מחדש"},
                        {"label": "בדיקה ותיקון", "api": "validator <= 2", "detail": "אימות דטרמיניסטי מוגבל"},
                    ],
                    "callout": "לאחר הבנייה הראשונית מותרים לכל היותר 2 סבבי תיקון אוטומטיים עם סטטוס סיום מפורש.",
                },
                "speaker_notes": note,
                "source_ids": ["S4", "S7", "S8"],
            },
            {
                "id": "S21",
                "title": "סיכום ותובנות הנדסיות מרכזיות",
                "subtitle": "הפשטה חוסכת תזמור — בדיקות דטרמיניסטיות וגבולות מבטיחים אמינות",
                "level_or_topic": "closing",
                "is_substantive_level_slide": False,
                "level_role": "other",
                "slide_type": "summary",
                "bullets": [
                    "התחילו ברמת ההפשטה הנמוכה ביותר שפותרת את הבעיה בצורה נקייה.",
                    "הפרידו בין הצעת פעולה של מודל לבין אכיפת הרשאות ונתיבים בקוד Python.",
                    "אמתו כל תוצר באמצעות פתיחה מחדש ובדיקות דטרמיניסטיות ולא רק משוב מודל.",
                ],
                "speaker_notes": note,
                "source_ids": ["S4", "S8", "S13"],
            },
            {
                "id": "S22",
                "title": "מקורות, ייחוס ורישיון",
                "subtitle": "כל הקישורים נבדקו ואומתו בתאריך 2026-12-28",
                "level_or_topic": "closing",
                "is_substantive_level_slide": False,
                "level_role": "other",
                "slide_type": "sources",
                "table_block": {
                    "headers": ["מזהה", "כותרת", "סוג", "קישור"],
                    "rows": [
                        ["S1", "Course Lab 1 — Building Blocks", "course_lab", "https://github.com/ed-donner/agents"],
                        ["S4", "Course Lab 4 — Deep Agents", "course_lab", "https://docs.langchain.com/oss/python/deepagents/skills"],
                        ["S11", "python-pptx Documentation", "library_docs", "https://python-pptx.readthedocs.io/en/latest/"],
                    ],
                },
                "bullets": ["ייחוס: הרחבה של slide_kit.py ממאגר ed-donner/agents@f940128b (MIT License)."],
                "speaker_notes": note,
                "source_ids": ["S1", "S4", "S5", "S11"],
            },
        ],
    }


def test_build_deck_renders_all_nine_templates_with_rtl_ltr_and_bounds(tmp_path: Path) -> None:
    ws = tmp_path / "workspace"
    outlines = ws / "outlines"
    outputs = ws / "outputs"
    outlines.mkdir(parents=True)
    outputs.mkdir(parents=True)

    spec_data = _sample_nine_template_spec()
    spec_file = outlines / "nine_templates.json"
    spec_file.write_text(json.dumps(spec_data, indent=2, ensure_ascii=False), encoding="utf-8")

    build_deck = make_build_deck_tool(ws, outputs)
    res_v0 = build_deck.invoke({"spec_path": "/outlines/nine_templates.json", "output_name": "demo_v0.pptx"})

    assert res_v0["status"] == "ok"
    assert res_v0["reopen_verified"] is True
    assert res_v0["slide_count"] == 9
    assert Path(res_v0["output_path"]).is_file()
    assert Path(res_v0["spec_snapshot_path"]).is_file()

    # Build a second version and verify v0 is NOT overwritten
    res_v1 = build_deck.invoke({"spec_path": "/outlines/nine_templates.json", "output_name": "demo_v1.pptx"})
    assert res_v1["status"] == "ok"
    assert Path(res_v0["output_path"]).is_file()
    assert Path(res_v1["output_path"]).is_file()
    assert res_v0["output_path"] != res_v1["output_path"]

    # Reopen and inspect geometry, RTL/LTR OpenXML attributes, fonts, and speaker notes
    prs = Presentation(res_v0["output_path"])
    assert len(prs.slides) == 9
    slide_w = prs.slide_width
    slide_h = prs.slide_height
    tol = 20000  # ~0.02 inches rounding tolerance in EMU

    checked_rtl_paragraphs = 0
    checked_ltr_code_paragraphs = 0

    for idx, slide in enumerate(prs.slides):
        expected_slide = spec_data["slides"][idx]
        assert slide.notes_slide.notes_text_frame.text.strip() == expected_slide["speaker_notes"].strip()

        for shape in slide.shapes:
            assert shape.left >= -tol, f"Slide {expected_slide['id']} shape {shape.name} left < 0"
            assert shape.top >= -tol, f"Slide {expected_slide['id']} shape {shape.name} top < 0"
            assert shape.left + shape.width <= slide_w + tol, (
                f"Slide {expected_slide['id']} shape {shape.name} exceeds slide width"
            )
            assert shape.top + shape.height <= slide_h + tol, (
                f"Slide {expected_slide['id']} shape {shape.name} exceeds slide height"
            )

            if shape.has_text_frame and shape.name.startswith("code_") and shape.name != "code_input_title":
                for p in shape.text_frame.paragraphs:
                    if p.text.strip():
                        pPr = p._p.pPr
                        assert pPr is not None and pPr.get("rtl") == "0", (
                            f"Code shape {shape.name} must set rtl='0'"
                        )
                        assert pPr.get("algn") == "l", f"Code shape {shape.name} must be left-aligned"
                        for run in p.runs:
                            assert run.font.name == CODE_FONT
                        checked_ltr_code_paragraphs += 1
            elif shape.has_text_frame and shape.name in {"header_title", "content_cover_title"}:
                for p in shape.text_frame.paragraphs:
                    if p.text.strip():
                        pPr = p._p.pPr
                        assert pPr is not None and pPr.get("rtl") == "1", (
                            f"Hebrew title {shape.name} must set rtl='1'"
                        )
                        assert pPr.get("algn") == "r"
                        for run in p.runs:
                            assert run.font.name == HEBREW_FONT
                        checked_rtl_paragraphs += 1

        if expected_slide["slide_type"] in {"comparison_table", "sources"}:
            tables = [s.table for s in slide.shapes if s.has_table]
            assert len(tables) == 1
            assert tables[0]._tbl.tblPr.get("rtl") == "1"

    assert checked_rtl_paragraphs >= 9
    assert checked_ltr_code_paragraphs >= 10
