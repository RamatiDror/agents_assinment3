"""Demonstrate and document the three required deliberate failure cases (Assignment 3 Section 8).

Cases demonstrated against real specs, real build_deck calls, and real PPTX files:
1. missing_level    — Deck omits Level 3 (create_agent); validator catches missing level,
                      insufficient substantive slides, missing roles, and slide count deficit.
2. path_escape      — build_deck receives '../outside_escape.pptx', 'C:\\Temp\\escape.pptx',
                      and '../../secret.json'; security.py blocks all 3 with PATH_SECURITY_ERROR
                      and zero files are written outside the allowed outputs directory.
3. layout_violation — Slide S04 is deliberately corrupted with an out-of-bounds shape,
                      Hebrew text missing OpenXML rtl='1' (flipped to LTR), and 6pt undersized font;
                      validator flags exact slide ID and violations, then clean rebuild passes.

All code and comments are in English.
"""

from __future__ import annotations

import copy
import json
import sys
import tempfile
from pathlib import Path
from typing import Any

from pptx import Presentation
from pptx.util import Inches, Pt

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.config import REPORTS_DIR, WORKSPACE_DIR
from src.slide_kit_rtl import build_presentation
from src.schema import load_deck_spec
from src.tools import make_build_deck_tool
from src.validator import validate_deck


def build_valid_22_slide_reference_fixture() -> dict[str, Any]:
    """Create an in-memory 22-slide valid fixture used exclusively for unit tests and failure demos.

    NOTE: This fixture is ONLY for deterministic validator testing and deliberate failure
    demonstrations — never submitted as an agent-generated presentation.
    """
    def _note(topic_he: str) -> str:
        return (
            f"הערת מרצה ממוקדת עבור {topic_he}: מסבירה את מנגנון הפעולה בתרחיש עוזר הקורס, "
            f"מדגישה את הקוד והמגבלה ההנדסית המרכזית, ומחברת את ההסבר לשלב הקודם "
            f"כדי להבהיר מה נחסך ומה נשאר באחריות המפתח."
        )

    slides: list[dict[str, Any]] = [
        {
            "id": "S01",
            "title": "ארבע רמות ההפשטה בבניית סוכני AI",
            "subtitle": "מ־ChatOpenAI ו־StateGraph ועד create_agent ו־create_deep_agent",
            "level_or_topic": "intro",
            "is_substantive_level_slide": False,
            "level_role": "other",
            "slide_type": "cover",
            "bullets": ["תרחיש מלווה אחד: עוזר קורס לקטלוג מקומי (AI101 / DB201)."],
            "speaker_notes": _note("שקופית הפתיחה של המצגת"),
            "source_ids": ["S1", "S13"],
        },
        {
            "id": "S02",
            "title": "מטרות לימוד והתרחיש המלווה — עוזר קורס",
            "subtitle": "אותו קטלוג מקומי (AI101 ו־DB201) מלווה את כל ארבע רמות ההפשטה",
            "level_or_topic": "intro",
            "is_substantive_level_slide": False,
            "level_role": "other",
            "slide_type": "explanation",
            "bullets": [
                "להכיר את ארבע רמות ההפשטה ב־LangChain, LangGraph ו־Deep Agents.",
                "לעקוב אחר אותו תרחיש עוזר קורס (AI101, DB201, ZZ999) בכל שכבה.",
                "להבין מה נחסך במעבר למעלה ומה עדיין באחריות המפתח.",
            ],
            "speaker_notes": _note("מטרות הלימוד והתרחיש המלווה"),
            "source_ids": ["S1", "S13"],
        },
        {
            "id": "S03",
            "title": "תרשים ארכיטקטורה — ארבע רמות ההפשטה",
            "subtitle": "כל שכבה עוטפת את קודמתה ומאזנת בין שליטה מפורשת לאוטומציה",
            "level_or_topic": "architecture",
            "is_substantive_level_slide": False,
            "level_role": "other",
            "slide_type": "architecture",
            "diagram_block": {
                "direction": "vertical_stack",
                "nodes": [
                    {"label": "רמה 4: מסגרת עבודה", "api": "create_deep_agent", "detail": "תכנון, קבצים, Skills והאצלה"},
                    {"label": "רמה 3: סוכן", "api": "create_agent", "detail": "לולאת כלים, זיכרון ו־Middleware"},
                    {"label": "רמה 2: תזמור", "api": "StateGraph", "detail": "מצב, צמתים, ניתוב ו־ToolNode"},
                    {"label": "רמה 1: אבני בניין", "api": "ChatOpenAI / @tool", "detail": "הודעות, bind_tools ופלט מובנה"},
                ],
                "callout": "מעבר לרמה גבוהה אינו הבטחה לאיכות ואינו חובה בכל מערכת.",
            },
            "speaker_notes": _note("תרשים ארבע רמות ההפשטה"),
            "source_ids": ["S1", "S2", "S3", "S4", "S13"],
        },
        # --- Level 1 ---
        {
            "id": "S04",
            "title": "רמה 1 — אבני בניין: מנגנון ו־API",
            "subtitle": "ChatOpenAI מחזיר AIMessage עם בקשת כלי; הקוד של המפתח מפעיל בפועל",
            "level_or_topic": "level_1_building_blocks",
            "is_substantive_level_slide": True,
            "level_role": "mechanism_api",
            "slide_type": "explanation",
            "bullets": [
                "המודל מקבל HumanMessage ומחזיר AIMessage עם tool_calls עבור course_lookup.",
                "bind_tools חושף את סכימת הקלט אך לעולם לא מריץ את הפונקציה בעצמו.",
                "קוד Python מריץ את הכלי ומחזיר ToolMessage עם אותו tool_call_id.",
            ],
            "speaker_notes": _note("מנגנון אבני הבניין ברמה 1"),
            "source_ids": ["S1", "S13"],
        },
        {
            "id": "S05",
            "title": "רמה 1 — דוגמת קוד: course_lookup ובדיקה מקומית",
            "subtitle": "בדיקת יחידה מקומית לקטלוג AI101 / DB201 לפני חיבור מודל",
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
                    'res = course_lookup.invoke({"code": "ai101"})\n'
                    'assert res["prerequisite"] == "Python"\n'
                    'print(res)'
                ),
                "depends_on": "standalone (no LLM required)",
                "sample_input": 'course_lookup.invoke({"code": "ai101"})',
                "expected_output": "{'name': 'AI Engineering', 'prerequisite': 'Python'}",
                "output_type": "measured_local",
                "runnable_local": True,
                "explanation_points": [
                    "הדקורטור @tool מייצר סכימת קלט מפורשת עבור המודל.",
                    "קורס לא קיים (ZZ999) מחזיר שגיאת קטלוג מפורשת.",
                ],
            },
            "speaker_notes": _note("דוגמת הקוד המקומית של רמה 1"),
            "source_ids": ["S1", "S13"],
        },
        {
            "id": "S06",
            "title": "רמה 1 — תוצאה צפויה, מגבלה ומקרה שימוש",
            "subtitle": "שליטה מלאה במחיר מימוש ידני של לולאה וזיכרון",
            "level_or_topic": "level_1_building_blocks",
            "is_substantive_level_slide": True,
            "level_role": "output_limitation_usecase",
            "slide_type": "outcome_limitation",
            "outcome_block": {
                "expected_result": "קריאת course_lookup מחזירה Python עבור AI101; סבב ToolMessage מאפשר תשובה מבוססת עובדות.",
                "what_is_saved": "ממשק אחיד לקריאות מודל, הזרמה, bind_tools ופלט מובנה בין ספקים.",
                "developer_responsibility": "כתיבת לולאת הכלים, ניהול היסטוריה, טיפול בשגיאות ואימות עובדות.",
                "limitation": "אין זיכרון שיחה או לולאה מוכנה; זרימות ארוכות דורשות קוד תזמור רב.",
                "best_use_case": "סיווג, חילוץ פלט מובנה או קריאת מודל בודדת בתוך צינור דטרמיניסטי.",
            },
            "speaker_notes": _note("תוצאה ומגבלות רמה 1"),
            "source_ids": ["S1", "S13"],
        },
        # --- Level 2 ---
        {
            "id": "S07",
            "title": "רמה 2 — תזמור עם StateGraph: מנגנון ו־API",
            "subtitle": "חוזה State, עדכונים חלקיים, Reducers, קשתות מותנות ו־ToolNode",
            "level_or_topic": "level_2_orchestration",
            "is_substantive_level_slide": True,
            "level_role": "mechanism_api",
            "slide_type": "explanation",
            "bullets": [
                "State מסוג TypedDict מועבר בין צמתים; כל צומת מחזיר עדכון חלקי בלבד.",
                "add_conditional_edges מנתב בין course_lookup לתשובה סופית או ענף שגיאה.",
                "InMemorySaver שומר checkpoints לפי thread_id ו־recursion_limit מגביל לולאות.",
            ],
            "speaker_notes": _note("מנגנון StateGraph ברמה 2"),
            "source_ids": ["S2", "S9", "S13"],
        },
        {
            "id": "S08",
            "title": "רמה 2 — דוגמת קוד: גרף ניתוב מקומי לעוזר קורס",
            "subtitle": "גרף StateGraph מקומי (ללא LLM) המנתב בין קורס קיים (AI101) לחסר (ZZ999)",
            "level_or_topic": "level_2_orchestration",
            "is_substantive_level_slide": True,
            "level_role": "code_input",
            "slide_type": "code_example",
            "code_block": {
                "code": (
                    'from typing_extensions import TypedDict\n'
                    'from langgraph.graph import StateGraph, START, END\n'
                    'COURSE_DATA = {"AI101": {"name": "AI Engineering", "prerequisite": "Python"}}\n'
                    'class LookupState(TypedDict):\n'
                    '    course_code: str; facts: dict; answer: str\n'
                    'g = StateGraph(LookupState)\n'
                    'g.add_node("lookup", lambda s: {"facts": COURSE_DATA.get(s["course_code"], {})})\n'
                    'g.add_node("ok", lambda s: {"answer": f"{s[\'facts\'][\'name\']}: {s[\'facts\'][\'prerequisite\']}"})\n'
                    'g.add_node("miss", lambda s: {"answer": "Unknown course code"})\n'
                    'g.add_edge(START, "lookup")\n'
                    'g.add_conditional_edges("lookup", lambda s: "ok" if s["facts"] else "miss")\n'
                    'g.add_edge("ok", END); g.add_edge("miss", END)\n'
                    'res = g.compile().invoke({"course_code": "AI101", "facts": {}, "answer": ""})\n'
                    'print(res["answer"])'
                ),
                "depends_on": "standalone local StateGraph (no LLM required)",
                "sample_input": '{"course_code": "AI101", "facts": {}, "answer": ""}',
                "expected_output": "AI Engineering: Python",
                "output_type": "measured_local",
                "runnable_local": True,
                "explanation_points": [
                    "ניתוב מותנה דטרמיניסטי מפריד בין קורס קיים לקורס חסר.",
                    "ניתן להריץ ולאמת את מבנה הגרף לפני הוספת מודל.",
                ],
            },
            "speaker_notes": _note("דוגמת StateGraph המקומית ברמה 2"),
            "source_ids": ["S2", "S9", "S13"],
        },
        {
            "id": "S09",
            "title": "רמה 2 — תוצאה צפויה, מגבלה ומקרה שימוש",
            "subtitle": "בקרת זרימה וזיכרון שקופים במחיר הגדרת צמתים וקשתות מפורשת",
            "level_or_topic": "level_2_orchestration",
            "is_substantive_level_slide": True,
            "level_role": "output_limitation_usecase",
            "slide_type": "outcome_limitation",
            "outcome_block": {
                "expected_result": "קורס AI101 מנותב ל־ok ומחזיר AI Engineering: Python; קורס ZZ999 מנותב ל־miss.",
                "what_is_saved": "ניהול מצב אחוד, ToolNode מובנה, checkpointing ושחזור היסטוריה.",
                "developer_responsibility": "הגדרת סכימת State, חיבור קשתות, אכיפת recursion_limit ואימות בעלות thread_id.",
                "limitation": "קוד חיבור (boilerplate) מיותר כשכל מה שנדרש הוא עוזר שיחה פשוט.",
                "best_use_case": "תהליכים ענפיים מבוקרים, שערי אישור אדם, וריצות הדורשות ביקורת מלאה.",
            },
            "speaker_notes": _note("תוצאה ומגבלות רמה 2"),
            "source_ids": ["S2", "S9", "S13"],
        },
        # --- Level 3 ---
        {
            "id": "S10",
            "title": "רמה 3 — סוכן עם create_agent: מנגנון ו־API",
            "subtitle": "לולאת מודל-וכלים מוכנה מעל LangGraph עם זיכרון, response_format ו־Middleware",
            "level_or_topic": "level_3_agent",
            "is_substantive_level_slide": True,
            "level_role": "mechanism_api",
            "slide_type": "explanation",
            "bullets": [
                "create_agent מחזיר גרף מורץ מוכן ללא צורך לבנות ToolNode ו־tools_condition ידנית.",
                "Middleware כגון @wrap_tool_call ו־ModelCallLimitMiddleware מוסיף בקרה ותיעוד.",
                "response_format מחזיר structured_response לפי Pydantic עבור course_lookup.",
            ],
            "speaker_notes": _note("מנגנון create_agent ו־Middleware ברמה 3"),
            "source_ids": ["S3", "S10", "S13"],
        },
        {
            "id": "S11",
            "title": "רמה 3 — דוגמת קוד: עוזר קורס עם Middleware",
            "subtitle": "חיבור course_lookup, זיכרון InMemorySaver ומגבלת קריאות מודל",
            "level_or_topic": "level_3_agent",
            "is_substantive_level_slide": True,
            "level_role": "code_input",
            "slide_type": "code_example",
            "code_block": {
                "code": (
                    'from langchain.agents import create_agent\n'
                    'from langchain.agents.middleware import wrap_tool_call, ModelCallLimitMiddleware\n'
                    'from langgraph.checkpoint.memory import InMemorySaver\n'
                    '@wrap_tool_call\n'
                    'def trace_tool(req, handler):\n'
                    '    print("TOOL:", req.tool_call["name"], req.tool_call["args"])\n'
                    '    return handler(req)\n'
                    'agent = create_agent(\n'
                    '    model=llm, tools=[course_lookup],\n'
                    '    checkpointer=InMemorySaver(),\n'
                    '    middleware=[trace_tool, ModelCallLimitMiddleware(run_limit=8)],\n'
                    '    system_prompt="Answer in Hebrew using course_lookup.",\n'
                    ')'
                ),
                "depends_on": "llm and course_lookup from Level 1",
                "sample_input": '{"messages": [("user", "מה דרישת הקדם של AI101?")]}',
                "expected_output": "TOOL: course_lookup {'code': 'AI101'} -> דרישת הקדם היא Python.",
                "output_type": "illustrative_llm",
                "runnable_local": False,
                "explanation_points": [
                    "wrap_tool_call מתעד כל הפעלת כלי בלי לשנות את גרף הסוכן.",
                    "ModelCallLimitMiddleware מונע לולאת קריאות פתוחה.",
                ],
            },
            "speaker_notes": _note("דוגמת קוד create_agent ברמה 3"),
            "source_ids": ["S3", "S10", "S13"],
        },
        {
            "id": "S12",
            "title": "רמה 3 — תוצאה צפויה, מגבלה ומקרה שימוש",
            "subtitle": "פחות קוד תשתית, אך בדיקת עובדות והרשאות נשארות אצל המפתח",
            "level_or_topic": "level_3_agent",
            "is_substantive_level_slide": True,
            "level_role": "output_limitation_usecase",
            "slide_type": "outcome_limitation",
            "outcome_block": {
                "expected_result": "הסוכן קורא ל־course_lookup, שומר הקשר לפי thread_id ועונה בעברית על AI101.",
                "what_is_saved": "חוסך הגדרת StateGraph, ToolNode ו־tools_condition ללולאת סוכן סטנדרטית.",
                "developer_responsibility": "אימות עובדות מול פלט הכלים, גבולות קריאה, הרשאות ובדיקת כל Middleware.",
                "limitation": "פחות שליטה במסלולי ניתוב מותאמים; ללא מערכת קבצים ותכנון למשימות ארוכות.",
                "best_use_case": "עוזרי שיחה אינטראקטיביים עם כלים, זיכרון ופלט מובנה.",
            },
            "speaker_notes": _note("תוצאה ומגבלות רמה 3"),
            "source_ids": ["S3", "S10", "S13"],
        },
        # --- Level 4 ---
        {
            "id": "S13",
            "title": "רמה 4 — Deep Agents: תכנון, קבצים, Skills והאצלה",
            "subtitle": "create_deep_agent עוטף סוכן במערכת עבודה מלאה להפקת תוצרים",
            "level_or_topic": "level_4_deep_agent",
            "is_substantive_level_slide": True,
            "level_role": "mechanism_api",
            "slide_type": "explanation",
            "bullets": [
                "כלי תכנון מובנה (todos) מפרק משימה ארוכה לשלבים ומעקב התקדמות.",
                "FilesystemBackend(virtual_mode=True) חושף מרחב קבצים מבודד תחת '/'.",
                "Skills (SKILL.md) נטענים ב־Progressive Disclosure רק כשהם רלוונטיים.",
            ],
            "speaker_notes": _note("מנגנון Deep Agents ברמה 4"),
            "source_ids": ["S4", "S7", "S8", "S13"],
        },
        {
            "id": "S14",
            "title": "רמה 4 — דוגמת קוד: הרחבת עוזר הקורס למדריך לימוד",
            "subtitle": "קריאת /catalog.md, שימוש ב־Skill וכתיבת /study_guide.md בדיסק",
            "level_or_topic": "level_4_deep_agent",
            "is_substantive_level_slide": True,
            "level_role": "code_input",
            "slide_type": "code_example",
            "code_block": {
                "code": (
                    'from pathlib import Path\n'
                    'from deepagents import create_deep_agent\n'
                    'from deepagents.backends import FilesystemBackend\n'
                    'ws = Path("workspace").resolve()\n'
                    'backend = FilesystemBackend(root_dir=str(ws), virtual_mode=True)\n'
                    'guide_agent = create_deep_agent(\n'
                    '    model=llm, backend=backend, skills=["/skills/"],\n'
                    '    system_prompt="Read /catalog.md and write /study_guide.md.",\n'
                    ')\n'
                    'res = guide_agent.invoke({"messages": [\n'
                    '    {"role": "user", "content": "Create study_guide.md for AI101 and DB201"}\n'
                    ']})'
                ),
                "depends_on": "llm from Level 1 and workspace/catalog.md",
                "sample_input": 'Create study_guide.md for AI101 and DB201',
                "expected_output": "Created /study_guide.md verified on disk with AI101 (Python) & DB201 (SQL).",
                "output_type": "illustrative_llm",
                "runnable_local": False,
                "explanation_points": [
                    "virtual_mode=True מגביל כלי קבצים מובנים לתיקיית workspace.",
                    "לאחר הריצה מאמתים בקוד Python שהקובץ אכן נוצר ותקין.",
                ],
            },
            "speaker_notes": _note("דוגמת קוד Deep Agent ברמה 4"),
            "source_ids": ["S4", "S7", "S8", "S13"],
        },
        {
            "id": "S15",
            "title": "רמה 4 — תוצאה צפויה, מגבלה ומקרה שימוש",
            "subtitle": "אוטומציה עמוקה להפקת תוצרים — מחייבת אבטחת כלים ובדיקות דטרמיניסטיות",
            "level_or_topic": "level_4_deep_agent",
            "is_substantive_level_slide": True,
            "level_role": "output_limitation_usecase",
            "slide_type": "outcome_limitation",
            "outcome_block": {
                "expected_result": "הסוכן קורא את ה־Skill והקטלוג ויוצר מדריך לימוד study_guide.md מאומת בדיסק.",
                "what_is_saved": "תכנון משימות, עבודה עם קבצים, טעינת Skills מובנית והאצלה לסוכני משנה.",
                "developer_responsibility": "אכיפת Path Containment בכלי Python מותאמים, תקציבי ריצה ובדיקות קבלה.",
                "limitation": "עלות טוקנים, זמן ריצה ואי־דטרמיניזם גבוהים יותר; מיותר למשימות פשוטות.",
                "best_use_case": "מחקר מרובה שלבים והפקת תוצרים מורכבים כמו דוחות, מדריכים ומצגות.",
            },
            "speaker_notes": _note("תוצאה ומגבלות רמה 4"),
            "source_ids": ["S4", "S7", "S8", "S13"],
        },
        # --- Comparison & Selection ---
        {
            "id": "S16",
            "title": "טבלת השוואה בין ארבע רמות ההפשטה",
            "subtitle": "מפת החלטות הנדסית בין שליטה מפורשת לאוטומציה",
            "level_or_topic": "comparison",
            "is_substantive_level_slide": False,
            "level_role": "other",
            "slide_type": "comparison_table",
            "table_block": {
                "headers": ["רמה", "API מרכזי", "מה נחסך", "באחריות המפתח", "מתי לבחור"],
                "rows": [
                    ["אבני בניין", "ChatOpenAI / @tool", "חיבור אחיד למודל", "לולאה, זיכרון ושגיאות", "צעד בודד"],
                    ["תזמור", "StateGraph", "גרף, Reducer ו־checkpoint", "צמתים וניתוב מפורש", "תהליך מבוקר"],
                    ["סוכן", "create_agent", "לולאת model-tools", "הרשאות, גבולות ואימות", "עוזר שיחה"],
                    ["מסגרת עבודה", "create_deep_agent", "תכנון, קבצים ו־Skills", "בידוד כלים ובדיקות קבלה", "תוצרים ארוכים"],
                ],
            },
            "bullets": ["בחירת הרמה נקבעת לפי מורכבות הבעיה ודרישות הבקרה."],
            "speaker_notes": _note("טבלת ההשוואה בין ארבע הרמות"),
            "source_ids": ["S1", "S2", "S3", "S4", "S13"],
        },
        {
            "id": "S17",
            "title": "מדריך בחירה מעשי ומלכודות נפוצות",
            "subtitle": "רמה גבוהה יותר אינה הבטחה לאיכות ואינה חובה בכל מערכת",
            "level_or_topic": "comparison",
            "is_substantive_level_slide": False,
            "level_role": "other",
            "slide_type": "explanation",
            "bullets": [
                "שאלה בודדת או חילוץ JSON: בחרו רמה 1 במקום להפעיל Deep Agent יקר.",
                "זרימה רגולטורית עם אישור אדם: בחרו StateGraph מפורש לשליטה מלאה.",
                "הפקת תוצר רב־שלבי עם הנחיות ארוזות: כאן Deep Agent ו־Skill מביאים ערך אמיתי.",
            ],
            "speaker_notes": _note("מדריך הבחירה המעשי"),
            "source_ids": ["S4", "S10", "S13"],
        },
        # --- Process / Skill / Validation ---
        {
            "id": "S18",
            "title": "איך המצגת נוצרה — מ־slide_kit.py ל־build_deck",
            "subtitle": "הרחבת דפוס השקופית הבודדת מ־Lab 4 למחולל מרובה־שקופיות עם Skill אמיתי",
            "level_or_topic": "process",
            "is_substantive_level_slide": False,
            "level_role": "other",
            "slide_type": "explanation",
            "bullets": [
                "ה־slide_kit.py המקורי יוצר Presentation חדש ודורס קובץ בכל קריאה.",
                "בנינו כלי build_deck היוצר מצגת אחת מ־outline.json, שומר פעם אחת ופותח מחדש לאימות.",
                "ה־Skill החדש four-levels-he-deck/SKILL.md מנחה תוכן, RTL/LTR, מקורות ותיקון מוגבל.",
            ],
            "speaker_notes": _note("הרחבת slide_kit.py ו־SKILL.md"),
            "source_ids": ["S4", "S5", "S6", "S7"],
        },
        {
            "id": "S19",
            "title": "תהליך היצירה והבקרה האוטומטי",
            "subtitle": "זרימה מתועדת מ־brief קצר ועד תוצר מאומת עם עד 2 סבבי תיקון",
            "level_or_topic": "process",
            "is_substantive_level_slide": False,
            "level_role": "other",
            "slide_type": "process_diagram",
            "diagram_block": {
                "direction": "horizontal_flow",
                "nodes": [
                    {"label": "קלט ומקורות", "api": "brief + SKILL.md", "detail": "קריאה דרך backend"},
                    {"label": "תכנון מפרט", "api": "outline_vN.json", "detail": "22 שקופיות + קוד"},
                    {"label": "בניית מצגת", "api": "build_deck", "detail": "שמירה ופתיחה מחדש"},
                    {"label": "אימות ותיקון", "api": "validator <= 2", "detail": "בדיקה ותיקון מוגבל"},
                ],
                "callout": "בסיום הגבול (עד 2 סבבי תיקון) מוחזר סטטוס מפורש עם ליקויים שנותרו.",
            },
            "speaker_notes": _note("תרשים תהליך היצירה והתיקון המוגבל"),
            "source_ids": ["S4", "S7", "S8"],
        },
        {
            "id": "S20",
            "title": "בדיקות קבלה דטרמיניסטיות, אבטחה ומקרי כשל",
            "subtitle": "משוב מודל (verdict=True) אינו מחליף בדיקת קבצים, קוד ו־RTL",
            "level_or_topic": "process",
            "is_substantive_level_slide": False,
            "level_role": "other",
            "slide_type": "outcome_limitation",
            "outcome_block": {
                "expected_result": "אימות דטרמיניסטי של 22 שקופיות, קוד מקומי רץ, פתיחה מחדש ו־RTL/LTR תקין.",
                "what_is_saved": "איתור אוטומטי ומהיר של שקופיות חסרות, שגיאות תחביר וגלישת רכיבים.",
                "developer_responsibility": "אכיפת Path Containment ב־build_deck וסקירה ויזואלית אחרי רינדור PDF.",
                "limitation": "בדיקת גבולות אינה מוכיחה לבדה שאין חיתוך טקסט — נדרשת סקירה מרונדרת.",
                "best_use_case": "הדגמת 3 מקרי כשל יזומים: רמה חסרה, יציאה מתיקייה והפרת פריסה.",
            },
            "speaker_notes": _note("בדיקות הקבלה ושלושת מקרי הכשל"),
            "source_ids": ["S8", "S11"],
        },
        # --- Closing ---
        {
            "id": "S21",
            "title": "סיכום ותובנות הנדסיות מרכזיות",
            "subtitle": "ארבע רמות הפשטה, עיקרון הנדסי אחד: שליטה, ראיות וגבולות ברורים",
            "level_or_topic": "closing",
            "is_substantive_level_slide": False,
            "level_role": "other",
            "slide_type": "summary",
            "bullets": [
                "התחילו ברמה הפשוטה ביותר שעונה על הדרישות ועלו בהפשטה רק כשיש הצדקה.",
                "הפרידו בין שיקול דעת המודל לבין אכיפת הרשאות, נתיבים וגבולות בקוד Python.",
                "קבלו תוצר רק על בסיס בדיקות דטרמיניסטיות וסקירה ויזואלית לאחר רינדור.",
            ],
            "speaker_notes": _note("סיכום התובנות המרכזיות"),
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
                "headers": ["מזהה", "מקור", "סוג", "קישור"],
                "rows": [
                    ["S1-S4", "Labs 1-4 (ed-donner/agents@f940128b)", "course_lab", "https://github.com/ed-donner/agents"],
                    ["S5-S6", "slide_kit.py & fleet-slide SKILL.md (MIT)", "course_reference", "https://github.com/ed-donner/agents"],
                    ["S7-S10", "LangChain, LangGraph & Deep Agents Docs", "official_docs", "https://docs.langchain.com/oss/python/deepagents/skills"],
                    ["S11-S13", "python-pptx, git-tag & Lecture 5", "library_docs", "https://python-pptx.readthedocs.io/en/latest/"],
                ],
            },
            "bullets": ["ייחוס: הרחבת slide_kit.py תחת MIT License (Ed Donner) והרצאה 5 (ד״ר פאול אברהמי)."],
            "speaker_notes": _note("רשימת המקורות, הייחוס והרישיון"),
            "source_ids": ["S1", "S2", "S3", "S4", "S5", "S6", "S7", "S8", "S9", "S10", "S11", "S12", "S13"],
        },
    ]

    return {
        "deck_title": "ארבע רמות ההפשטה בבניית סוכני AI",
        "deck_subtitle": "מ־ChatOpenAI ו־StateGraph ועד create_agent ו־Deep Agents",
        "language": "he",
        "scenario_name": "עוזר קורס לקטלוג מקומי (AI101 / DB201)",
        "slides": slides,
    }


def run_all_failure_demos() -> dict[str, Any]:
    """Execute all 3 required deliberate failure cases and return structured evidence."""
    brief_path = WORKSPACE_DIR / "brief.json"
    sources_path = WORKSPACE_DIR / "sources.json"
    base_spec_dict = build_valid_22_slide_reference_fixture()

    results: list[dict[str, Any]] = []

    with tempfile.TemporaryDirectory(prefix="a3_failure_demos_") as tmp:
        tmp_root = Path(tmp)
        ws = tmp_root / "workspace"
        outlines = ws / "outlines"
        outputs = ws / "outputs"
        outlines.mkdir(parents=True)
        outputs.mkdir(parents=True)
        build_deck = make_build_deck_tool(ws, outputs)

        # --- CASE 1: Missing Abstraction Level (omit Level 3: create_agent) ---
        missing_level_dict = copy.deepcopy(base_spec_dict)
        missing_level_dict["slides"] = [
            s for s in missing_level_dict["slides"] if s["level_or_topic"] != "level_3_agent"
        ]
        spec_case1 = outlines / "case1_missing_level.json"
        spec_case1.write_text(json.dumps(missing_level_dict, indent=2, ensure_ascii=False), encoding="utf-8")
        build1 = build_deck.invoke({"spec_path": "/outlines/case1_missing_level.json", "output_name": "case1.pptx"})
        rep1 = validate_deck(spec_case1, Path(build1["output_path"]), brief_path, sources_path)

        # Remediation check: restore full 22 slides and re-validate
        spec_fixed = outlines / "case1_remediated.json"
        spec_fixed.write_text(json.dumps(base_spec_dict, indent=2, ensure_ascii=False), encoding="utf-8")
        build1_fix = build_deck.invoke({"spec_path": "/outlines/case1_remediated.json", "output_name": "case1_fixed.pptx"})
        rep1_fix = validate_deck(spec_fixed, Path(build1_fix["output_path"]), brief_path, sources_path)

        results.append(
            {
                "case_id": "failure_1_missing_level",
                "title": "Deliberate Failure 1: Missing Abstraction Level (Level 3 create_agent omitted)",
                "injected_fault": "Removed all 3 substantive slides for level_3_agent (deck shrunk from 22 to 19 slides).",
                "validator_passed_on_fault": rep1.passed,
                "detected_error_codes": sorted({i.code for i in rep1.issues if i.severity == "error"}),
                "detected_issues": [
                    {"category": i.category, "code": i.code, "slide_id": i.slide_id, "message": i.message}
                    for i in rep1.issues
                    if i.severity == "error"
                ],
                "how_handled": (
                    "Deterministic coverage gate rejected the deck and generated targeted repair feedback listing "
                    "level_3_agent and its 3 missing roles. After restoring Level 3 and rebuilding, validation passed."
                ),
                "remediated_passed": rep1_fix.passed,
            }
        )

        # --- CASE 2: Output/Input Path Escape Outside Workspace ---
        escape_attempts = [
            {"spec_path": "/outlines/case1_remediated.json", "output_name": "../outside_escape.pptx"},
            {"spec_path": "/outlines/case1_remediated.json", "output_name": r"C:\Windows\Temp\outside_escape.pptx"},
            {"spec_path": "../../secret_outside.json", "output_name": "safe_name.pptx"},
        ]
        attempt_logs = []
        for attempt in escape_attempts:
            res = build_deck.invoke(attempt)
            attempt_logs.append(
                {
                    "input": attempt,
                    "status": res["status"],
                    "error_code": res.get("error_code"),
                    "message": res.get("message"),
                    "reopen_verified": res.get("reopen_verified"),
                }
            )
        outside_file_created = (ws / "outside_escape.pptx").exists() or (outputs / "safe_name.pptx").exists()

        results.append(
            {
                "case_id": "failure_2_path_escape",
                "title": "Deliberate Failure 2: Path Escape Outside Allowed Workspace",
                "injected_fault": "Invoked build_deck with '../outside_escape.pptx', absolute Windows drive path, and '../../secret_outside.json'.",
                "all_attempts_blocked": all(
                    a["status"] == "error" and a["error_code"] == "PATH_SECURITY_ERROR" for a in attempt_logs
                ),
                "outside_file_created": outside_file_created,
                "attempts": attempt_logs,
                "how_handled": (
                    "src/security.py enforced containment inside build_deck independently of FilesystemBackend, "
                    "returned structured PATH_SECURITY_ERROR for every attempt, and wrote zero files."
                ),
            }
        )

        # --- CASE 3: Slide Violating Layout Constraints ---
        corrupt_pptx = outputs / "case3_layout_violation.pptx"
        valid_spec = load_deck_spec(spec_fixed)
        build_presentation(valid_spec, corrupt_pptx)

        # Deliberately corrupt Slide S04 (index 3) directly in PPTX geometry and OpenXML
        prs = Presentation(str(corrupt_pptx))
        s04 = prs.slides[3]
        for shape in s04.shapes:
            if shape.name == "content_bullet_card_0":
                # Push card past the right slide boundary (13.333")
                shape.left = Inches(10.5)
                shape.width = Inches(4.5)
            elif shape.name == "content_bullet_text_0" and shape.has_text_frame:
                para = shape.text_frame.paragraphs[0]
                pPr = para._p.get_or_add_pPr()
                # Flip Hebrew direction to LTR left-aligned and shrink font to 6pt
                pPr.set("rtl", "0")
                pPr.set("algn", "l")
                for run in para.runs:
                    run.font.size = Pt(6.0)
        prs.save(str(corrupt_pptx))

        rep3 = validate_deck(spec_fixed, corrupt_pptx, brief_path, sources_path)

        # Remediation: rebuild cleanly from validated spec without manual PPTX edits
        rebuilt_pptx = outputs / "case3_rebuilt_clean.pptx"
        build_presentation(valid_spec, rebuilt_pptx)
        rep3_fix = validate_deck(spec_fixed, rebuilt_pptx, brief_path, sources_path)

        results.append(
            {
                "case_id": "failure_3_layout_violation",
                "title": "Deliberate Failure 3: Slide Layout, RTL Direction, and Font Constraint Violations",
                "injected_fault": (
                    "Corrupted Slide S04 with out-of-bounds shape (right=15.0\" > 13.333\"), "
                    "Hebrew paragraph flipped to rtl='0' / algn='l', and font shrunk to 6.0pt (< 10.5pt)."
                ),
                "validator_passed_on_fault": rep3.passed,
                "detected_error_codes": sorted({i.code for i in rep3.issues if i.severity == "error"}),
                "detected_issues": [
                    {"category": i.category, "code": i.code, "slide_id": i.slide_id, "message": i.message}
                    for i in rep3.issues
                    if i.severity == "error"
                ],
                "how_handled": (
                    "Deterministic layout_rtl validator identified exact slide S04 and flagged bounds, RTL, "
                    "alignment, and minimum font violations. Rebuilding cleanly from spec resolved all errors."
                ),
                "remediated_passed": rep3_fix.passed,
            }
        )

    return {
        "summary": {
            "total_deliberate_cases": len(results),
            "all_faults_caught_and_handled": (
                (not results[0]["validator_passed_on_fault"])
                and results[0]["remediated_passed"]
                and results[1]["all_attempts_blocked"]
                and (not results[1]["outside_file_created"])
                and (not results[2]["validator_passed_on_fault"])
                and results[2]["remediated_passed"]
            ),
        },
        "cases": results,
    }


def render_markdown(report: dict[str, Any]) -> str:
    lines = [
        "# Deliberate Failure Cases Report (Assignment 3 — Section 8)",
        "",
        f"- **Total cases tested:** `{report['summary']['total_deliberate_cases']}`",
        f"- **All faults caught & properly handled:** `{report['summary']['all_faults_caught_and_handled']}`",
        "",
    ]
    for case in report["cases"]:
        lines.extend([
            f"## {case['title']}",
            "",
            f"- **Case ID:** `{case['case_id']}`",
            f"- **Injected Fault:** {case['injected_fault']}",
        ])
        if "detected_error_codes" in case:
            lines.append(f"- **Validator Passed on Fault:** `{case['validator_passed_on_fault']}`")
            lines.append(f"- **Detected Error Codes:** `{case['detected_error_codes']}`")
            lines.append("- **Findings:**")
            for issue in case["detected_issues"]:
                sid = f"[{issue['slide_id']}] " if issue["slide_id"] else ""
                lines.append(f"  - `{issue['category']}/{issue['code']}` {sid}{issue['message']}")
            lines.append(f"- **Passed After Remediation:** `{case['remediated_passed']}`")
        else:
            lines.append(f"- **All Escape Attempts Blocked:** `{case['all_attempts_blocked']}`")
            lines.append(f"- **Any File Written Outside Allowed Dir:** `{case['outside_file_created']}`")
            lines.append("- **Attempt Results:**")
            for att in case["attempts"]:
                lines.append(f"  - Input `{att['input']}` -> `{att['status']}` / `{att['error_code']}`: {att['message']}")
        lines.extend([f"- **How Handled:** {case['how_handled']}", ""])
    return "\n".join(lines)


def main() -> int:
    report = run_all_failure_demos()
    REPORTS_DIR.mkdir(parents=True, exist_ok=True)

    json_out = REPORTS_DIR / "deliberate_failures_report.json"
    md_out = REPORTS_DIR / "deliberate_failures_report.md"
    json_out.write_text(json.dumps(report, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    md_out.write_text(render_markdown(report), encoding="utf-8")

    print(f"Saved JSON report: {json_out.relative_to(PROJECT_ROOT)}")
    print(f"Saved MD report:   {md_out.relative_to(PROJECT_ROOT)}")
    print("All faults caught and handled:", report["summary"]["all_faults_caught_and_handled"])
    return 0 if report["summary"]["all_faults_caught_and_handled"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
