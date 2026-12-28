"""Phase C verification tests: brief.json, sources.json, DeckSpec Pydantic schemas, and JSON Schema export."""

from __future__ import annotations

import json

import pytest
from pydantic import ValidationError

from src.config import SKILLS_DIR, WORKSPACE_DIR
from src.schema import (
    DeckSpec,
    REQUIRED_ABSTRACTION_LEVELS,
    count_words,
    load_brief,
    load_sources,
)


def _valid_slide(slide_id: str, slide_type: str = "explanation", **overrides) -> dict:
    base = {
        "id": slide_id,
        "title": "שקופית בדיקה בעברית",
        "subtitle": "תת כותרת תמציתית",
        "level_or_topic": "intro",
        "is_substantive_level_slide": False,
        "level_role": "other",
        "slide_type": slide_type,
        "bullets": ["נקודת הסבר ראשונה לבדיקה.", "נקודת הסבר שנייה לבדיקה."],
        "speaker_notes": (
            "הערת מרצה לבדיקת תקינות הסכימה המובנית עם הסבר ברור על הקוד, "
            "המגבלה ההנדסית והקשר לשלב הקודם בתהליך בניית הסוכן."
        ),
        "source_ids": ["S1"],
    }
    base.update(overrides)
    return base


def test_brief_and_sources_validate_and_align() -> None:
    brief = load_brief(WORKSPACE_DIR / "brief.json")
    registry = load_sources(WORKSPACE_DIR / "sources.json")

    assert brief.language == "he"
    assert brief.min_slides == 20
    assert brief.max_slides == 24
    assert brief.target_slide_count == 22
    assert brief.min_substantive_slides_per_level == 3
    assert set(brief.required_levels) == set(REQUIRED_ABSTRACTION_LEVELS)
    assert brief.speaker_notes_word_range.min == 20
    assert brief.speaker_notes_word_range.max == 60
    assert set(brief.allowed_source_ids).issubset(registry.id_set())
    assert "AI101" in brief.shared_scenario.catalog_records
    assert "DB201" in brief.shared_scenario.catalog_records


def test_exported_deck_json_schema_matches_pydantic_model() -> None:
    schema_path = SKILLS_DIR / "four-levels-he-deck" / "references" / "deck_spec.schema.json"
    assert schema_path.is_file(), f"Missing exported schema: {schema_path}"
    loaded = json.loads(schema_path.read_text(encoding="utf-8"))
    assert loaded == DeckSpec.model_json_schema()


def test_deck_spec_accepts_all_slide_types() -> None:
    slides = [
        _valid_slide("S01", slide_type="cover"),
        _valid_slide("S02", slide_type="explanation"),
        _valid_slide(
            "S03",
            slide_type="architecture",
            level_or_topic="architecture",
            diagram_block={
                "direction": "vertical_stack",
                "nodes": [
                    {"label": "רמה 1", "api": "ChatOpenAI", "detail": "קריאה ישירה"},
                    {"label": "רמה 2", "api": "StateGraph", "detail": "תזמור מפורש"},
                ],
                "callout": "רמה גבוהה יותר אינה מבטיחה איכות.",
            },
        ),
        _valid_slide(
            "S05",
            slide_type="code_example",
            level_or_topic="level_1_building_blocks",
            is_substantive_level_slide=True,
            level_role="code_input",
            code_block={
                "code": 'COURSE_DATA = {"AI101": {"prerequisite": "Python"}}\nprint(COURSE_DATA["AI101"])',
                "depends_on": "standalone",
                "sample_input": "AI101",
                "expected_output": "{'prerequisite': 'Python'}",
                "output_type": "measured_local",
                "runnable_local": True,
                "explanation_points": ["בודקים את הקטלוג מקומית ללא מודל."],
            },
        ),
        _valid_slide(
            "S06",
            slide_type="outcome_limitation",
            level_or_topic="level_1_building_blocks",
            is_substantive_level_slide=True,
            level_role="output_limitation_usecase",
            outcome_block={
                "expected_result": "המודל מחזיר בקשת כלי והקוד מפעיל אותה.",
                "what_is_saved": "ממשק אחיד למודלים וכלים.",
                "developer_responsibility": "לולאת כלים וטיפול בשגיאות.",
                "limitation": "אין זיכרון או לולאה מובנית.",
                "best_use_case": "קריאה בודדת או חילוץ מובנה.",
            },
        ),
        _valid_slide(
            "S16",
            slide_type="comparison_table",
            level_or_topic="comparison",
            table_block={
                "headers": ["רמה", "API", "מתי לבחור"],
                "rows": [["אבני בניין", "ChatOpenAI", "משימה בודדת"]],
            },
        ),
        _valid_slide(
            "S19",
            slide_type="process_diagram",
            level_or_topic="process",
            diagram_block={
                "direction": "horizontal_flow",
                "nodes": [
                    {"label": "brief", "api": "brief.json", "detail": "קלט"},
                    {"label": "build", "api": "build_deck", "detail": "בנייה"},
                ],
            },
        ),
        _valid_slide("S21", slide_type="summary", level_or_topic="closing"),
        _valid_slide(
            "S22",
            slide_type="sources",
            level_or_topic="closing",
            table_block={
                "headers": ["מזהה", "מקור"],
                "rows": [["S1", "Lab 1"]],
            },
        ),
    ]
    deck = DeckSpec.model_validate(
        {
            "deck_title": "ארבע רמות ההפשטה",
            "deck_subtitle": "מצגת בדיקה",
            "language": "he",
            "scenario_name": "עוזר קורס (AI101 / DB201)",
            "slides": slides,
        }
    )
    assert len(deck.slides) == 9


def test_deck_spec_rejects_invalid_structures() -> None:
    # 1. Duplicate slide IDs
    with pytest.raises(ValidationError, match="Duplicate slide IDs"):
        DeckSpec.model_validate(
            {
                "deck_title": "כותרת",
                "deck_subtitle": "תת כותרת",
                "language": "he",
                "scenario_name": "עוזר קורס",
                "slides": [_valid_slide("S01"), _valid_slide("S01")],
            }
        )

    # 2. code_example missing code_block
    with pytest.raises(ValidationError, match="code_block is required"):
        DeckSpec.model_validate(
            {
                "deck_title": "כותרת",
                "deck_subtitle": "תת כותרת",
                "language": "he",
                "scenario_name": "עוזר קורס",
                "slides": [_valid_slide("S05", slide_type="code_example")],
            }
        )

    # 3. outcome_limitation missing outcome_block
    with pytest.raises(ValidationError, match="outcome_block is required"):
        DeckSpec.model_validate(
            {
                "deck_title": "כותרת",
                "deck_subtitle": "תת כותרת",
                "language": "he",
                "scenario_name": "עוזר קורס",
                "slides": [_valid_slide("S06", slide_type="outcome_limitation")],
            }
        )

    # 4. Table row column count mismatch
    with pytest.raises(ValidationError, match="expected 3"):
        DeckSpec.model_validate(
            {
                "deck_title": "כותרת",
                "deck_subtitle": "תת כותרת",
                "language": "he",
                "scenario_name": "עוזר קורס",
                "slides": [
                    _valid_slide(
                        "S16",
                        slide_type="comparison_table",
                        table_block={"headers": ["A", "B", "C"], "rows": [["only_two", "cols"]]},
                    )
                ],
            }
        )

    # 5. Cover/intro divider marked as substantive level slide must be rejected
    with pytest.raises(ValidationError, match="is_substantive_level_slide=True"):
        DeckSpec.model_validate(
            {
                "deck_title": "כותרת",
                "deck_subtitle": "תת כותרת",
                "language": "he",
                "scenario_name": "עוזר קורס",
                "slides": [
                    _valid_slide(
                        "S01",
                        slide_type="cover",
                        level_or_topic="intro",
                        is_substantive_level_slide=True,
                        level_role="other",
                    )
                ],
            }
        )

    # 6. Invalid output_type value
    with pytest.raises(ValidationError):
        DeckSpec.model_validate(
            {
                "deck_title": "כותרת",
                "deck_subtitle": "תת כותרת",
                "language": "he",
                "scenario_name": "עוזר קורס",
                "slides": [
                    _valid_slide(
                        "S05",
                        slide_type="code_example",
                        code_block={
                            "code": "x = 1 + 1\nprint(x)",
                            "depends_on": "standalone",
                            "sample_input": "1+1",
                            "expected_output": "2",
                            "output_type": "guessed_output",
                            "runnable_local": False,
                        },
                    )
                ],
            }
        )


def test_word_counter_handles_hebrew_and_english_notes() -> None:
    sample = "בשקופית זו מסבירים כיצד StateGraph שומר מצב בין צמתים ומבצע ניתוב מותנה."
    assert count_words(sample) == 12
