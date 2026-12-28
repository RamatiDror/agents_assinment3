"""Pydantic v2 schemas for brief.json, sources.json, and structured multi-slide deck outlines.

Original module authored for Assignment 3. All code and comments are in English.
"""

from __future__ import annotations

import json
import re
from pathlib import Path
from typing import Any, Literal

from pydantic import BaseModel, Field, field_validator, model_validator

LevelOrTopic = Literal[
    "intro",
    "architecture",
    "level_1_building_blocks",
    "level_2_orchestration",
    "level_3_agent",
    "level_4_deep_agent",
    "comparison",
    "process",
    "closing",
]

LevelRole = Literal[
    "mechanism_api",
    "code_input",
    "output_limitation_usecase",
    "other",
]

SlideType = Literal[
    "cover",
    "explanation",
    "architecture",
    "code_example",
    "outcome_limitation",
    "comparison_table",
    "process_diagram",
    "summary",
    "sources",
]

OutputType = Literal["measured_local", "illustrative_llm"]

REQUIRED_ABSTRACTION_LEVELS: tuple[LevelOrTopic, ...] = (
    "level_1_building_blocks",
    "level_2_orchestration",
    "level_3_agent",
    "level_4_deep_agent",
)

REQUIRED_LEVEL_ROLES: tuple[LevelRole, ...] = (
    "mechanism_api",
    "code_input",
    "output_limitation_usecase",
)


def count_words(text: str) -> int:
    """Count whitespace-delimited words in Hebrew/English prose."""
    tokens = re.findall(r"\S+", text.strip())
    return len(tokens)


class SourceItem(BaseModel):
    """One verified external or course source entry in workspace/sources.json."""

    source_id: str = Field(min_length=2, description="Unique source identifier, e.g. S1")
    title: str = Field(min_length=3)
    url: str = Field(min_length=8)
    source_type: str = Field(min_length=2)
    verified_date: str = Field(pattern=r"^\d{4}-\d{2}-\d{2}$")
    attribution: str = ""
    summary: str = ""

    @field_validator("url")
    @classmethod
    def _validate_url(cls, value: str) -> str:
        if not value.startswith(("https://", "http://")):
            raise ValueError("Source url must start with https:// or http://")
        return value


class SourceRegistry(BaseModel):
    """Root structure of workspace/sources.json."""

    schema_version: str
    verified_date: str = Field(pattern=r"^\d{4}-\d{2}-\d{2}$")
    provenance_notes: dict[str, str] = Field(default_factory=dict)
    sources: list[SourceItem] = Field(min_length=1)

    @model_validator(mode="after")
    def _unique_source_ids(self) -> "SourceRegistry":
        ids = [item.source_id for item in self.sources]
        if len(ids) != len(set(ids)):
            raise ValueError("Duplicate source_id found in sources.json")
        return self

    def id_set(self) -> set[str]:
        return {item.source_id for item in self.sources}


class WordRange(BaseModel):
    """Minimum and maximum word counts for speaker notes."""

    min: int = Field(ge=1)
    max: int = Field(ge=1)

    @model_validator(mode="after")
    def _check_bounds(self) -> "WordRange":
        if self.min > self.max:
            raise ValueError("WordRange min cannot exceed max")
        return self


class SharedScenarioSpec(BaseModel):
    """Consistent Course Assistant running scenario shared across all four levels."""

    name: str = Field(min_length=3)
    catalog_records: dict[str, dict[str, str]] = Field(min_length=2)
    missing_example_code: str = Field(min_length=2)
    level_4_extension: str = Field(min_length=10)


class BriefSpec(BaseModel):
    """Structured input brief read by the Deep Agent at the start of a run."""

    brief_id: str = Field(min_length=3)
    title: str = Field(min_length=5)
    target_audience: str = Field(min_length=5)
    language: Literal["he"] = "he"
    target_slide_count: int = Field(ge=20, le=24)
    min_slides: int = Field(ge=20, le=24)
    max_slides: int = Field(ge=20, le=24)
    learning_objectives: list[str] = Field(min_length=3)
    shared_scenario: SharedScenarioSpec
    required_levels: list[LevelOrTopic] = Field(min_length=4)
    min_substantive_slides_per_level: int = Field(ge=3)
    required_level_roles: list[LevelRole] = Field(min_length=3)
    required_templates: list[SlideType] = Field(min_length=3)
    speaker_notes_word_range: WordRange
    allowed_source_ids: list[str] = Field(min_length=1)
    pedagogical_guardrails: list[str] = Field(min_length=1)

    @model_validator(mode="after")
    def _validate_brief_consistency(self) -> "BriefSpec":
        if not (self.min_slides <= self.target_slide_count <= self.max_slides):
            raise ValueError("target_slide_count must lie within [min_slides, max_slides]")
        missing_levels = set(REQUIRED_ABSTRACTION_LEVELS) - set(self.required_levels)
        if missing_levels:
            raise ValueError(f"Brief missing required abstraction levels: {sorted(missing_levels)}")
        return self


class CardItem(BaseModel):
    """Compact structured card used on explanation and summary slides."""

    heading: str = Field(min_length=2)
    body: list[str] = Field(min_length=1, max_length=5)
    badge: str | None = None


class CodeExampleBlock(BaseModel):
    """Structured Python code example with explicit dependency, input, and output provenance."""

    code: str = Field(min_length=10, description="Syntactically valid Python snippet")
    depends_on: str = Field(min_length=2, description="Prerequisite code/state or 'standalone'")
    sample_input: str = Field(min_length=2)
    expected_output: str = Field(min_length=2)
    output_type: OutputType
    runnable_local: bool = False
    explanation_points: list[str] = Field(default_factory=list, max_length=4)


class OutcomeLimitationBlock(BaseModel):
    """Structured engineering analysis: result, savings, developer duties, limitation, use case."""

    expected_result: str = Field(min_length=5)
    what_is_saved: str = Field(min_length=5)
    developer_responsibility: str = Field(min_length=5)
    limitation: str = Field(min_length=5)
    best_use_case: str = Field(min_length=5)


class TableBlock(BaseModel):
    """Structured table used on comparison_table and sources slides."""

    headers: list[str] = Field(min_length=2, max_length=6)
    rows: list[list[str]] = Field(min_length=1, max_length=15)

    @model_validator(mode="after")
    def _validate_row_widths(self) -> "TableBlock":
        expected = len(self.headers)
        for idx, row in enumerate(self.rows):
            if len(row) != expected:
                raise ValueError(
                    f"Table row {idx} has {len(row)} cells, expected {expected} to match headers"
                )
        return self


class DiagramNode(BaseModel):
    """Single node inside an architecture stack or horizontal process pipeline diagram."""

    label: str = Field(min_length=2)
    api: str = ""
    detail: str = Field(min_length=2)


class DiagramBlock(BaseModel):
    """Structured vector diagram rendered via PowerPoint shapes and connectors."""

    direction: Literal["vertical_stack", "horizontal_flow"]
    nodes: list[DiagramNode] = Field(min_length=2, max_length=8)
    callout: str = ""


class SlideSpec(BaseModel):
    """Schema for a single slide in outline.json."""

    id: str = Field(min_length=2, pattern=r"^[A-Za-z0-9_-]+$")
    title: str = Field(min_length=2)
    subtitle: str = ""
    level_or_topic: LevelOrTopic
    is_substantive_level_slide: bool = False
    level_role: LevelRole = "other"
    slide_type: SlideType
    bullets: list[str] = Field(default_factory=list)
    cards: list[CardItem] = Field(default_factory=list)
    code_block: CodeExampleBlock | None = None
    outcome_block: OutcomeLimitationBlock | None = None
    table_block: TableBlock | None = None
    diagram_block: DiagramBlock | None = None
    speaker_notes: str = Field(min_length=5)
    source_ids: list[str] = Field(min_length=1)

    @model_validator(mode="after")
    def _validate_template_payload(self) -> "SlideSpec":
        # Enforce substantive level slide semantics so dividers cannot count as level content.
        if self.is_substantive_level_slide:
            if self.level_or_topic not in REQUIRED_ABSTRACTION_LEVELS:
                raise ValueError(
                    f"Slide {self.id}: is_substantive_level_slide=True requires one of {REQUIRED_ABSTRACTION_LEVELS}"
                )
            if self.level_role not in REQUIRED_LEVEL_ROLES:
                raise ValueError(
                    f"Slide {self.id}: is_substantive_level_slide=True requires level_role in {REQUIRED_LEVEL_ROLES}"
                )

        if self.slide_type == "code_example" or self.level_role == "code_input":
            if self.code_block is None:
                raise ValueError(f"Slide {self.id}: code_block is required for code_example / code_input slides")

        if self.slide_type == "outcome_limitation" or self.level_role == "output_limitation_usecase":
            if self.outcome_block is None:
                raise ValueError(
                    f"Slide {self.id}: outcome_block is required for outcome_limitation / output_limitation_usecase slides"
                )

        if self.slide_type in {"comparison_table", "sources"}:
            if self.table_block is None:
                raise ValueError(f"Slide {self.id}: table_block is required for {self.slide_type} slides")

        if self.slide_type in {"architecture", "process_diagram"}:
            if self.diagram_block is None:
                raise ValueError(f"Slide {self.id}: diagram_block is required for {self.slide_type} slides")

        if self.slide_type in {"explanation", "summary"}:
            if not self.bullets and not self.cards:
                raise ValueError(f"Slide {self.id}: explanation/summary slides require bullets or cards")

        cleaned_sources = [sid.strip() for sid in self.source_ids if sid.strip()]
        if not cleaned_sources:
            raise ValueError(f"Slide {self.id}: source_ids must contain at least one non-empty ID")
        self.source_ids = cleaned_sources
        return self


class DeckSpec(BaseModel):
    """Complete structured presentation specification produced by the Deep Agent."""

    deck_title: str = Field(min_length=3)
    deck_subtitle: str = Field(min_length=3)
    language: Literal["he"] = "he"
    scenario_name: str = Field(min_length=3)
    slides: list[SlideSpec] = Field(min_length=1)

    @model_validator(mode="after")
    def _validate_unique_slide_ids(self) -> "DeckSpec":
        seen: set[str] = set()
        dups: list[str] = []
        for slide in self.slides:
            if slide.id in seen:
                dups.append(slide.id)
            seen.add(slide.id)
        if dups:
            raise ValueError(f"Duplicate slide IDs in DeckSpec: {dups}")
        return self


def load_brief(path: Path) -> BriefSpec:
    """Load and validate workspace/brief.json."""
    return BriefSpec.model_validate_json(path.read_text(encoding="utf-8"))


def load_sources(path: Path) -> SourceRegistry:
    """Load and validate workspace/sources.json."""
    return SourceRegistry.model_validate_json(path.read_text(encoding="utf-8"))


def load_deck_spec(path: Path) -> DeckSpec:
    """Load and validate an outline JSON file into a DeckSpec."""
    return DeckSpec.model_validate_json(path.read_text(encoding="utf-8"))


def export_deck_json_schema(output_path: Path) -> dict[str, Any]:
    """Export the DeckSpec JSON Schema for Deep Agent reference and validation."""
    schema_dict = DeckSpec.model_json_schema()
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(json.dumps(schema_dict, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return schema_dict
