"""Deterministic acceptance validator for outline specs, generated PPTX files, and execution traces.

Deterministic checks are the authoritative acceptance gate for Assignment 3:
- Model feedback (e.g., verdict=True) alone NEVER proves a valid PPTX or proper Hebrew RTL.
- All checks run deterministically in Python without any LLM calls.

Validation categories:
1. coverage       — 20-24 slides, unique IDs, all 4 levels with >=3 substantive slides & required roles,
                    mandatory meta slides, template diversity, and consistent Course Assistant scenario.
2. completeness   — non-empty verified source_ids, 20-60 word explanatory speaker notes (not bare URLs),
                    zero TODO/placeholder markers, Python AST syntax check, and isolated local execution
                    of runnable_local=True code snippets.
3. file_integrity — reopen PPTX with python-pptx, verify slide count, titles, code text, and speaker notes.
4. layout_rtl     — shape bounds, primary-box non-overlap, Hebrew RTL OpenXML (rtl='1' + alignment),
                    Python code LTR monospace (rtl='0', algn='l', Consolas), RTL tables, font minimums,
                    and overflow density checks.
5. skill_evidence — optional trace check proving four-levels-he-deck/SKILL.md was actually read via backend.

Original module authored for Assignment 3. All code and comments are in English.
"""

from __future__ import annotations

import ast
import json
import os
import re
import subprocess
import sys
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any

from pptx import Presentation

from src.schema import (
    BriefSpec,
    DeckSpec,
    REQUIRED_ABSTRACTION_LEVELS,
    REQUIRED_LEVEL_ROLES,
    SourceRegistry,
    count_words,
    load_brief,
    load_deck_spec,
    load_sources,
)
from src.slide_kit_rtl import CODE_FONT, _extract_slide_all_text

HEBREW_CHAR_RE = re.compile(r"[\u0590-\u05FF]")
URL_RE = re.compile(r"https?://\S+")
PLACEHOLDER_RE = re.compile(
    r"(\bTODO\b|\bTBD\b|\bFIXME\b|lorem\s+ipsum|<insert[^>]*>|\bplaceholder\b)",
    re.IGNORECASE,
)

# Minimum font sizes in points enforced across slides
MIN_TITLE_PT = 22.0
MIN_BODY_PT = 10.5
MIN_CODE_PT = 10.0
MIN_TABLE_PT = 9.0
MIN_FOOTER_PT = 8.5

EMU_PER_INCH = 914400
BOUNDS_TOLERANCE_EMU = int(0.025 * EMU_PER_INCH)
OVERLAP_TOLERANCE_EMU = int(0.04 * EMU_PER_INCH)


@dataclass
class CheckIssue:
    """Single deterministic validation finding."""

    category: str
    code: str
    severity: str  # "error" | "warning"
    message: str
    slide_id: str | None = None


@dataclass
class LocalCodeRunResult:
    """Record of running one runnable_local=True snippet in an isolated subprocess."""

    slide_id: str
    passed: bool
    returncode: int
    stdout: str
    stderr: str
    expected_output: str


@dataclass
class ValidationReport:
    """Structured deterministic acceptance report for one build round."""

    passed: bool
    spec_path: str
    pptx_path: str
    slide_count: int
    error_count: int
    warning_count: int
    category_summary: dict[str, dict[str, Any]]
    issues: list[CheckIssue] = field(default_factory=list)
    local_code_runs: list[LocalCodeRunResult] = field(default_factory=list)
    deterministic_authority_note: str = (
        "Authoritative deterministic check report. Model feedback (verdict=True) alone "
        "does not prove valid PPTX structure, code syntax, or Hebrew RTL rendering."
    )

    def to_dict(self) -> dict[str, Any]:
        return {
            "passed": self.passed,
            "spec_path": self.spec_path,
            "pptx_path": self.pptx_path,
            "slide_count": self.slide_count,
            "error_count": self.error_count,
            "warning_count": self.warning_count,
            "category_summary": self.category_summary,
            "issues": [asdict(i) for i in self.issues],
            "local_code_runs": [asdict(r) for r in self.local_code_runs],
            "deterministic_authority_note": self.deterministic_authority_note,
        }

    def to_markdown(self) -> str:
        status_str = "PASSED" if self.passed else "FAILED"
        lines = [
            f"# Deterministic Validation Report — {status_str}",
            "",
            f"- **Spec:** `{self.spec_path}`",
            f"- **PPTX:** `{self.pptx_path}`",
            f"- **Slides:** `{self.slide_count}`",
            f"- **Errors:** `{self.error_count}` | **Warnings:** `{self.warning_count}`",
            "",
            "## Category Summary",
            "",
            "| Category | Status | Errors | Warnings |",
            "| :--- | :---: | :---: | :---: |",
        ]
        for cat, stats in self.category_summary.items():
            cat_status = "PASS" if stats["errors"] == 0 else "FAIL"
            lines.append(f"| `{cat}` | {cat_status} | {stats['errors']} | {stats['warnings']} |")

        if self.local_code_runs:
            lines.extend(["", "## Local Runnable Code Checks (Zero-LLM)", ""])
            for run in self.local_code_runs:
                flag = "PASS" if run.passed else "FAIL"
                preview = run.stdout.strip().replace("\n", " | ")[:140]
                lines.append(f"- Slide `{run.slide_id}`: **{flag}** (rc={run.returncode}) — stdout: `{preview}`")

        if self.issues:
            lines.extend(["", "## Issues Detected", ""])
            for issue in self.issues:
                sid = f"[{issue.slide_id}] " if issue.slide_id else ""
                lines.append(
                    f"- **({issue.severity.upper()})** `{issue.category}/{issue.code}` {sid}{issue.message}"
                )
        else:
            lines.extend(["", "No errors or warnings detected."])

        lines.extend(["", f"> {self.deterministic_authority_note}", ""])
        return "\n".join(lines)

    def repair_feedback(self, max_items: int = 25) -> str:
        """Render a concise error-only checklist suitable for feeding into a bounded repair round."""
        errors = [i for i in self.issues if i.severity == "error"]
        if not errors:
            return "All deterministic validation checks passed."
        lines = [f"Deterministic validation failed with {len(errors)} error(s). Fix ONLY these items:"]
        for idx, err in enumerate(errors[:max_items], start=1):
            sid = f"[Slide {err.slide_id}] " if err.slide_id else ""
            lines.append(f"{idx}. ({err.category}/{err.code}) {sid}{err.message}")
        if len(errors) > max_items:
            lines.append(f"... and {len(errors) - max_items} additional error(s).")
        return "\n".join(lines)


def _check_coverage(spec: DeckSpec, brief: BriefSpec, issues: list[CheckIssue]) -> None:
    n = len(spec.slides)
    if not (brief.min_slides <= n <= brief.max_slides):
        issues.append(
            CheckIssue(
                category="coverage",
                code="SLIDE_COUNT_OUT_OF_RANGE",
                severity="error",
                message=f"Deck has {n} slides; required range is {brief.min_slides}-{brief.max_slides}.",
            )
        )

    # Check 4 abstraction levels and >=3 substantive content slides + 3 required roles per level
    for level in REQUIRED_ABSTRACTION_LEVELS:
        level_slides = [
            s for s in spec.slides if s.level_or_topic == level and s.is_substantive_level_slide
        ]
        if len(level_slides) == 0:
            issues.append(
                CheckIssue(
                    category="coverage",
                    code="MISSING_REQUIRED_LEVEL",
                    severity="error",
                    message=f"Required abstraction level '{level}' has 0 substantive content slides.",
                )
            )
        elif len(level_slides) < brief.min_substantive_slides_per_level:
            issues.append(
                CheckIssue(
                    category="coverage",
                    code="INSUFFICIENT_LEVEL_SLIDES",
                    severity="error",
                    message=(
                        f"Level '{level}' has {len(level_slides)} substantive slide(s); "
                        f"at least {brief.min_substantive_slides_per_level} are required."
                    ),
                )
            )
        present_roles = {s.level_role for s in level_slides}
        missing_roles = [r for r in REQUIRED_LEVEL_ROLES if r not in present_roles]
        if missing_roles:
            issues.append(
                CheckIssue(
                    category="coverage",
                    code="MISSING_LEVEL_ROLES",
                    severity="error",
                    message=f"Level '{level}' is missing required slide role(s): {missing_roles}.",
                )
            )

    # Check mandatory framing/meta slides
    slide_types = {s.slide_type for s in spec.slides}
    topics = {s.level_or_topic for s in spec.slides}
    required_meta_types = [
        ("cover", "Missing cover slide."),
        ("architecture", "Missing architecture diagram slide."),
        ("comparison_table", "Missing 4-level comparison table slide."),
        ("process_diagram", "Missing creation-process diagram slide."),
        ("summary", "Missing summary slide."),
        ("sources", "Missing sources slide."),
    ]
    for stype, msg in required_meta_types:
        if stype not in slide_types:
            issues.append(CheckIssue("coverage", "MISSING_REQUIRED_SLIDE_TYPE", "error", msg))

    if "intro" not in topics or not any(
        s.level_or_topic == "intro" and s.slide_type == "explanation" for s in spec.slides
    ):
        issues.append(
            CheckIssue(
                "coverage",
                "MISSING_OBJECTIVES_SLIDE",
                "error",
                "Missing learning objectives / scenario explanation slide (level_or_topic='intro', slide_type='explanation').",
            )
        )

    # Template diversity check (minimum 3 core families: explanation, code_example, comparison/diagram)
    if len(slide_types) < 5:
        issues.append(
            CheckIssue(
                "coverage",
                "LOW_TEMPLATE_VARIETY",
                "error",
                f"Deck uses only {len(slide_types)} slide_type template(s); expected varied templates.",
            )
        )

    # Consistent Course Assistant scenario check across abstraction levels
    levels_with_scenario = set()
    for s in spec.slides:
        if s.level_or_topic in REQUIRED_ABSTRACTION_LEVELS:
            blob = json.dumps(s.model_dump(), ensure_ascii=False)
            if any(tok in blob for tok in ("AI101", "DB201", "course_lookup", "COURSE_DATA", "study_guide")):
                levels_with_scenario.add(s.level_or_topic)
    if len(levels_with_scenario) < 4:
        missing_sc = sorted(set(REQUIRED_ABSTRACTION_LEVELS) - levels_with_scenario)
        issues.append(
            CheckIssue(
                "coverage",
                "INCONSISTENT_SCENARIO",
                "error",
                f"Shared Course Assistant scenario (AI101/DB201/course_lookup/study_guide) missing in levels: {missing_sc}.",
            )
        )


def _execute_local_snippet(slide_id: str, code: str, expected_output: str) -> LocalCodeRunResult:
    """Execute a runnable_local=True Python snippet in an isolated subprocess with no API keys."""
    clean_env = {
        k: v
        for k, v in os.environ.items()
        if not any(secret in k.upper() for secret in ("API_KEY", "ROUTER", "TOKEN", "SECRET"))
    }
    clean_env["PYTHONIOENCODING"] = "utf-8"

    try:
        proc = subprocess.run(
            [sys.executable, "-c", code],
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=20,
            env=clean_env,
        )
    except subprocess.TimeoutExpired as exc:
        return LocalCodeRunResult(
            slide_id=slide_id,
            passed=False,
            returncode=-1,
            stdout="",
            stderr=f"Execution timed out after {exc.timeout}s",
            expected_output=expected_output,
        )

    stdout = proc.stdout.strip()
    stderr = proc.stderr.strip()

    # Check return code == 0 and verify non-trivial output matches expected_output tokens when stdout is expected
    passed = proc.returncode == 0
    if passed and expected_output.strip():
        # Extract meaningful alphanumeric tokens (e.g., AI101, Python, AI Engineering, Unknown course)
        key_tokens = [
            tok for tok in re.findall(r"[A-Za-z0-9_]{3,}", expected_output)
            if tok.lower() not in {"dict", "list", "str", "none", "true", "false"}
        ]
        if key_tokens and stdout:
            matched = any(tok in stdout for tok in key_tokens)
            if not matched:
                passed = False
                stderr = (
                    stderr + f"\nExpected output token from {key_tokens[:5]} not found in stdout: {stdout!r}"
                ).strip()
        elif not stdout:
            # Allow assert-only snippets only if expected_output doesn't claim printed values,
            # otherwise require non-empty stdout
            if "assert" not in code:
                passed = False
                stderr = (stderr + "\nSnippet produced empty stdout.").strip()

    return LocalCodeRunResult(
        slide_id=slide_id,
        passed=passed,
        returncode=proc.returncode,
        stdout=stdout,
        stderr=stderr,
        expected_output=expected_output,
    )


def _check_completeness(
    spec: DeckSpec,
    brief: BriefSpec,
    sources: SourceRegistry,
    issues: list[CheckIssue],
    local_runs: list[LocalCodeRunResult],
) -> None:
    valid_source_ids = sources.id_set()
    min_words = brief.speaker_notes_word_range.min
    max_words = brief.speaker_notes_word_range.max
    local_runnable_count = 0

    for slide in spec.slides:
        # 1. Source ID verification
        unknown_ids = [sid for sid in slide.source_ids if sid not in valid_source_ids]
        if unknown_ids:
            issues.append(
                CheckIssue(
                    "completeness",
                    "UNKNOWN_SOURCE_ID",
                    "error",
                    f"Unknown source_id(s) not present in sources.json: {unknown_ids}.",
                    slide_id=slide.id,
                )
            )

        # 2. Placeholder / TODO check across all slide prose fields
        slide_blob = json.dumps(
            {
                "title": slide.title,
                "subtitle": slide.subtitle,
                "bullets": slide.bullets,
                "cards": [c.model_dump() for c in slide.cards],
                "outcome_block": slide.outcome_block.model_dump() if slide.outcome_block else None,
                "table_block": slide.table_block.model_dump() if slide.table_block else None,
                "diagram_block": slide.diagram_block.model_dump() if slide.diagram_block else None,
                "speaker_notes": slide.speaker_notes,
            },
            ensure_ascii=False,
        )
        ph_match = PLACEHOLDER_RE.search(slide_blob)
        if ph_match:
            issues.append(
                CheckIssue(
                    "completeness",
                    "PLACEHOLDER_FOUND",
                    "error",
                    f"Unfinished placeholder token {ph_match.group(0)!r} found in final slide content.",
                    slide_id=slide.id,
                )
            )

        # 3. Speaker notes check (content slides must be 20-60 words and not bare URLs)
        notes = slide.speaker_notes.strip()
        notes_without_urls = URL_RE.sub("", notes).strip()
        word_count = count_words(notes)
        prose_words = count_words(notes_without_urls)

        if prose_words == 0 or (URL_RE.search(notes) and prose_words < 8):
            issues.append(
                CheckIssue(
                    "completeness",
                    "SPEAKER_NOTES_URL_ONLY_OR_EMPTY",
                    "error",
                    f"Speaker notes contain only {prose_words} non-URL word(s); bare URLs are not valid speaker notes.",
                    slide_id=slide.id,
                )
            )
        elif slide.slide_type != "cover":
            if word_count < min_words or word_count > max_words:
                issues.append(
                    CheckIssue(
                        "completeness",
                        "SPEAKER_NOTES_WORD_COUNT",
                        "error",
                        f"Speaker notes have {word_count} words; required range for content slides is {min_words}-{max_words}.",
                        slide_id=slide.id,
                    )
                )

        # 4. Code AST syntax check + isolated execution of runnable_local=True snippets
        if slide.code_block is not None:
            cb = slide.code_block
            code_ph = PLACEHOLDER_RE.search(cb.code)
            if code_ph:
                issues.append(
                    CheckIssue(
                        "completeness",
                        "CODE_PLACEHOLDER_FOUND",
                        "error",
                        f"Placeholder token {code_ph.group(0)!r} found inside Python code snippet.",
                        slide_id=slide.id,
                    )
                )
            try:
                ast.parse(cb.code)
                syntax_ok = True
            except SyntaxError as exc:
                syntax_ok = False
                issues.append(
                    CheckIssue(
                        "completeness",
                        "PYTHON_SYNTAX_ERROR",
                        "error",
                        f"Python code snippet has SyntaxError on line {exc.lineno}: {exc.msg}",
                        slide_id=slide.id,
                    )
                )

            if cb.runnable_local:
                local_runnable_count += 1
                if syntax_ok:
                    run_res = _execute_local_snippet(slide.id, cb.code, cb.expected_output)
                    local_runs.append(run_res)
                    if not run_res.passed:
                        issues.append(
                            CheckIssue(
                                "completeness",
                                "LOCAL_CODE_EXECUTION_FAILED",
                                "error",
                                f"runnable_local snippet failed (rc={run_res.returncode}): {run_res.stderr[:240]}",
                                slide_id=slide.id,
                            )
                        )
                    if cb.output_type != "measured_local":
                        issues.append(
                            CheckIssue(
                                "completeness",
                                "OUTPUT_TYPE_MISMATCH",
                                "error",
                                "Snippet marked runnable_local=True must use output_type='measured_local'.",
                                slide_id=slide.id,
                            )
                        )

    if local_runnable_count == 0:
        issues.append(
            CheckIssue(
                "completeness",
                "NO_RUNNABLE_LOCAL_EXAMPLES",
                "error",
                "At least one local Python example (runnable_local=True, output_type='measured_local') is required.",
            )
        )


def _check_file_integrity(spec: DeckSpec, pptx_path: Path, issues: list[CheckIssue]) -> Presentation | None:
    if not pptx_path.is_file():
        issues.append(
            CheckIssue(
                "file_integrity",
                "PPTX_NOT_FOUND",
                "error",
                f"Expected PPTX file does not exist: {pptx_path}",
            )
        )
        return None

    try:
        prs = Presentation(str(pptx_path))
    except Exception as exc:
        issues.append(
            CheckIssue(
                "file_integrity",
                "PPTX_CORRUPT",
                "error",
                f"Failed to reopen PPTX file with python-pptx: {exc}",
            )
        )
        return None

    if len(prs.slides) != len(spec.slides):
        issues.append(
            CheckIssue(
                "file_integrity",
                "SLIDE_COUNT_MISMATCH",
                "error",
                f"PPTX has {len(prs.slides)} slides, but outline JSON specifies {len(spec.slides)}.",
            )
        )
        return prs

    for idx, expected_slide in enumerate(spec.slides):
        actual_slide = prs.slides[idx]
        slide_text = _extract_slide_all_text(actual_slide)
        if expected_slide.title.strip() not in slide_text:
            issues.append(
                CheckIssue(
                    "file_integrity",
                    "TITLE_MISSING_IN_PPTX",
                    "error",
                    f"Slide title {expected_slide.title!r} not found in rendered PPTX slide.",
                    slide_id=expected_slide.id,
                )
            )
        actual_notes = actual_slide.notes_slide.notes_text_frame.text.strip()
        if expected_slide.speaker_notes.strip() != actual_notes:
            issues.append(
                CheckIssue(
                    "file_integrity",
                    "NOTES_MISMATCH_IN_PPTX",
                    "error",
                    "Speaker notes in PPTX do not match outline JSON.",
                    slide_id=expected_slide.id,
                )
            )
        if expected_slide.code_block is not None:
            first_code_line = next(
                (ln.strip() for ln in expected_slide.code_block.code.splitlines() if ln.strip()),
                "",
            )
            if first_code_line and first_code_line not in slide_text:
                issues.append(
                    CheckIssue(
                        "file_integrity",
                        "CODE_MISSING_IN_PPTX",
                        "error",
                        f"Code snippet line {first_code_line!r} not found in rendered PPTX slide.",
                        slide_id=expected_slide.id,
                    )
                )

    return prs


def _boxes_overlap(a: tuple[int, int, int, int], b: tuple[int, int, int, int]) -> bool:
    ax1, ay1, ax2, ay2 = a
    bx1, by1, bx2, by2 = b
    x_overlap = min(ax2, bx2) - max(ax1, bx1)
    y_overlap = min(ay2, by2) - max(ay1, by1)
    return x_overlap > OVERLAP_TOLERANCE_EMU and y_overlap > OVERLAP_TOLERANCE_EMU


def _is_primary_container_shape(name: str) -> bool:
    """Identify sibling top-level content containers whose bounding boxes must not overlap."""
    if name in {"content_table", "code_body_bg", "code_input_bg", "content_output_bg", "content_axis_bg", "content_result_bg"}:
        return True
    if re.fullmatch(r"content_(card|layer|step)_\d+_bg", name):
        return True
    if re.fullmatch(r"content_bullet_card_\d+", name):
        return True
    if name in {"content_saved_bg", "content_dev_duty_bg", "content_limitation_bg", "content_use_case_bg"}:
        return True
    if name in {"content_takeaway_bg", "content_arch_callout_bg", "content_proc_callout_bg", "content_table_note_bg"}:
        return True
    return False


def _min_font_for_shape(shape_name: str, is_table: bool = False) -> float:
    if is_table:
        return MIN_TABLE_PT
    if shape_name in {"header_title", "content_cover_title"}:
        return MIN_TITLE_PT
    if shape_name.startswith("footer_"):
        return MIN_FOOTER_PT
    if shape_name.startswith("code_"):
        return MIN_CODE_PT
    if "badge" in shape_name or shape_name == "header_slide_id":
        return 10.0
    return MIN_BODY_PT


def _check_layout_and_rtl(spec: DeckSpec, prs: Presentation, issues: list[CheckIssue]) -> None:
    slide_w = int(prs.slide_width)
    slide_h = int(prs.slide_height)

    for idx, slide in enumerate(prs.slides):
        slide_spec = spec.slides[idx] if idx < len(spec.slides) else None
        sid = slide_spec.id if slide_spec else f"slide_{idx + 1}"

        primary_boxes: list[tuple[str, tuple[int, int, int, int]]] = []

        for shape in slide.shapes:
            left = int(shape.left)
            top = int(shape.top)
            right = left + int(shape.width)
            bottom = top + int(shape.height)

            # 1. Slide boundary containment check
            if (
                left < -BOUNDS_TOLERANCE_EMU
                or top < -BOUNDS_TOLERANCE_EMU
                or right > slide_w + BOUNDS_TOLERANCE_EMU
                or bottom > slide_h + BOUNDS_TOLERANCE_EMU
            ):
                issues.append(
                    CheckIssue(
                        "layout_rtl",
                        "SHAPE_OUT_OF_BOUNDS",
                        "error",
                        (
                            f"Shape '{shape.name}' exceeds slide bounds "
                            f"(left={left/EMU_PER_INCH:.2f}\", top={top/EMU_PER_INCH:.2f}\", "
                            f"right={right/EMU_PER_INCH:.2f}\", bottom={bottom/EMU_PER_INCH:.2f}\")."
                        ),
                        slide_id=sid,
                    )
                )

            if _is_primary_container_shape(shape.name):
                primary_boxes.append((shape.name, (left, top, right, bottom)))

            # 2. Text frame RTL/LTR & font threshold checks
            if shape.has_text_frame:
                is_code_box = shape.name.startswith("code_") and shape.name != "code_input_title"
                min_pt = _min_font_for_shape(shape.name)
                allow_center = (
                    "badge" in shape.name
                    or "axis" in shape.name
                    or shape.name.endswith("_num")
                    or shape.name.endswith("_api_bg")
                )
                allow_left_label = shape.name in {"header_slide_id", "footer_page_num"}

                for para in shape.text_frame.paragraphs:
                    txt = para.text.strip()
                    if not txt:
                        continue
                    pPr = para._p.pPr
                    rtl_attr = pPr.get("rtl") if pPr is not None else None
                    algn_attr = pPr.get("algn") if pPr is not None else None

                    if is_code_box:
                        if rtl_attr != "0" or algn_attr != "l":
                            issues.append(
                                CheckIssue(
                                    "layout_rtl",
                                    "CODE_NOT_LTR",
                                    "error",
                                    f"Code shape '{shape.name}' must set rtl='0' and algn='l' (got rtl={rtl_attr!r}, algn={algn_attr!r}).",
                                    slide_id=sid,
                                )
                            )
                    elif HEBREW_CHAR_RE.search(txt):
                        if rtl_attr != "1":
                            issues.append(
                                CheckIssue(
                                    "layout_rtl",
                                    "HEBREW_MISSING_RTL",
                                    "error",
                                    f"Hebrew text in shape '{shape.name}' is missing OpenXML rtl='1' (got rtl={rtl_attr!r}).",
                                    slide_id=sid,
                                )
                            )
                        allowed_aligns = {"r", "ctr"} if allow_center else {"r"}
                        if not allow_left_label and algn_attr not in allowed_aligns:
                            issues.append(
                                CheckIssue(
                                    "layout_rtl",
                                    "HEBREW_WRONG_ALIGNMENT",
                                    "error",
                                    f"Hebrew text in shape '{shape.name}' must be right-aligned (got algn={algn_attr!r}).",
                                    slide_id=sid,
                                )
                            )

                    for run in para.runs:
                        if not run.text.strip():
                            continue
                        if is_code_box and run.font.name != CODE_FONT:
                            issues.append(
                                CheckIssue(
                                    "layout_rtl",
                                    "CODE_NOT_MONOSPACE",
                                    "error",
                                    f"Code run in '{shape.name}' uses font {run.font.name!r}, expected {CODE_FONT!r}.",
                                    slide_id=sid,
                                )
                            )
                        if run.font.size is not None:
                            pt_val = run.font.size.pt
                            if pt_val < min_pt - 0.05:
                                issues.append(
                                    CheckIssue(
                                        "layout_rtl",
                                        "FONT_BELOW_MINIMUM",
                                        "error",
                                        f"Text in '{shape.name}' has font size {pt_val:.1f}pt below minimum {min_pt:.1f}pt.",
                                        slide_id=sid,
                                    )
                                )

            # 3. Table RTL and font checks
            if shape.has_table:
                tbl = shape.table
                tblPr = tbl._tbl.tblPr
                if tblPr is None or tblPr.get("rtl") != "1":
                    issues.append(
                        CheckIssue(
                            "layout_rtl",
                            "TABLE_MISSING_RTL",
                            "error",
                            f"Table '{shape.name}' is missing OpenXML tblPr rtl='1'.",
                            slide_id=sid,
                        )
                    )
                for r_idx, row in enumerate(tbl.rows):
                    for c_idx, cell in enumerate(row.cells):
                        for para in cell.text_frame.paragraphs:
                            txt = para.text.strip()
                            if not txt:
                                continue
                            if HEBREW_CHAR_RE.search(txt):
                                pPr = para._p.pPr
                                if pPr is None or pPr.get("rtl") != "1":
                                    issues.append(
                                        CheckIssue(
                                            "layout_rtl",
                                            "TABLE_CELL_MISSING_RTL",
                                            "error",
                                            f"Hebrew table cell ({r_idx},{c_idx}) is missing rtl='1'.",
                                            slide_id=sid,
                                        )
                                    )
                            for run in para.runs:
                                if run.text.strip() and run.font.size is not None and run.font.size.pt < MIN_TABLE_PT - 0.05:
                                    issues.append(
                                        CheckIssue(
                                            "layout_rtl",
                                            "FONT_BELOW_MINIMUM",
                                            "error",
                                            f"Table cell ({r_idx},{c_idx}) font {run.font.size.pt:.1f}pt < {MIN_TABLE_PT:.1f}pt.",
                                            slide_id=sid,
                                        )
                                    )

        # 4. Pairwise non-overlap check among top-level content containers
        for i in range(len(primary_boxes)):
            for j in range(i + 1, len(primary_boxes)):
                name_a, box_a = primary_boxes[i]
                name_b, box_b = primary_boxes[j]
                if _boxes_overlap(box_a, box_b):
                    issues.append(
                        CheckIssue(
                            "layout_rtl",
                            "CONTENT_SHAPES_OVERLAP",
                            "error",
                            f"Primary content containers '{name_a}' and '{name_b}' overlap.",
                            slide_id=sid,
                        )
                    )

        # 5. Content density / overflow prevention checks (from spec)
        if slide_spec is not None:
            if len(slide_spec.title) > 68:
                issues.append(
                    CheckIssue(
                        "layout_rtl",
                        "TITLE_TOO_LONG",
                        "warning",
                        f"Slide title length {len(slide_spec.title)} chars may wrap awkwardly (target <= 54).",
                        slide_id=sid,
                    )
                )
            if slide_spec.code_block is not None:
                code_lines = slide_spec.code_block.code.splitlines()
                if len(code_lines) > 20:
                    issues.append(
                        CheckIssue(
                            "layout_rtl",
                            "CODE_TOO_MANY_LINES",
                            "error",
                            f"Code block has {len(code_lines)} lines (max 20 to avoid vertical clipping).",
                            slide_id=sid,
                        )
                    )
                longest = max((len(ln) for ln in code_lines), default=0)
                if longest > 100:
                    issues.append(
                        CheckIssue(
                            "layout_rtl",
                            "CODE_LINE_TOO_WIDE",
                            "error",
                            f"Code block has a {longest}-char line (max 100 chars/line to prevent wrapping/clipping).",
                            slide_id=sid,
                        )
                    )
                elif longest > 86:
                    issues.append(
                        CheckIssue(
                            "layout_rtl",
                            "CODE_LINE_TOO_WIDE",
                            "warning",
                            f"Code block has a {longest}-char line (target <= 86 for single-line Consolas clarity).",
                            slide_id=sid,
                        )
                    )
            for bullet in slide_spec.bullets:
                if count_words(bullet) > 38:
                    issues.append(
                        CheckIssue(
                            "layout_rtl",
                            "WALL_OF_TEXT_BULLET",
                            "error",
                            f"Bullet has {count_words(bullet)} words (max 38; avoid long paragraph slides).",
                            slide_id=sid,
                        )
                    )


def _check_skill_trace(trace_events: list[dict[str, Any]], issues: list[CheckIssue]) -> None:
    read_skill_hits = [
        ev
        for ev in trace_events
        if ev.get("event_type") == "tool_call"
        and ev.get("tool_name") == "read_file"
        and "four-levels-he-deck/SKILL.md" in str(ev.get("args", ""))
    ]
    if not read_skill_hits:
        issues.append(
            CheckIssue(
                "skill_evidence",
                "SKILL_NOT_READ_IN_TRACE",
                "error",
                "Execution trace does not contain a read_file call on '/skills/four-levels-he-deck/SKILL.md'.",
            )
        )


def validate_deck(
    spec_path: Path,
    pptx_path: Path,
    brief_path: Path,
    sources_path: Path,
    trace_events: list[dict[str, Any]] | None = None,
) -> ValidationReport:
    """Run all deterministic acceptance checks and return a structured ValidationReport."""
    brief = load_brief(brief_path)
    sources = load_sources(sources_path)
    spec = load_deck_spec(spec_path)

    issues: list[CheckIssue] = []
    local_runs: list[LocalCodeRunResult] = []

    _check_coverage(spec, brief, issues)
    _check_completeness(spec, brief, sources, issues, local_runs)
    prs = _check_file_integrity(spec, pptx_path, issues)
    if prs is not None:
        _check_layout_and_rtl(spec, prs, issues)
    if trace_events is not None:
        _check_skill_trace(trace_events, issues)

    categories = ["coverage", "completeness", "file_integrity", "layout_rtl"]
    if trace_events is not None:
        categories.append("skill_evidence")

    cat_summary: dict[str, dict[str, Any]] = {}
    for cat in categories:
        cat_issues = [i for i in issues if i.category == cat]
        cat_summary[cat] = {
            "errors": sum(1 for i in cat_issues if i.severity == "error"),
            "warnings": sum(1 for i in cat_issues if i.severity == "warning"),
        }

    error_count = sum(1 for i in issues if i.severity == "error")
    warning_count = sum(1 for i in issues if i.severity == "warning")

    return ValidationReport(
        passed=(error_count == 0),
        spec_path=str(spec_path),
        pptx_path=str(pptx_path),
        slide_count=len(spec.slides),
        error_count=error_count,
        warning_count=warning_count,
        category_summary=cat_summary,
        issues=issues,
        local_code_runs=local_runs,
    )
