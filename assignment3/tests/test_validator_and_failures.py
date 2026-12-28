"""Unit and integration tests for src/validator.py and the three required deliberate failure cases."""

from __future__ import annotations

import copy
import json
from pathlib import Path

from scripts.run_failure_demos import (
    build_valid_22_slide_reference_fixture,
    run_all_failure_demos,
)
from src.config import WORKSPACE_DIR
from src.schema import load_deck_spec
from src.slide_kit_rtl import build_presentation
from src.validator import validate_deck

BRIEF_PATH = WORKSPACE_DIR / "brief.json"
SOURCES_PATH = WORKSPACE_DIR / "sources.json"


def _write_and_build(tmp_path: Path, spec_dict: dict, name: str = "deck") -> tuple[Path, Path]:
    spec_path = tmp_path / f"{name}.json"
    pptx_path = tmp_path / f"{name}.pptx"
    spec_path.write_text(json.dumps(spec_dict, indent=2, ensure_ascii=False), encoding="utf-8")
    spec = load_deck_spec(spec_path)
    build_presentation(spec, pptx_path)
    return spec_path, pptx_path


def test_validator_passes_complete_22_slide_deck_and_runs_local_code(tmp_path: Path) -> None:
    spec_dict = build_valid_22_slide_reference_fixture()
    spec_path, pptx_path = _write_and_build(tmp_path, spec_dict, "valid_22")

    trace_events = [
        {
            "event_type": "tool_call",
            "tool_name": "read_file",
            "args": {"file_path": "/skills/four-levels-he-deck/SKILL.md"},
        }
    ]
    report = validate_deck(spec_path, pptx_path, BRIEF_PATH, SOURCES_PATH, trace_events=trace_events)

    assert report.passed is True, report.repair_feedback()
    assert report.error_count == 0
    assert report.slide_count == 22
    assert len(report.local_code_runs) == 2
    assert all(r.passed for r in report.local_code_runs)
    assert "PASSED" in report.to_markdown()


def test_validator_detects_missing_skill_read_in_trace(tmp_path: Path) -> None:
    spec_path, pptx_path = _write_and_build(tmp_path, build_valid_22_slide_reference_fixture(), "no_skill")
    report = validate_deck(spec_path, pptx_path, BRIEF_PATH, SOURCES_PATH, trace_events=[])
    assert report.passed is False
    codes = {i.code for i in report.issues}
    assert "SKILL_NOT_READ_IN_TRACE" in codes


def test_validator_rejects_json_without_pptx(tmp_path: Path) -> None:
    spec_dict = build_valid_22_slide_reference_fixture()
    spec_path = tmp_path / "only_json.json"
    spec_path.write_text(json.dumps(spec_dict, indent=2, ensure_ascii=False), encoding="utf-8")

    report = validate_deck(spec_path, tmp_path / "missing.pptx", BRIEF_PATH, SOURCES_PATH)
    assert report.passed is False
    assert any(i.code == "PPTX_NOT_FOUND" for i in report.issues)


def test_validator_catches_completeness_and_code_defects(tmp_path: Path) -> None:
    bad = copy.deepcopy(build_valid_22_slide_reference_fixture())
    # Inject 5 distinct completeness defects across slides
    bad["slides"][1]["bullets"].append("TODO finish this bullet later")
    bad["slides"][2]["source_ids"] = ["S99"]
    bad["slides"][3]["speaker_notes"] = "https://docs.langchain.com/oss/python/langchain/agents"
    bad["slides"][6]["speaker_notes"] = "הערה קצרה מדי."
    bad["slides"][4]["code_block"]["code"] = "def broken(:\n    pass"
    bad["slides"][7]["code_block"]["code"] = "assert 1 == 2, 'deliberate local runtime failure'"

    spec_path, pptx_path = _write_and_build(tmp_path, bad, "bad_complete")
    report = validate_deck(spec_path, pptx_path, BRIEF_PATH, SOURCES_PATH)

    assert report.passed is False
    codes = {i.code for i in report.issues if i.severity == "error"}
    assert "PLACEHOLDER_FOUND" in codes
    assert "UNKNOWN_SOURCE_ID" in codes
    assert "SPEAKER_NOTES_URL_ONLY_OR_EMPTY" in codes
    assert "SPEAKER_NOTES_WORD_COUNT" in codes
    assert "PYTHON_SYNTAX_ERROR" in codes
    assert "LOCAL_CODE_EXECUTION_FAILED" in codes


def test_three_deliberate_failure_demos_end_to_end() -> None:
    summary_report = run_all_failure_demos()
    assert summary_report["summary"]["total_deliberate_cases"] == 3
    assert summary_report["summary"]["all_faults_caught_and_handled"] is True

    c1, c2, c3 = summary_report["cases"]
    assert c1["validator_passed_on_fault"] is False
    assert "MISSING_REQUIRED_LEVEL" in c1["detected_error_codes"]
    assert c1["remediated_passed"] is True

    assert c2["all_attempts_blocked"] is True
    assert c2["outside_file_created"] is False

    assert c3["validator_passed_on_fault"] is False
    assert "SHAPE_OUT_OF_BOUNDS" in c3["detected_error_codes"]
    assert "HEBREW_MISSING_RTL" in c3["detected_error_codes"]
    assert "FONT_BELOW_MINIMUM" in c3["detected_error_codes"]
    assert c3["remediated_passed"] is True
