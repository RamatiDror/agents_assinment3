"""Acceptance tests for the Deep Agent-generated final_outline.json, PPTX, execution trace, and offline rebuild."""

from __future__ import annotations

import ast
import json
from pathlib import Path

from scripts.rebuild_local import rebuild_and_verify_offline
from src.config import DELIVERABLES_DIR, REPORTS_DIR, WORKSPACE_DIR
from src.schema import load_deck_spec
from src.validator import _execute_local_snippet, validate_deck

FINAL_OUTLINE = DELIVERABLES_DIR / "final_outline.json"
FINAL_PPTX = DELIVERABLES_DIR / "four_levels_presentation.pptx"
TRACE_JSON = REPORTS_DIR / "execution_trace.json"
FINAL_VAL_JSON = REPORTS_DIR / "final_validation_report.json"


def test_final_outline_code_snippets_syntax_and_local_execution() -> None:
    assert FINAL_OUTLINE.is_file(), "Missing deliverables/final_outline.json"
    spec = load_deck_spec(FINAL_OUTLINE)
    assert 20 <= len(spec.slides) <= 24

    code_slides = [s for s in spec.slides if s.code_block is not None]
    assert len(code_slides) >= 4, "Expected code examples across all 4 abstraction levels"

    local_run_count = 0
    for slide in code_slides:
        cb = slide.code_block
        assert cb is not None
        # Every Python snippet must parse cleanly with zero SyntaxError
        ast.parse(cb.code)
        if cb.runnable_local:
            local_run_count += 1
            run_res = _execute_local_snippet(slide.id, cb.code, cb.expected_output)
            assert run_res.passed is True, f"Local snippet {slide.id} failed: {run_res.stderr}"

    assert local_run_count >= 2, "Expected at least 2 runnable_local=True examples (Level 1 and Level 2)"


def test_final_deliverable_passes_all_deterministic_checks_with_trace() -> None:
    assert FINAL_PPTX.is_file(), "Missing deliverables/four_levels_presentation.pptx"
    assert TRACE_JSON.is_file(), "Missing deliverables/reports/execution_trace.json"
    assert FINAL_VAL_JSON.is_file(), "Missing deliverables/reports/final_validation_report.json"

    trace_doc = json.loads(TRACE_JSON.read_text(encoding="utf-8"))
    summary = trace_doc["summary"]
    proofs = summary["proofs"]

    assert summary["final_status"] == "SUCCESS"
    assert proofs["skill_read_verified"] is True
    assert proofs["brief_read_verified"] is True
    assert proofs["sources_read_verified"] is True
    assert proofs["outline_written_verified"] is True
    assert proofs["build_deck_called_verified"] is True

    # Ensure zero leaked secrets or raw user home directory in sanitized trace
    trace_raw = TRACE_JSON.read_text(encoding="utf-8")
    assert "sk-or-v1-" not in trace_raw
    assert "sk-proj-" not in trace_raw
    assert str(Path.home()) not in trace_raw

    report = validate_deck(
        spec_path=FINAL_OUTLINE,
        pptx_path=FINAL_PPTX,
        brief_path=WORKSPACE_DIR / "brief.json",
        sources_path=WORKSPACE_DIR / "sources.json",
        trace_events=trace_doc["events"],
    )
    assert report.passed is True, report.repair_feedback()
    assert report.error_count == 0


def test_offline_zero_llm_rebuild_reproduces_valid_deck(tmp_path: Path) -> None:
    out_pptx = tmp_path / "offline_rebuilt.pptx"
    ok, payload = rebuild_and_verify_offline(FINAL_OUTLINE, out_pptx)
    assert ok is True, payload.get("errors")
    assert payload["validation_passed"] is True
    assert payload["slide_count"] == 22
    assert payload["error_count"] == 0
    assert out_pptx.is_file()
