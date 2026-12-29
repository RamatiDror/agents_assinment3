"""End-to-end Deep Agent orchestration pipeline with deterministic validation and bounded repair.

Workflow executed per run:
1. Initialize Deep Agent with FilesystemBackend(virtual_mode=True), skills=['/skills/'],
   sandboxed outline tools (init_outline, upsert_slides, copy_outline), @tool build_deck,
   ModelCallLimitMiddleware, and TraceRecorderMiddleware.
2. Round 0 (initial build): Host guides the Deep Agent on one continuous thread through
   focused section stages (Skill/brief/sources discovery + init_outline, then 7 batches of
   3-4 slides via upsert_slides, then build_deck) so reasoning models never overflow output
   tokens on a single monolithic 25KB tool call.
3. Host runs deterministic validate_deck(...) across all 5 categories (coverage, completeness,
   isolated local code execution, file integrity, layout/RTL/LTR, and Skill read trace evidence).
4. Bounded repair loop (at most 2 automatic repair rounds: v1, v2): feeds exact deterministic
   failures back to the Deep Agent, computes slide-level diffs between versions, and saves
   per-round reports (round_N_report.json / .md).
5. Explicit terminal status: promotes validated artifacts on SUCCESS, or returns
   FAILED_WITH_REMAINING_ISSUES with unresolved defects if limits are exhausted.

Original module authored for Assignment 3. All code and comments are in English.
"""

from __future__ import annotations

import json
import shutil
import uuid
from pathlib import Path
from typing import Any

from deepagents import create_deep_agent
from deepagents.backends import FilesystemBackend
from langchain.agents.middleware import ModelCallLimitMiddleware
from langgraph.checkpoint.memory import InMemorySaver
from pydantic import ValidationError

from src.config import (
    DELIVERABLES_DIR,
    REPORTS_DIR,
    WORKSPACE_DIR,
    get_chat_model,
    get_llm_config,
    get_run_limits,
)
from src.schema import load_deck_spec
from src.tools import make_build_deck_tool, make_outline_tools
from src.trace_logger import BudgetExceededError, TraceRecorderMiddleware, sanitize_text
from src.validator import CheckIssue, ValidationReport, validate_deck


def compute_outline_diff(prev_dict: dict[str, Any] | None, curr_dict: dict[str, Any] | None) -> dict[str, Any]:
    """Compute a concise slide-level diff between two outline JSON dictionaries."""
    if prev_dict is None or curr_dict is None:
        return {"compared": False, "note": "Initial round or unreadable JSON; no previous valid outline to diff."}

    prev_slides = {s.get("id"): s for s in prev_dict.get("slides", []) if isinstance(s, dict)}
    curr_slides = {s.get("id"): s for s in curr_dict.get("slides", []) if isinstance(s, dict)}

    added = sorted(set(curr_slides) - set(prev_slides))
    removed = sorted(set(prev_slides) - set(curr_slides))
    modified: list[dict[str, Any]] = []

    for sid in sorted(set(prev_slides) & set(curr_slides)):
        p_slide = prev_slides[sid]
        c_slide = curr_slides[sid]
        changed_fields = sorted(
            k for k in (set(p_slide.keys()) | set(c_slide.keys())) if p_slide.get(k) != c_slide.get(k)
        )
        if changed_fields:
            modified.append({"slide_id": sid, "changed_fields": changed_fields})

    return {
        "compared": True,
        "prev_slide_count": len(prev_slides),
        "curr_slide_count": len(curr_slides),
        "slides_added": added,
        "slides_removed": removed,
        "slides_modified_count": len(modified),
        "slides_modified": modified,
    }


def _safe_load_json(path: Path) -> tuple[dict[str, Any] | None, str | None]:
    if not path.is_file():
        return None, f"Outline file does not exist: {path.name}"
    try:
        return json.loads(path.read_text(encoding="utf-8")), None
    except Exception as exc:
        return None, f"Invalid JSON in {path.name}: {exc}"


def _build_pre_validation_error_report(
    spec_path: Path,
    pptx_path: Path,
    error_code: str,
    message: str,
) -> ValidationReport:
    issue = CheckIssue(
        category="file_integrity",
        code=error_code,
        severity="error",
        message=message,
    )
    return ValidationReport(
        passed=False,
        spec_path=str(spec_path),
        pptx_path=str(pptx_path),
        slide_count=0,
        error_count=1,
        warning_count=0,
        category_summary={
            "coverage": {"errors": 0, "warnings": 0},
            "completeness": {"errors": 0, "warnings": 0},
            "file_integrity": {"errors": 1, "warnings": 0},
            "layout_rtl": {"errors": 0, "warnings": 0},
            "skill_evidence": {"errors": 0, "warnings": 0},
        },
        issues=[issue],
    )


def _save_round_report(
    round_idx: int,
    report: ValidationReport,
    diff: dict[str, Any],
    agent_reply: str,
    reports_dir: Path,
) -> tuple[Path, Path]:
    reports_dir.mkdir(parents=True, exist_ok=True)
    payload = {
        "round": round_idx,
        "round_type": "initial_generation" if round_idx == 0 else f"repair_round_{round_idx}",
        "outline_diff_from_previous": diff,
        "validation": report.to_dict(),
        "agent_final_message_preview": sanitize_text(agent_reply)[:800],
    }
    json_path = reports_dir / f"round_{round_idx}_report.json"
    md_path = reports_dir / f"round_{round_idx}_report.md"
    json_path.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")

    diff_md = [
        f"# Round {round_idx} Report ({payload['round_type']})",
        "",
        "## Changes From Previous Round",
        "",
        f"```json\n{json.dumps(diff, indent=2, ensure_ascii=False)}\n```",
        "",
        report.to_markdown(),
    ]
    md_path.write_text("\n".join(diff_md), encoding="utf-8")
    return json_path, md_path


def _round_0_stage_prompts(
    outline_vpath: str,
    output_name: str,
    existing_slide_ids: set[str] | None = None,
) -> list[tuple[str, str]]:
    """Balanced section prompts on one Deep Agent thread (at most 1 code slide per batch)."""
    existing = existing_slide_ids or set()
    common_note_rule = (
        "CRITICAL RULES: Every content slide (S02-S22) MUST have 25-50 Hebrew words in speaker_notes "
        "(strictly 20-60), valid source_ids from /sources.json, Hebrew titles <=54 chars, zero TODO/placeholders, "
        "and every Python code snippet MUST be <=18 lines and <=82 chars per line."
    )
    discover_step = (
        "First call read_file in parallel on '/skills/four-levels-he-deck/SKILL.md', '/brief.json', "
        "'/sources.json', '/skills/four-levels-he-deck/references/course_api_facts.md', and "
        "'/skills/four-levels-he-deck/references/slide_schema_contract.md'.\n"
    )

    batches: list[tuple[str, list[str], str]] = [
        (
            "stage_1_init_and_S01_S03",
            ["S01", "S02", "S03"],
            f"Call init_outline(spec_path='{outline_vpath}', deck_title='ארבע רמות ההפשטה בבניית סוכני AI', "
            "deck_subtitle='מ־ChatOpenAI ו־StateGraph ועד create_agent ו־Deep Agents בתרחיש עוזר קורס', "
            "scenario_name='עוזר קורס לקטלוג מקומי (AI101 / DB201)'), then call upsert_slides on "
            f"'{outline_vpath}' with slides S01, S02, S03:\n"
            "- S01 (intro, cover, is_substantive_level_slide=false, level_role='other')\n"
            "- S02 (intro, explanation, is_substantive_level_slide=false, level_role='other'): learning goals + Course Assistant (AI101/DB201/ZZ999) with 2 cards + 1 takeaway bullet.\n"
            "- S03 (architecture, architecture, is_substantive_level_slide=false, level_role='other'): vertical_stack 4 layers (Levels 4->1) + balanced callout.\n"
            f"{common_note_rule}",
        ),
        (
            "stage_2_S04_S07",
            ["S04", "S05", "S06", "S07"],
            f"Call upsert_slides on '{outline_vpath}' with slides S04, S05, S06, S07:\n"
            "- S04 (level_1_building_blocks, is_substantive_level_slide=true, mechanism_api, explanation): ChatOpenAI, messages, @tool, bind_tools — who proposes vs executes.\n"
            "- S05 (level_1_building_blocks, is_substantive_level_slide=true, code_input, code_example): runnable_local=true, output_type='measured_local', "
            "standalone Python (<=16 lines, <=80 chars/line) defining COURSE_DATA (AI101, DB201), @tool course_lookup, invoking {'code':'ai101'}, assert prerequisite=='Python', print(result).\n"
            "- S06 (level_1_building_blocks, is_substantive_level_slide=true, output_limitation_usecase, outcome_limitation): full outcome_block.\n"
            "- S07 (level_2_orchestration, is_substantive_level_slide=true, mechanism_api, explanation): StateGraph, TypedDict State, add_messages reducer, conditional edges, ToolNode, InMemorySaver.\n"
            f"{common_note_rule}",
        ),
        (
            "stage_3_S08_S10",
            ["S08", "S09", "S10"],
            f"Call upsert_slides on '{outline_vpath}' with ONLY slides S08, S09, S10:\n"
            "- S08 (level_2_orchestration, is_substantive_level_slide=true, code_input, code_example): runnable_local=true, output_type='measured_local', "
            "standalone local LangGraph StateGraph (14-18 lines, <=82 chars/line, following course_api_facts.md compact style): LookupState(TypedDict), COURSE_DATA (AI101), lookup/ok/miss nodes, add_conditional_edges, invoke AI101, print answer ('AI Engineering: Python').\n"
            "- S09 (level_2_orchestration, is_substantive_level_slide=true, output_limitation_usecase, outcome_limitation): full outcome_block.\n"
            "- S10 (level_3_agent, is_substantive_level_slide=true, mechanism_api, explanation): create_agent loop, checkpointer memory, response_format, Middleware (@wrap_tool_call, ModelCallLimitMiddleware).\n"
            f"{common_note_rule}",
        ),
        (
            "stage_4_S11_S13",
            ["S11", "S12", "S13"],
            f"Call upsert_slides on '{outline_vpath}' with ONLY slides S11, S12, S13:\n"
            "- S11 (level_3_agent, is_substantive_level_slide=true, code_input, code_example): runnable_local=false, output_type='illustrative_llm', "
            "<=16 lines, <=80 chars/line: @wrap_tool_call on def trace_tool(req, handler): (NOT on course_lookup!), create_agent(model=llm, tools=[course_lookup], checkpointer=InMemorySaver(), middleware=[trace_tool, ModelCallLimitMiddleware(run_limit=8)], system_prompt=...) across indented lines; depends_on='llm and course_lookup from Level 1'.\n"
            "- S12 (level_3_agent, is_substantive_level_slide=true, output_limitation_usecase, outcome_limitation): full outcome_block.\n"
            "- S13 (level_4_deep_agent, is_substantive_level_slide=true, mechanism_api, explanation): create_deep_agent planning todos, FilesystemBackend(virtual_mode=True) vs StateBackend/StoreBackend, Skills (SKILL.md), sub-agents.\n"
            f"{common_note_rule}",
        ),
        (
            "stage_5_S14_S17",
            ["S14", "S15", "S16", "S17"],
            f"Call upsert_slides on '{outline_vpath}' with ONLY slides S14, S15, S16, S17:\n"
            "- S14 (level_4_deep_agent, is_substantive_level_slide=true, code_input, code_example): runnable_local=false, output_type='illustrative_llm', "
            "<=16 lines, <=80 chars/line: ws = Path('workspace').resolve(), singular backend=FilesystemBackend(root_dir=str(ws), virtual_mode=True) (NOT backends= and NOT root_dir='/'!), skills=['/skills/'], invoke to read /catalog.md and write /study_guide.md for AI101 and DB201.\n"
            "- S15 (level_4_deep_agent, is_substantive_level_slide=true, output_limitation_usecase, outcome_limitation): full outcome_block noting custom Python tools must enforce path containment themselves.\n"
            "- S16 (comparison, is_substantive_level_slide=false, other, comparison_table): 5-column table comparing all 4 levels (<=9 words per cell).\n"
            "- S17 (comparison, is_substantive_level_slide=false, other, explanation): selection guide & anti-patterns (higher abstraction != guaranteed quality).\n"
            f"{common_note_rule}",
        ),
        (
            "stage_6_S18_S22_and_build",
            ["S18", "S19", "S20", "S21", "S22"],
            f"1. Call upsert_slides on '{outline_vpath}' with slides S18, S19, S20, S21, S22 (all is_substantive_level_slide=false, level_role='other'):\n"
            "   - S18 (process, explanation): how this deck was created by extending slide_kit.py & fleet-slide into four-levels-he-deck/SKILL.md and build_deck.\n"
            "   - S19 (process, process_diagram): horizontal_flow (4-5 nodes: brief+SKILL -> outline -> build_deck -> validator -> repair<=2).\n"
            "   - S20 (process, outcome_limitation): deterministic checks, path containment, 3 deliberate failure cases, why verdict=True is insufficient.\n"
            "   - S21 (closing, summary): key engineering takeaways.\n"
            "   - S22 (closing, sources): 4-column table summarizing verified sources S1-S13 with URLs, MIT attribution to Ed Donner (f940128b), Lecture 5 credit, date 2026-12-28.\n"
            f"   {common_note_rule}\n"
            f"2. Immediately after upsert_slides confirms total_slides_now == 22, call build_deck(spec_path='{outline_vpath}', output_name='{output_name}') "
            "and confirm status=='ok' and reopen_verified==True.",
        ),
    ]

    selected: list[tuple[str, str]] = []
    for name, ids, body in batches:
        # Always include the final build stage; skip earlier batches only if all their slides already exist
        if name != "stage_6_S18_S22_and_build" and all(sid in existing for sid in ids):
            continue
        selected.append((name, body))

    # Prepend Skill + Brief + Sources discovery read to the very first executed stage
    if selected:
        first_name, first_body = selected[0]
        selected[0] = (first_name, discover_step + first_body)
    return selected


def _repair_round_prompt(
    round_idx: int,
    prev_outline_vpath: str,
    new_outline_vpath: str,
    output_name: str,
    feedback: str,
) -> str:
    return (
        f"Automatic Repair Round {round_idx} (maximum 2 repair rounds allowed).\n\n"
        f"The deterministic validator rejected '{prev_outline_vpath}'. Fix ONLY the failing items below:\n\n"
        f"{feedback}\n\n"
        "Steps:\n"
        f"1. Call copy_outline(source_spec_path='{prev_outline_vpath}', target_spec_path='{new_outline_vpath}').\n"
        f"2. If needed, inspect failing slides in '{new_outline_vpath}' via read_file.\n"
        f"3. Call upsert_slides on '{new_outline_vpath}' with ONLY the repaired slide(s) (fixing every error listed above).\n"
        f"4. Call build_deck(spec_path='{new_outline_vpath}', output_name='{output_name}') and confirm "
        "status=='ok' and reopen_verified==True."
    )


def run_generation_pipeline(
    workspace_dir: Path = WORKSPACE_DIR,
    deliverables_dir: Path = DELIVERABLES_DIR,
    reports_dir: Path = REPORTS_DIR,
    max_repair_rounds_override: int | None = None,
    resume_round_0: bool = False,
) -> dict[str, Any]:
    """Run the complete Deep Agent generation + deterministic validation + bounded repair pipeline."""
    llm_cfg = get_llm_config()
    limits = get_run_limits()
    max_repairs = (
        max(0, min(max_repair_rounds_override, 2))
        if max_repair_rounds_override is not None
        else limits.max_repair_rounds
    )

    outlines_dir = workspace_dir / "outlines"
    outputs_dir = workspace_dir / "outputs"
    brief_path = workspace_dir / "brief.json"
    sources_path = workspace_dir / "sources.json"

    outlines_dir.mkdir(parents=True, exist_ok=True)
    outputs_dir.mkdir(parents=True, exist_ok=True)
    deliverables_dir.mkdir(parents=True, exist_ok=True)
    reports_dir.mkdir(parents=True, exist_ok=True)

    # Clear stale versioned round reports before starting a fresh run
    for old_round in reports_dir.glob("round_*_report.*"):
        old_round.unlink(missing_ok=True)

    backend = FilesystemBackend(root_dir=str(workspace_dir), virtual_mode=True)
    build_deck_tool = make_build_deck_tool(workspace_dir=workspace_dir, outputs_dir=outputs_dir)
    outline_tools = make_outline_tools(workspace_dir=workspace_dir)
    trace_mw = TraceRecorderMiddleware(limits=limits, model_name=llm_cfg.model, provider=llm_cfg.provider)

    model = get_chat_model(temperature=0.15, max_tokens=12000)
    agent = create_deep_agent(
        model=model,
        tools=[*outline_tools, build_deck_tool],
        skills=["/skills/"],
        backend=backend,
        checkpointer=InMemorySaver(),
        middleware=[
            trace_mw,
            ModelCallLimitMiddleware(
                run_limit=6,
                thread_limit=min(limits.max_total_model_calls, 34),
                exit_behavior="end",
            ),
        ],
        system_prompt=(
            "You are a technical curriculum author and Hebrew presentation builder. "
            "Follow '/skills/four-levels-he-deck/SKILL.md' and its references strictly. "
            "Execute ONLY the exact stage requested in each user message, call tools concisely, "
            "and never rewrite slides outside the requested batch."
        ),
    )

    thread_id = f"a3-run-{uuid.uuid4().hex[:8]}"
    invoke_cfg = {"configurable": {"thread_id": thread_id}, "recursion_limit": 45}

    round_summaries: list[dict[str, Any]] = []
    prev_outline_dict: dict[str, Any] | None = None
    last_report: ValidationReport | None = None
    winning_round: int | None = None
    winning_spec_path: Path | None = None
    winning_pptx_path: Path | None = None
    termination_reason = "NOT_STARTED"

    for round_idx in range(0, max_repairs + 1):
        trace_mw.set_round(round_idx)
        outline_vpath = f"/outlines/outline_v{round_idx}.json"
        outline_disk = outlines_dir / f"outline_v{round_idx}.json"
        pptx_name = f"four_levels_v{round_idx}.pptx"
        pptx_disk = outputs_dir / pptx_name

        existing_r0_ids: set[str] = set()
        if round_idx == 0 and resume_round_0 and outline_disk.is_file():
            saved_d, saved_err = _safe_load_json(outline_disk)
            if saved_d and saved_err is None:
                existing_r0_ids = {
                    s["id"] for s in saved_d.get("slides", []) if isinstance(s, dict) and "id" in s
                }
        else:
            outline_disk.unlink(missing_ok=True)
        pptx_disk.unlink(missing_ok=True)

        trace_mw.record_host_event(
            "round_started",
            {
                "round": round_idx,
                "target_outline": outline_vpath,
                "target_output": pptx_name,
                "resumed_existing_slides": sorted(existing_r0_ids),
                "remaining_model_calls": trace_mw.remaining_model_calls(),
                "remaining_wall_seconds": round(trace_mw.remaining_wall_seconds(), 1),
            },
        )

        agent_reply = ""
        budget_error: str | None = None

        if round_idx == 0:
            stages = _round_0_stage_prompts(outline_vpath, pptx_name, existing_slide_ids=existing_r0_ids)
        else:
            assert last_report is not None
            stages = [
                (
                    f"repair_round_{round_idx}",
                    _repair_round_prompt(
                        round_idx=round_idx,
                        prev_outline_vpath=f"/outlines/outline_v{round_idx - 1}.json",
                        new_outline_vpath=outline_vpath,
                        output_name=pptx_name,
                        feedback=last_report.repair_feedback(),
                    ),
                )
            ]

        for stage_name, stage_prompt in stages:
            trace_mw.record_host_event("stage_started", {"round": round_idx, "stage": stage_name})
            try:
                result = agent.invoke({"messages": [{"role": "user", "content": stage_prompt}]}, invoke_cfg)
                if result and result.get("messages"):
                    agent_reply = str(getattr(result["messages"][-1], "content", ""))
            except BudgetExceededError as exc:
                budget_error = str(exc)
                trace_mw.record_host_event("budget_exceeded", {"round": round_idx, "stage": stage_name, "error": budget_error})
                break
            except Exception as exc:
                budget_error = f"Agent invocation error in {stage_name}: {exc}"
                trace_mw.record_host_event("agent_error", {"round": round_idx, "stage": stage_name, "error": budget_error})
                break

        # Evaluate artifacts produced in this round
        curr_outline_dict, json_err = _safe_load_json(outline_disk)
        diff = compute_outline_diff(prev_outline_dict, curr_outline_dict)

        if json_err is not None:
            report = _build_pre_validation_error_report(
                outline_disk,
                pptx_disk,
                "OUTLINE_MISSING_OR_INVALID_JSON",
                f"{json_err}" + (f" | {budget_error}" if budget_error else ""),
            )
        else:
            try:
                load_deck_spec(outline_disk)
                schema_ok = True
                schema_err_msg = ""
            except ValidationError as exc:
                schema_ok = False
                schema_err_msg = str(exc)[:1200]

            if not schema_ok:
                report = _build_pre_validation_error_report(
                    outline_disk,
                    pptx_disk,
                    "SCHEMA_VALIDATION_ERROR",
                    f"Outline failed Pydantic DeckSpec validation: {schema_err_msg}",
                )
            else:
                report = validate_deck(
                    outline_disk,
                    pptx_disk,
                    brief_path,
                    sources_path,
                    trace_events=trace_mw.events,
                )

        _save_round_report(round_idx, report, diff, agent_reply, reports_dir)
        trace_mw.record_host_event(
            "round_validated",
            {
                "round": round_idx,
                "passed": report.passed,
                "error_count": report.error_count,
                "warning_count": report.warning_count,
                "slide_count": report.slide_count,
                "diff_modified_slides": diff.get("slides_modified_count", 0),
            },
        )

        round_summaries.append(
            {
                "round": round_idx,
                "outline_path": str(outline_disk),
                "pptx_path": str(pptx_disk),
                "passed": report.passed,
                "error_count": report.error_count,
                "warning_count": report.warning_count,
                "slide_count": report.slide_count,
                "diff": diff,
            }
        )

        if curr_outline_dict is not None:
            prev_outline_dict = curr_outline_dict
        last_report = report

        if report.passed:
            winning_round = round_idx
            winning_spec_path = outline_disk
            winning_pptx_path = pptx_disk
            termination_reason = "ALL_DETERMINISTIC_CHECKS_PASSED"
            break

        if budget_error is not None or trace_mw.remaining_model_calls() <= 0 or trace_mw.remaining_wall_seconds() <= 5.0:
            termination_reason = "BUDGET_EXHAUSTED_WITH_REMAINING_ISSUES"
            break

        if round_idx >= max_repairs:
            termination_reason = "MAX_REPAIR_ROUNDS_REACHED_WITH_REMAINING_ISSUES"
            break

    final_val_json = reports_dir / "final_validation_report.json"
    final_val_md = reports_dir / "final_validation_report.md"
    trace_json = reports_dir / "execution_trace.json"
    trace_md = reports_dir / "execution_trace.md"

    if winning_round is not None and winning_spec_path is not None and winning_pptx_path is not None:
        final_status = "SUCCESS"
        final_outline_dst = deliverables_dir / "final_outline.json"
        final_pptx_dst = deliverables_dir / "four_levels_presentation.pptx"
        shutil.copy2(winning_spec_path, final_outline_dst)
        shutil.copy2(winning_pptx_path, final_pptx_dst)

        final_report = validate_deck(
            final_outline_dst,
            final_pptx_dst,
            brief_path,
            sources_path,
            trace_events=trace_mw.events,
        )
    else:
        final_status = "FAILED_WITH_REMAINING_ISSUES"
        final_report = last_report

    assert final_report is not None
    final_val_json.write_text(json.dumps(final_report.to_dict(), indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    final_val_md.write_text(final_report.to_markdown(), encoding="utf-8")

    trace_doc = trace_mw.save_trace(
        json_path=trace_json,
        md_path=trace_md,
        final_status=final_status,
        extra_summary={
            "termination_reason": termination_reason,
            "winning_round": winning_round,
            "rounds_executed": len(round_summaries),
            "repair_rounds_used": max(0, len(round_summaries) - 1),
            "final_validation_passed": final_report.passed,
            "final_error_count": final_report.error_count,
        },
    )

    return {
        "status": final_status,
        "termination_reason": termination_reason,
        "winning_round": winning_round,
        "rounds_executed": len(round_summaries),
        "repair_rounds_used": max(0, len(round_summaries) - 1),
        "final_validation_passed": final_report.passed,
        "final_error_count": final_report.error_count,
        "final_warning_count": final_report.warning_count,
        "remaining_errors": [
            {"category": i.category, "code": i.code, "slide_id": i.slide_id, "message": i.message}
            for i in final_report.issues
            if i.severity == "error"
        ],
        "trace_proofs": trace_doc["summary"]["proofs"],
        "generator_model_calls": trace_mw.generator_model_calls,
        "evaluator_model_calls": trace_mw.evaluator_model_calls,
        "elapsed_seconds": trace_mw.elapsed_seconds(),
        "rounds": round_summaries,
    }
