"""LangChain @tool factories exposing sandboxed outline authoring tools and build_deck.

All tools independently enforce workspace path containment via src/security.py,
because Deep Agents' FilesystemBackend(virtual_mode=True) only sandboxes built-in
file tools and does NOT automatically restrict custom Python functions.

Original module authored for Assignment 3. All code and comments are in English.
"""

from __future__ import annotations

import json
import shutil
from pathlib import Path
from typing import Any

from langchain_core.tools import tool
from pydantic import ValidationError

from src.schema import SlideSpec, count_words, load_deck_spec
from src.security import PathSecurityError, resolve_safe_output_path, resolve_safe_spec_path
from src.slide_kit_rtl import build_presentation


def _virtual_rel(path: Path, workspace_dir: Path) -> str:
    ws_resolved = workspace_dir.resolve()
    p_resolved = path.resolve()
    if p_resolved.is_relative_to(ws_resolved):
        return f"/{p_resolved.relative_to(ws_resolved).as_posix()}"
    return p_resolved.name


def run_build_deck(
    spec_path: str,
    output_name: str,
    workspace_dir: Path,
    outputs_dir: Path,
) -> dict[str, Any]:
    """Execute validated, sandboxed deck creation and return a structured verification report.

    Never claims success merely because save was requested: always reopens the saved PPTX
    and reports actual slide count, title verification, and speaker-notes verification.
    """
    try:
        resolved_spec = resolve_safe_spec_path(spec_path, workspace_dir)
        resolved_output = resolve_safe_output_path(output_name, outputs_dir)
    except PathSecurityError as exc:
        return {
            "status": "error",
            "error_code": "PATH_SECURITY_ERROR",
            "message": str(exc),
            "output_path": None,
            "virtual_output_path": None,
            "spec_snapshot_path": None,
            "slide_count": 0,
            "reopen_verified": False,
        }

    if not resolved_spec.is_file():
        return {
            "status": "error",
            "error_code": "SPEC_NOT_FOUND",
            "message": f"Outline JSON file does not exist inside workspace: {spec_path}",
            "output_path": None,
            "virtual_output_path": None,
            "spec_snapshot_path": None,
            "slide_count": 0,
            "reopen_verified": False,
        }

    try:
        deck_spec = load_deck_spec(resolved_spec)
    except (ValidationError, json.JSONDecodeError, ValueError) as exc:
        return {
            "status": "error",
            "error_code": "SCHEMA_VALIDATION_ERROR",
            "message": f"Outline JSON failed schema validation: {exc}",
            "output_path": None,
            "virtual_output_path": None,
            "spec_snapshot_path": None,
            "slide_count": 0,
            "reopen_verified": False,
        }

    verification = build_presentation(deck_spec, resolved_output)

    # Save an immutable spec snapshot right alongside the generated PPTX version
    snapshot_path = resolved_output.with_suffix(".spec.json")
    shutil.copy2(resolved_spec, snapshot_path)

    rel_out = _virtual_rel(resolved_output, workspace_dir)
    rel_snap = _virtual_rel(snapshot_path, workspace_dir)

    if not verification.get("reopen_verified"):
        return {
            "status": "error",
            "error_code": "REOPEN_VERIFICATION_FAILED",
            "message": "Saved PPTX failed reopen verification checks.",
            "output_path": str(resolved_output),
            "virtual_output_path": rel_out,
            "spec_snapshot_path": str(snapshot_path),
            "virtual_spec_snapshot_path": rel_snap,
            "slide_count": verification.get("slide_count", 0),
            "reopen_verified": False,
            "verification": verification,
        }

    return {
        "status": "ok",
        "output_path": str(resolved_output),
        "virtual_output_path": rel_out,
        "spec_snapshot_path": str(snapshot_path),
        "virtual_spec_snapshot_path": rel_snap,
        "slide_count": verification["slide_count"],
        "reopen_verified": True,
        "verification": verification,
    }


def make_build_deck_tool(workspace_dir: Path, outputs_dir: Path):
    """Create a LangChain @tool bound to the given workspace_dir and outputs_dir."""

    @tool
    def build_deck(spec_path: str, output_name: str) -> dict[str, Any]:
        """Build one complete multi-slide Hebrew RTL/LTR PowerPoint deck from a validated JSON spec.

        Args:
            spec_path: Workspace virtual or relative path to the outline JSON (e.g. '/outlines/outline_v0.json').
            output_name: Bare .pptx filename ONLY (e.g. 'four_levels_v0.pptx'). No slashes, drive letters, or '..'.
        """
        return run_build_deck(
            spec_path=spec_path,
            output_name=output_name,
            workspace_dir=workspace_dir,
            outputs_dir=outputs_dir,
        )

    return build_deck


def make_outline_tools(workspace_dir: Path) -> list[Any]:
    """Create sandboxed incremental outline-authoring tools so agents can build 22 slides in reliable small batches."""

    @tool
    def init_outline(
        spec_path: str,
        deck_title: str,
        deck_subtitle: str,
        scenario_name: str,
    ) -> dict[str, Any]:
        """Initialize an empty outline JSON file with top-level metadata inside the workspace.

        Args:
            spec_path: Workspace virtual path such as '/outlines/outline_v0.json'.
            deck_title: Hebrew presentation title.
            deck_subtitle: Hebrew presentation subtitle.
            scenario_name: Shared Course Assistant scenario description.
        """
        try:
            target = resolve_safe_spec_path(spec_path, workspace_dir)
        except PathSecurityError as exc:
            return {"status": "error", "error_code": "PATH_SECURITY_ERROR", "message": str(exc)}

        target.parent.mkdir(parents=True, exist_ok=True)
        payload = {
            "deck_title": deck_title.strip(),
            "deck_subtitle": deck_subtitle.strip(),
            "language": "he",
            "scenario_name": scenario_name.strip(),
            "slides": [],
        }
        target.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
        return {
            "status": "ok",
            "virtual_path": _virtual_rel(target, workspace_dir),
            "slide_count": 0,
        }

    @tool
    def upsert_slides(spec_path: str, slides: list[dict[str, Any]] | str) -> dict[str, Any]:
        """Validate and insert/update a batch of 1-5 slides inside an existing workspace outline JSON.

        Each slide is validated immediately against SlideSpec (Pydantic), AST syntax, line count/width,
        and core API usage so issues are caught immediately without wasting extra repair rounds.

        Args:
            spec_path: Workspace virtual path to an initialized outline JSON (e.g. '/outlines/outline_v0.json').
            slides: List of 1 to 5 slide dictionaries conforming to SlideSpec (or JSON-encoded list).
        """
        import ast

        try:
            target = resolve_safe_spec_path(spec_path, workspace_dir)
        except PathSecurityError as exc:
            return {"status": "error", "error_code": "PATH_SECURITY_ERROR", "message": str(exc)}

        if not target.is_file():
            return {
                "status": "error",
                "error_code": "SPEC_NOT_FOUND",
                "message": f"Initialize the outline first with init_outline: {spec_path}",
            }

        if isinstance(slides, str):
            try:
                slides = json.loads(slides)
            except Exception as exc:
                return {
                    "status": "error",
                    "error_code": "INVALID_SLIDES_JSON",
                    "message": f"slides string could not be parsed as JSON list: {exc}",
                }
        if not isinstance(slides, list) or not slides:
            return {
                "status": "error",
                "error_code": "INVALID_SLIDES_TYPE",
                "message": "slides must be a non-empty list of slide objects.",
            }

        try:
            data = json.loads(target.read_text(encoding="utf-8"))
        except Exception as exc:
            return {"status": "error", "error_code": "INVALID_JSON", "message": str(exc)}

        validated_batch: list[SlideSpec] = []
        validation_errors: list[str] = []
        advisory_warnings: list[str] = []

        for idx, raw_slide in enumerate(slides):
            try:
                slide_obj = SlideSpec.model_validate(raw_slide)
                validated_batch.append(slide_obj)
                wc = count_words(slide_obj.speaker_notes)
                if slide_obj.slide_type != "cover" and not (20 <= wc <= 60):
                    validation_errors.append(
                        f"Slide {slide_obj.id}: speaker_notes has {wc} words (MUST be 20-60 Hebrew words)."
                    )
                if slide_obj.code_block is not None:
                    code_str = slide_obj.code_block.code
                    try:
                        ast.parse(code_str)
                    except SyntaxError as syn:
                        validation_errors.append(
                            f"Slide {slide_obj.id}: Python SyntaxError on line {syn.lineno}: {syn.msg}"
                        )
                    code_lines = code_str.splitlines()
                    if len(code_lines) > 20:
                        validation_errors.append(
                            f"Slide {slide_obj.id}: code_block.code has {len(code_lines)} lines "
                            "(max 20 lines to fit cleanly without vertical clipping)."
                        )
                    longest_line = max((len(ln) for ln in code_lines), default=0)
                    if longest_line > 86:
                        validation_errors.append(
                            f"Slide {slide_obj.id}: code_block.code has a {longest_line}-char line "
                            "(max 86 chars/line so code does not wrap or clip in Consolas 10pt)."
                        )
                    if "backends=" in code_str:
                        validation_errors.append(
                            f"Slide {slide_obj.id}: create_deep_agent takes singular 'backend=FilesystemBackend(...)', not 'backends='."
                        )
                    if "@wrap_tool_call" in code_str and "def course_lookup" in code_str:
                        validation_errors.append(
                            f"Slide {slide_obj.id}: @wrap_tool_call decorates a middleware wrapper (request, handler), NOT course_lookup."
                        )
            except ValidationError as exc:
                sid = raw_slide.get("id", f"index_{idx}") if isinstance(raw_slide, dict) else f"index_{idx}"
                validation_errors.append(f"Slide {sid}: {exc}")

        # Keep valid slides even if one slide in the batch failed, so the agent only retries the broken slide
        failed_ids = {
            err.split(":")[0].replace("Slide ", "").strip() for err in validation_errors if err.startswith("Slide ")
        }
        accepted_batch = [s for s in validated_batch if s.id not in failed_ids]

        by_id: dict[str, dict[str, Any]] = {
            s["id"]: s for s in data.get("slides", []) if isinstance(s, dict) and "id" in s
        }
        upserted_ids: list[str] = []
        for slide_obj in accepted_batch:
            by_id[slide_obj.id] = slide_obj.model_dump()
            upserted_ids.append(slide_obj.id)

        if upserted_ids:
            data["slides"] = [by_id[k] for k in sorted(by_id.keys())]
            target.write_text(json.dumps(data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")

        if validation_errors:
            return {
                "status": "partial_error" if upserted_ids else "error",
                "error_code": "SLIDE_VALIDATION_ERROR",
                "saved_valid_ids": upserted_ids,
                "total_slides_now": len(data.get("slides", [])),
                "errors": validation_errors,
                "message": "Valid slides were saved. Retry upsert_slides with ONLY the failed slide(s) fixed.",
            }

        return {
            "status": "ok",
            "virtual_path": _virtual_rel(target, workspace_dir),
            "upserted_ids": upserted_ids,
            "total_slides_now": len(data["slides"]),
            "all_slide_ids": [s["id"] for s in data["slides"]],
            "advisory_warnings": advisory_warnings,
        }

    @tool
    def copy_outline(source_spec_path: str, target_spec_path: str) -> dict[str, Any]:
        """Copy an existing workspace outline JSON to a new versioned path for targeted repair rounds."""
        try:
            src = resolve_safe_spec_path(source_spec_path, workspace_dir)
            dst = resolve_safe_spec_path(target_spec_path, workspace_dir)
        except PathSecurityError as exc:
            return {"status": "error", "error_code": "PATH_SECURITY_ERROR", "message": str(exc)}

        if not src.is_file():
            return {
                "status": "error",
                "error_code": "SPEC_NOT_FOUND",
                "message": f"Source outline does not exist: {source_spec_path}",
            }

        dst.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(src, dst)
        data = json.loads(dst.read_text(encoding="utf-8"))
        return {
            "status": "ok",
            "source_virtual_path": _virtual_rel(src, workspace_dir),
            "target_virtual_path": _virtual_rel(dst, workspace_dir),
            "slide_count": len(data.get("slides", [])),
        }

    return [init_outline, upsert_slides, copy_outline]
