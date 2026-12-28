"""LangChain @tool factory exposing build_deck(spec_path, output_name) with path containment and verification.

Original module authored for Assignment 3. All code and comments are in English.
"""

from __future__ import annotations

import json
import shutil
from pathlib import Path
from typing import Any

from langchain_core.tools import tool
from pydantic import ValidationError

from src.schema import load_deck_spec
from src.security import PathSecurityError, resolve_safe_output_path, resolve_safe_spec_path
from src.slide_kit_rtl import build_presentation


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

    ws_resolved = workspace_dir.resolve()
    out_resolved = resolved_output.resolve()
    snap_resolved = snapshot_path.resolve()
    rel_out = (
        f"/{out_resolved.relative_to(ws_resolved).as_posix()}"
        if out_resolved.is_relative_to(ws_resolved)
        else out_resolved.name
    )
    rel_snap = (
        f"/{snap_resolved.relative_to(ws_resolved).as_posix()}"
        if snap_resolved.is_relative_to(ws_resolved)
        else snap_resolved.name
    )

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
