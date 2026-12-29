"""Zero-LLM offline rebuild and deterministic validation CLI.

Rebuilds the PowerPoint deck directly from an existing validated outline JSON
(e.g. deliverables/final_outline.json) and runs all deterministic checks
without any API key or network/LLM calls.

Usage:
    python scripts/rebuild_local.py --spec deliverables/final_outline.json --out workspace/outputs/offline_rebuild.pptx

All code and comments are in English.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.config import DELIVERABLES_DIR, OUTPUTS_DIR, WORKSPACE_DIR
from src.schema import load_deck_spec
from src.slide_kit_rtl import build_presentation
from src.validator import validate_deck


def rebuild_and_verify_offline(
    spec_path: Path,
    out_pptx: Path,
    brief_path: Path = WORKSPACE_DIR / "brief.json",
    sources_path: Path = WORKSPACE_DIR / "sources.json",
) -> tuple[bool, dict]:
    """Rebuild PPTX deterministically from an existing JSON outline and validate without LLM calls."""
    deck_spec = load_deck_spec(spec_path)
    build_info = build_presentation(deck_spec, out_pptx)
    report = validate_deck(
        spec_path=spec_path,
        pptx_path=out_pptx,
        brief_path=brief_path,
        sources_path=sources_path,
        trace_events=None,
    )
    payload = {
        "mode": "offline_zero_llm_rebuild",
        "spec_path": str(spec_path),
        "output_pptx": str(out_pptx),
        "build_verification": build_info,
        "validation_passed": report.passed,
        "slide_count": report.slide_count,
        "error_count": report.error_count,
        "warning_count": report.warning_count,
        "category_summary": report.category_summary,
        "local_code_runs": [
            {"slide_id": r.slide_id, "passed": r.passed, "stdout": r.stdout}
            for r in report.local_code_runs
        ],
        "errors": [
            {"category": i.category, "code": i.code, "slide_id": i.slide_id, "message": i.message}
            for i in report.issues
            if i.severity == "error"
        ],
    }
    return bool(build_info.get("reopen_verified") and report.passed), payload


def main() -> int:
    parser = argparse.ArgumentParser(description="Offline zero-LLM rebuild and validation from outline JSON.")
    parser.add_argument(
        "--spec",
        type=Path,
        default=DELIVERABLES_DIR / "final_outline.json",
        help="Path to outline JSON spec (default: deliverables/final_outline.json)",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=OUTPUTS_DIR / "offline_rebuild_check.pptx",
        help="Destination PPTX path (default: workspace/outputs/offline_rebuild_check.pptx)",
    )
    args = parser.parse_args()

    ok, payload = rebuild_and_verify_offline(args.spec.resolve(), args.out.resolve())
    print(json.dumps(payload, indent=2, ensure_ascii=False))
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
