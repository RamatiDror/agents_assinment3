"""CLI entrypoint for the full end-to-end Deep Agent presentation generation pipeline (uses LLM).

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

from src.orchestrator import run_generation_pipeline


def main() -> int:
    parser = argparse.ArgumentParser(description="Run full Deep Agent presentation generation pipeline.")
    parser.add_argument(
        "--resume",
        action="store_true",
        help="Resume Round 0 from any valid slides already saved in workspace/outlines/outline_v0.json.",
    )
    args = parser.parse_args()

    print("=== Running Full Deep Agent Presentation Generation Pipeline ===", flush=True)
    summary = run_generation_pipeline(resume_round_0=args.resume)
    print(json.dumps(summary, indent=2, ensure_ascii=False))
    return 0 if summary["status"] == "SUCCESS" else 1


if __name__ == "__main__":
    raise SystemExit(main())
