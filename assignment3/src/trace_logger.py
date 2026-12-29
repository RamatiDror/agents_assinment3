"""Structured execution trace middleware with automatic secret scrubbing and budget guards.

Records every model invocation, tool invocation (including SKILL.md read_file,
outline write_file/edit_file, and build_deck), and deterministic host event
into sanitized JSON and Markdown artifacts suitable for submission review.

Original module authored for Assignment 3. All code and comments are in English.
"""

from __future__ import annotations

import json
import re
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from langchain.agents.middleware import AgentMiddleware

from src.config import RunLimits

SECRET_PATTERNS: tuple[tuple[re.Pattern[str], str], ...] = (
    (re.compile(r"sk-or-v1-[A-Za-z0-9_-]{12,}"), "<REDACTED_OPENROUTER_KEY>"),
    (re.compile(r"sk-proj-[A-Za-z0-9_-]{12,}"), "<REDACTED_OPENAI_KEY>"),
    (re.compile(r"sk-[A-Za-z0-9]{20,}"), "<REDACTED_API_KEY>"),
    (re.compile(r"AIzaSy[A-Za-z0-9_-]{16,}"), "<REDACTED_GOOGLE_KEY>"),
    (re.compile(r"ls__[A-Za-z0-9_-]{12,}"), "<REDACTED_LANGSMITH_KEY>"),
    (re.compile(r"(Bearer\s+)[A-Za-z0-9._-]{16,}", re.IGNORECASE), r"\1<REDACTED_TOKEN>"),
)


class BudgetExceededError(RuntimeError):
    """Raised when cumulative model call or wall-clock time budgets are exhausted."""


def sanitize_text(text: str) -> str:
    """Scrub secret tokens and local home directory prefixes from trace text."""
    cleaned = text
    for pattern, repl in SECRET_PATTERNS:
        cleaned = pattern.sub(repl, cleaned)

    home_str = str(Path.home())
    if home_str:
        # Handle raw, forward-slash, single-escaped JSON (\\), and double-escaped JSON (\\\\) paths
        for variant in (
            home_str.replace("\\", "\\\\\\\\"),
            home_str.replace("\\", "\\\\"),
            home_str,
            home_str.replace("\\", "/"),
            home_str.lower(),
            home_str.lower().replace("\\", "\\\\"),
        ):
            cleaned = cleaned.replace(variant, "<USER_HOME>")
    return cleaned


def sanitize_obj(obj: Any, max_str_len: int = 320) -> Any:
    """Recursively sanitize dicts/lists/strings and truncate oversized file payloads."""
    if isinstance(obj, str):
        cleaned = sanitize_text(obj)
        if len(cleaned) > max_str_len:
            return f"{cleaned[:max_str_len]}... <truncated, total_chars={len(cleaned)}>"
        return cleaned
    if isinstance(obj, dict):
        out: dict[str, Any] = {}
        for k, v in obj.items():
            key_str = str(k)
            if any(sec in key_str.lower() for sec in ("api_key", "secret", "password", "token", "authorization")):
                out[key_str] = "<REDACTED>"
            elif key_str in ("content", "new_string", "old_string") and isinstance(v, str) and len(v) > 200:
                out[key_str] = f"<content omitted, chars={len(v)}>"
            else:
                out[key_str] = sanitize_obj(v, max_str_len=max_str_len)
        return out
    if isinstance(obj, (list, tuple)):
        return [sanitize_obj(item, max_str_len=max_str_len) for item in obj[:25]]
    if isinstance(obj, (int, float, bool)) or obj is None:
        return obj
    return sanitize_text(repr(obj))[:max_str_len]


def _utc_now() -> str:
    return datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


class TraceRecorderMiddleware(AgentMiddleware):
    """LangChain AgentMiddleware recording chronological model and tool events with pacing & budgets."""

    def __init__(self, limits: RunLimits, model_name: str, provider: str) -> None:
        super().__init__()
        self.limits = limits
        self.model_name = model_name
        self.provider = provider
        self.current_round: int = 0
        self.start_monotonic: float = time.monotonic()
        self.last_model_call_monotonic: float | None = None
        self.generator_model_calls: int = 0
        self.evaluator_model_calls: int = 0
        self.events: list[dict[str, Any]] = []

    def set_round(self, round_idx: int) -> None:
        self.current_round = round_idx

    def elapsed_seconds(self) -> float:
        return round(time.monotonic() - self.start_monotonic, 2)

    def remaining_model_calls(self) -> int:
        return max(0, self.limits.max_total_model_calls - self.generator_model_calls)

    def remaining_wall_seconds(self) -> float:
        return max(0.0, self.limits.max_wall_clock_seconds - (time.monotonic() - self.start_monotonic))

    def record_host_event(self, event_type: str, detail: dict[str, Any]) -> None:
        """Record a deterministic host event (validation result, outline diff, round transition)."""
        sanitized = sanitize_obj(detail, max_str_len=400)
        self.events.append(
            {
                "timestamp": _utc_now(),
                "round": self.current_round,
                "event_type": event_type,
                "detail": sanitized,
            }
        )
        print(f"[trace r={self.current_round} host] {event_type}: {sanitized}", flush=True)

    def wrap_model_call(self, request, handler):
        # Enforce hard cumulative model call and wall-clock time limits before calling LLM
        elapsed = time.monotonic() - self.start_monotonic
        if elapsed >= self.limits.max_wall_clock_seconds:
            raise BudgetExceededError(
                f"Wall-clock budget exceeded ({elapsed:.1f}s >= {self.limits.max_wall_clock_seconds}s)."
            )
        if self.generator_model_calls >= self.limits.max_total_model_calls:
            raise BudgetExceededError(
                f"Cumulative generator model call limit exceeded "
                f"({self.generator_model_calls} >= {self.limits.max_total_model_calls})."
            )

        # Gentle pacing to avoid rate-limit bursts on free OpenRouter endpoints
        if self.last_model_call_monotonic is not None and self.limits.llm_min_call_interval_sec > 0:
            since_last = time.monotonic() - self.last_model_call_monotonic
            wait_sec = self.limits.llm_min_call_interval_sec - since_last
            if wait_sec > 0:
                time.sleep(wait_sec)

        self.generator_model_calls += 1
        call_num = self.generator_model_calls
        t0 = time.monotonic()
        self.last_model_call_monotonic = t0

        try:
            response = handler(request)
        except Exception as exc:
            self.events.append(
                {
                    "timestamp": _utc_now(),
                    "round": self.current_round,
                    "event_type": "model_call",
                    "role": "generator",
                    "call_index": call_num,
                    "model": self.model_name,
                    "duration_ms": int((time.monotonic() - t0) * 1000),
                    "status": "error",
                    "error": sanitize_text(str(exc))[:300],
                }
            )
            raise

        duration_ms = int((time.monotonic() - t0) * 1000)

        # Extract requested tool names cleanly across response wrapper types
        requested_tools: list[str] = []
        result_msgs = getattr(response, "result", None)
        if isinstance(result_msgs, list):
            for msg in result_msgs:
                for tc in getattr(msg, "tool_calls", None) or []:
                    requested_tools.append(str(tc.get("name", "unknown")))
        elif hasattr(response, "tool_calls"):
            for tc in getattr(response, "tool_calls", None) or []:
                requested_tools.append(str(tc.get("name", "unknown")))

        self.events.append(
            {
                "timestamp": _utc_now(),
                "round": self.current_round,
                "event_type": "model_call",
                "role": "generator",
                "call_index": call_num,
                "model": self.model_name,
                "duration_ms": duration_ms,
                "status": "ok",
                "requested_tools": requested_tools,
            }
        )
        print(
            f"[trace r={self.current_round} model #{call_num}] {duration_ms}ms -> tools={requested_tools}",
            flush=True,
        )
        return response

    def wrap_tool_call(self, request, handler):
        tc = request.tool_call
        tool_name = str(tc.get("name", "unknown"))
        raw_args = tc.get("args", {})
        sanitized_args = sanitize_obj(raw_args, max_str_len=240)
        t0 = time.monotonic()

        try:
            result = handler(request)
        except Exception as exc:
            self.events.append(
                {
                    "timestamp": _utc_now(),
                    "round": self.current_round,
                    "event_type": "tool_call",
                    "tool_name": tool_name,
                    "args": sanitized_args,
                    "duration_ms": int((time.monotonic() - t0) * 1000),
                    "status": "error",
                    "error": sanitize_text(str(exc))[:300],
                }
            )
            raise

        duration_ms = int((time.monotonic() - t0) * 1000)
        raw_content = getattr(result, "content", result)
        result_preview = sanitize_obj(raw_content, max_str_len=360)

        self.events.append(
            {
                "timestamp": _utc_now(),
                "round": self.current_round,
                "event_type": "tool_call",
                "tool_name": tool_name,
                "args": sanitized_args,
                "duration_ms": duration_ms,
                "status": "ok",
                "result_preview": result_preview,
            }
        )
        print(
            f"[trace r={self.current_round} tool] {tool_name} ({duration_ms}ms, ok) -> {str(result_preview)[:140]}",
            flush=True,
        )
        return result

    def build_trace_document(self, final_status: str, extra_summary: dict[str, Any] | None = None) -> dict[str, Any]:
        """Assemble the full sanitized trace dictionary with explicit Skill & tool proofs."""
        tool_events = [e for e in self.events if e.get("event_type") == "tool_call"]

        skill_reads = [
            e
            for e in tool_events
            if e.get("tool_name") == "read_file"
            and "four-levels-he-deck/SKILL.md" in str(e.get("args", ""))
        ]
        brief_reads = [
            e
            for e in tool_events
            if e.get("tool_name") == "read_file" and "brief.json" in str(e.get("args", ""))
        ]
        sources_reads = [
            e
            for e in tool_events
            if e.get("tool_name") == "read_file" and "sources.json" in str(e.get("args", ""))
        ]
        outline_writes = [
            str(e.get("args", {}).get("spec_path") or e.get("args", {}).get("file_path") or e.get("args", {}))
            for e in tool_events
            if e.get("tool_name") in ("write_file", "edit_file", "init_outline", "upsert_slides", "copy_outline")
            and "outline" in str(e.get("args", "")).lower()
        ]
        build_calls = [
            {
                "round": e.get("round"),
                "args": e.get("args"),
                "status": e.get("status"),
                "result_preview": e.get("result_preview"),
            }
            for e in tool_events
            if e.get("tool_name") == "build_deck"
        ]

        summary: dict[str, Any] = {
            "final_status": final_status,
            "provider": self.provider,
            "model": self.model_name,
            "elapsed_seconds": self.elapsed_seconds(),
            "generator_model_calls": self.generator_model_calls,
            "evaluator_model_calls": self.evaluator_model_calls,
            "tool_calls_total": len(tool_events),
            "limits": {
                "max_repair_rounds": self.limits.max_repair_rounds,
                "max_model_calls_per_round": self.limits.max_model_calls_per_round,
                "max_total_model_calls": self.limits.max_total_model_calls,
                "max_wall_clock_seconds": self.limits.max_wall_clock_seconds,
            },
            "proofs": {
                "skill_read_verified": len(skill_reads) >= 1,
                "brief_read_verified": len(brief_reads) >= 1,
                "sources_read_verified": len(sources_reads) >= 1,
                "outline_written_verified": len(outline_writes) >= 1,
                "build_deck_called_verified": len(build_calls) >= 1,
                "outline_write_paths": outline_writes,
                "build_deck_calls": build_calls,
            },
        }
        if extra_summary:
            summary.update(sanitize_obj(extra_summary))

        return {
            "summary": summary,
            "events": self.events,
        }

    def render_markdown(self, doc: dict[str, Any]) -> str:
        s = doc["summary"]
        p = s["proofs"]
        lines = [
            "# Sanitized Execution Trace Report",
            "",
            f"- **Final Status:** `{s['final_status']}`",
            f"- **Provider / Model:** `{s['provider']}` / `{s['model']}`",
            f"- **Elapsed Time:** `{s['elapsed_seconds']}s` (limit: `{s['limits']['max_wall_clock_seconds']}s`)",
            f"- **Generator Model Calls:** `{s['generator_model_calls']}` (limit: `{s['limits']['max_total_model_calls']}`)",
            f"- **Evaluator Model Calls:** `{s['evaluator_model_calls']}` (deterministic validator used as authoritative gate)",
            f"- **Total Tool Calls:** `{s['tool_calls_total']}`",
            "",
            "## Key Execution Proofs",
            "",
            f"- `SKILL.md` read via backend: **`{p['skill_read_verified']}`**",
            f"- `brief.json` read via backend: **`{p['brief_read_verified']}`**",
            f"- `sources.json` read via backend: **`{p['sources_read_verified']}`**",
            f"- Outline JSON written during run: **`{p['outline_written_verified']}`** (`{p['outline_write_paths']}`)",
            f"- `build_deck` tool invoked: **`{p['build_deck_called_verified']}`** (`{len(p['build_deck_calls'])}` call(s))",
            "",
            "## Chronological Event Log",
            "",
            "| # | Time (UTC) | Round | Type | Tool / Role | Details |",
            "| :-: | :--- | :-: | :--- | :--- | :--- |",
        ]
        for idx, ev in enumerate(doc["events"], start=1):
            etype = ev.get("event_type", "")
            rnd = ev.get("round", 0)
            ts = ev.get("timestamp", "")
            if etype == "model_call":
                actor = f"model ({ev.get('role')})"
                detail = f"call #{ev.get('call_index')} ({ev.get('duration_ms')}ms) -> tools={ev.get('requested_tools', [])}"
            elif etype == "tool_call":
                actor = f"`{ev.get('tool_name')}`"
                args_str = json.dumps(ev.get("args", {}), ensure_ascii=False)
                if len(args_str) > 120:
                    args_str = args_str[:117] + "..."
                detail = f"({ev.get('duration_ms')}ms, {ev.get('status')}) args={args_str}"
            else:
                actor = "host"
                detail = json.dumps(ev.get("detail", {}), ensure_ascii=False)
                if len(detail) > 140:
                    detail = detail[:137] + "..."
            detail = detail.replace("|", "\\|").replace("\n", " ")
            lines.append(f"| {idx} | `{ts}` | {rnd} | `{etype}` | {actor} | {detail} |")

        lines.append("")
        return "\n".join(lines)

    def save_trace(
        self,
        json_path: Path,
        md_path: Path,
        final_status: str,
        extra_summary: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        doc = self.build_trace_document(final_status=final_status, extra_summary=extra_summary)
        json_path.parent.mkdir(parents=True, exist_ok=True)
        json_path.write_text(json.dumps(doc, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
        md_path.write_text(self.render_markdown(doc), encoding="utf-8")
        return doc
