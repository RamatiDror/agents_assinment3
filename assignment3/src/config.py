"""Environment loading, OpenRouter/OpenAI model configuration, and run guardrails.

Original module authored for Assignment 3. Never logs or exposes raw API keys.
"""

from __future__ import annotations

import os
import platform
import sys
from dataclasses import asdict, dataclass
from importlib.metadata import PackageNotFoundError, version
from pathlib import Path
from typing import Any

from dotenv import find_dotenv, load_dotenv
from langchain_openai import ChatOpenAI

PROJECT_ROOT = Path(__file__).resolve().parent.parent
WORKSPACE_DIR = PROJECT_ROOT / "workspace"
SKILLS_DIR = WORKSPACE_DIR / "skills"
OUTLINES_DIR = WORKSPACE_DIR / "outlines"
OUTPUTS_DIR = WORKSPACE_DIR / "outputs"
DELIVERABLES_DIR = PROJECT_ROOT / "deliverables"
REPORTS_DIR = DELIVERABLES_DIR / "reports"

DEFAULT_OPENROUTER_BASE_URL = "https://openrouter.ai/api/v1"
DEFAULT_LLM_MODEL = "nvidia/nemotron-3.5-super-vl:free"

POWERPOINT_CANDIDATE_PATHS = (
    Path(r"C:\Program Files\Microsoft Office\root\Office16\POWERPNT.EXE"),
    Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\POWERPNT.EXE"),
)

CORE_PACKAGES = (
    "langchain",
    "langgraph",
    "langchain-openai",
    "deepagents",
    "pydantic",
    "python-pptx",
    "python-dotenv",
    "PyYAML",
    "pywin32",
    "PyMuPDF",
    "ipykernel",
    "nbclient",
    "nbconvert",
    "pytest",
)

API_KEY_ENV_CANDIDATES = (
    "Open_Router_Key",
    "OPEN_ROUTER_KEY",
    "OPENROUTER_API_KEY",
    "OPENAI_API_KEY",
)


@dataclass(frozen=True)
class RunLimits:
    """Explicit bounded-execution limits for agent runs and automatic repairs."""

    max_repair_rounds: int = 2
    max_model_calls_per_round: int = 25
    max_total_model_calls: int = 50
    max_wall_clock_seconds: int = 900
    llm_timeout_seconds: int = 75
    llm_max_retries: int = 1
    llm_min_call_interval_sec: float = 2.0


@dataclass(frozen=True)
class LLMConfig:
    """Resolved model configuration (API key value is intentionally excluded from display)."""

    provider: str
    model: str
    base_url: str | None
    api_key_env_var: str | None
    api_key_configured: bool
    langsmith_tracing: bool
    langsmith_project: str


def load_project_env(env_path: Path | None = None, override: bool = False) -> Path | None:
    """Load environment variables from assignment3/.env if present."""
    target = env_path or (PROJECT_ROOT / ".env")
    if target.is_file():
        load_dotenv(dotenv_path=target, override=override)
        return target
    discovered = find_dotenv(usecwd=True)
    if discovered:
        load_dotenv(dotenv_path=discovered, override=override)
        return Path(discovered)
    return None


def _resolve_api_key() -> tuple[str | None, str | None]:
    """Return (env_var_name, secret_value) without logging the secret."""
    for name in API_KEY_ENV_CANDIDATES:
        val = os.getenv(name, "").strip()
        if val and not val.lower().startswith("your_"):
            return name, val
    return None, None


def get_run_limits() -> RunLimits:
    """Read bounded-execution limits from environment, capping repairs at <= 2."""
    load_project_env()
    raw_repairs = int(os.getenv("MAX_REPAIR_ROUNDS", "2"))
    # Assignment hard rule: at most 2 automatic repair rounds after initial build.
    clamped_repairs = max(0, min(raw_repairs, 2))
    return RunLimits(
        max_repair_rounds=clamped_repairs,
        max_model_calls_per_round=int(os.getenv("MAX_MODEL_CALLS_PER_ROUND", "25")),
        max_total_model_calls=int(os.getenv("MAX_TOTAL_MODEL_CALLS", "50")),
        max_wall_clock_seconds=int(os.getenv("MAX_WALL_CLOCK_SECONDS", "900")),
        llm_timeout_seconds=int(os.getenv("LLM_TIMEOUT_SECONDS", "75")),
        llm_max_retries=int(os.getenv("LLM_MAX_RETRIES", "1")),
        llm_min_call_interval_sec=float(os.getenv("LLM_MIN_CALL_INTERVAL_SEC", "2.0")),
    )


def get_llm_config() -> LLMConfig:
    """Resolve provider, model name, and base URL without exposing credentials."""
    load_project_env()
    key_var, key_val = _resolve_api_key()
    explicit_base = os.getenv("OPENAI_BASE_URL", "").strip() or None
    model = os.getenv("LLM_MODEL", "").strip() or DEFAULT_LLM_MODEL

    is_openrouter = (
        (key_var in ("Open_Router_Key", "OPEN_ROUTER_KEY", "OPENROUTER_API_KEY"))
        or (key_val is not None and key_val.startswith("sk-or-"))
        or (explicit_base is not None and "openrouter.ai" in explicit_base.lower())
        or (":free" in model)
    )

    if is_openrouter:
        provider = "openrouter"
        base_url = explicit_base or DEFAULT_OPENROUTER_BASE_URL
    else:
        provider = "openai"
        base_url = explicit_base

    langsmith_enabled = os.getenv("LANGSMITH_TRACING", "false").strip().lower() in {
        "1",
        "true",
        "yes",
    }
    langsmith_project = os.getenv("LANGSMITH_PROJECT", "assignment3-deep-agent-deck").strip()

    return LLMConfig(
        provider=provider,
        model=model,
        base_url=base_url,
        api_key_env_var=key_var,
        api_key_configured=bool(key_val),
        langsmith_tracing=langsmith_enabled,
        langsmith_project=langsmith_project,
    )


def get_chat_model(
    model_override: str | None = None,
    temperature: float = 0.2,
    max_tokens: int | None = None,
) -> ChatOpenAI:
    """Build a configured ChatOpenAI instance targeting OpenRouter or OpenAI."""
    cfg = get_llm_config()
    limits = get_run_limits()
    _, key_val = _resolve_api_key()
    if not key_val:
        raise RuntimeError(
            "No API key found. Create assignment3/.env (based on .env.example) "
            "and set OPENROUTER_API_KEY (or Open_Router_Key / OPENAI_API_KEY)."
        )

    kwargs: dict[str, Any] = {
        "model": model_override or cfg.model,
        "api_key": key_val,
        "temperature": temperature,
        "timeout": limits.llm_timeout_seconds,
        "max_retries": limits.llm_max_retries,
    }
    if cfg.base_url:
        kwargs["base_url"] = cfg.base_url
    if cfg.provider == "openrouter":
        kwargs["default_headers"] = {
            "HTTP-Referer": "https://github.com/RamatiDror",
            "X-Title": "Agents Architecture Assignment 3",
        }
        chosen_model = model_override or cfg.model
        if "nemotron" in chosen_model.lower():
            # Cap reasoning token budget so internal thinking cannot starve tool-call output
            kwargs["extra_body"] = {"reasoning": {"max_tokens": 300}}
    if max_tokens is not None:
        kwargs["max_tokens"] = max_tokens
    return ChatOpenAI(**kwargs)


def _pkg_version(name: str) -> str:
    try:
        return version(name)
    except PackageNotFoundError:
        return "not-installed"


def detect_powerpoint_path() -> str | None:
    """Return the local Microsoft PowerPoint executable path if installed."""
    for p in POWERPOINT_CANDIDATE_PATHS:
        if p.is_file():
            return str(p)
    return None


def get_environment_report() -> dict[str, Any]:
    """Return a sanitized, JSON-serializable snapshot of runtime, packages, model, and export tools."""
    cfg = get_llm_config()
    limits = get_run_limits()
    ppt_path = detect_powerpoint_path()
    return {
        "python_version": platform.python_version(),
        "python_full": sys.version.splitlines()[0],
        "platform": platform.platform(),
        "llm": asdict(cfg),
        "limits": asdict(limits),
        "core_packages": {pkg: _pkg_version(pkg) for pkg in CORE_PACKAGES},
        "export_dependencies": {
            "powerpoint_com_available": ppt_path is not None,
            "powerpoint_executable": ppt_path,
            "pywin32": _pkg_version("pywin32"),
            "PyMuPDF": _pkg_version("PyMuPDF"),
            "pdf_export_method": (
                "Microsoft PowerPoint COM automation (SaveAs ppSaveAsPDF=32) + PyMuPDF PNG rendering"
                if ppt_path
                else "Manual export via PowerPoint (no COM executable detected)"
            ),
        },
    }
