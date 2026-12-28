"""Phase A verification tests: environment config, sources.json, attribution, and local RTL/LTR PPTX smoke test."""

from __future__ import annotations

import json
import re
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt

from src.config import (
    DEFAULT_LLM_MODEL,
    DEFAULT_OPENROUTER_BASE_URL,
    PROJECT_ROOT,
    WORKSPACE_DIR,
    get_environment_report,
    get_llm_config,
    get_run_limits,
)


def test_config_resolves_openrouter_and_hides_secrets() -> None:
    cfg = get_llm_config()
    limits = get_run_limits()
    report = get_environment_report()

    assert cfg.provider == "openrouter"
    assert cfg.model == DEFAULT_LLM_MODEL
    assert cfg.base_url == DEFAULT_OPENROUTER_BASE_URL
    assert limits.max_repair_rounds <= 2
    assert limits.max_total_model_calls >= limits.max_model_calls_per_round

    serialized = json.dumps(report, ensure_ascii=False)
    assert "sk-or-" not in serialized, "Raw API key must never appear in environment report"
    assert report["core_packages"]["deepagents"] != "not-installed"
    assert report["core_packages"]["python-pptx"] != "not-installed"
    assert report["core_packages"]["langchain"] != "not-installed"
    assert report["core_packages"]["langgraph"] != "not-installed"


def test_env_example_and_gitignore_have_no_secrets() -> None:
    env_example = (PROJECT_ROOT / ".env.example").read_text(encoding="utf-8")
    gitignore = (PROJECT_ROOT / ".gitignore").read_text(encoding="utf-8")

    assert "sk-or-" not in env_example
    assert "sk-proj-" not in env_example
    assert "nvidia/nemotron-3.5-super-vl:free" in env_example
    assert re.search(r"^\.env$", gitignore, re.MULTILINE)


def test_sources_json_schema_and_completeness() -> None:
    sources_path = WORKSPACE_DIR / "sources.json"
    assert sources_path.is_file()
    data = json.loads(sources_path.read_text(encoding="utf-8"))
    sources = data.get("sources", [])
    assert len(sources) >= 12

    seen_ids: set[str] = set()
    required_keys = {"source_id", "title", "url", "source_type", "verified_date"}
    for item in sources:
        assert required_keys.issubset(item.keys())
        sid = item["source_id"]
        assert sid and sid not in seen_ids
        seen_ids.add(sid)
        assert item["title"].strip()
        assert item["url"].startswith("https://")
        assert item["source_type"].strip()
        assert re.fullmatch(r"\d{4}-\d{2}-\d{2}", item["verified_date"])

    urls = " ".join(item["url"] for item in sources)
    for expected in [
        "1_lab1.ipynb",
        "2_lab2.ipynb",
        "3_lab3.ipynb",
        "4_lab4.ipynb",
        "slide_kit.py",
        "fleet-slide/SKILL.md",
        "deepagents/skills",
        "deepagents/backends",
        "langgraph/graph-api",
        "langchain/agents",
        "python-pptx",
        "git-tag",
    ]:
        assert expected in urls, f"Expected source reference missing: {expected}"


def test_attribution_and_reference_facts_exist() -> None:
    attribution = (PROJECT_ROOT / "ATTRIBUTION.md").read_text(encoding="utf-8")
    assert "MIT License" in attribution
    assert "Ed Donner" in attribution
    assert "f940128b" in attribution

    facts_path = WORKSPACE_DIR / "skills" / "four-levels-he-deck" / "references" / "course_api_facts.md"
    facts = facts_path.read_text(encoding="utf-8")
    for token in ["ChatOpenAI", "StateGraph", "create_agent", "create_deep_agent", "AI101", "DB201", "course_lookup"]:
        assert token in facts


def test_local_small_pptx_rtl_ltr_smoke(tmp_path: Path) -> None:
    """Phase A local smoke check: build and reopen a minimal 2-slide Hebrew RTL + Python LTR deck without LLM."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    # Slide 1: Hebrew RTL text
    s1 = prs.slides.add_slide(prs.slide_layouts[6])
    tb1 = s1.shapes.add_textbox(Inches(0.6), Inches(0.6), Inches(12.0), Inches(1.2))
    p1 = tb1.text_frame.paragraphs[0]
    p1.text = "בדיקת עשן מקומית — עברית RTL"
    p1.font.name = "Segoe UI"
    p1.font.size = Pt(28)
    pPr1 = p1._p.get_or_add_pPr()
    pPr1.set("rtl", "1")
    pPr1.set("algn", "r")
    s1.notes_slide.notes_text_frame.text = "הערת מרצה לבדיקת פתיחה מחדש של שקופית בעברית."

    # Slide 2: Python LTR monospace code
    s2 = prs.slides.add_slide(prs.slide_layouts[6])
    tb2 = s2.shapes.add_textbox(Inches(0.6), Inches(0.6), Inches(12.0), Inches(2.0))
    p2 = tb2.text_frame.paragraphs[0]
    p2.text = 'COURSE_DATA = {"AI101": {"name": "AI Engineering", "prerequisite": "Python"}}'
    p2.font.name = "Consolas"
    p2.font.size = Pt(14)
    pPr2 = p2._p.get_or_add_pPr()
    pPr2.set("rtl", "0")
    pPr2.set("algn", "l")
    s2.notes_slide.notes_text_frame.text = "הערת מרצה לבדיקת בלוק קוד Python משמאל לימין."

    out = tmp_path / "phase_a_smoke.pptx"
    prs.save(out)

    # Reopen and verify
    reopened = Presentation(out)
    assert len(reopened.slides) == 2

    r_p1 = reopened.slides[0].shapes[0].text_frame.paragraphs[0]
    assert "עברית RTL" in r_p1.text
    assert r_p1._p.pPr.get("rtl") == "1"
    assert r_p1._p.pPr.get("algn") == "r"
    assert "הערת מרצה" in reopened.slides[0].notes_slide.notes_text_frame.text

    r_p2 = reopened.slides[1].shapes[0].text_frame.paragraphs[0]
    assert "COURSE_DATA" in r_p2.text
    assert r_p2._p.pPr.get("rtl") == "0"
    assert r_p2._p.pPr.get("algn") == "l"
    assert r_p2.font.name == "Consolas"
