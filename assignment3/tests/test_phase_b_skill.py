"""Phase B verification tests: real SKILL.md structure, references, backend access, and Deep Agent skill discovery."""

from __future__ import annotations

import re
from pathlib import Path

import yaml
from deepagents import create_deep_agent
from deepagents.backends import FilesystemBackend
from deepagents.middleware.skills import (
    MAX_SKILL_DESCRIPTION_LENGTH,
    MAX_SKILL_FILE_SIZE,
    MAX_SKILL_NAME_LENGTH,
)
from langchain_openai import ChatOpenAI

from src.config import SKILLS_DIR, WORKSPACE_DIR

SKILL_DIR = SKILLS_DIR / "four-levels-he-deck"
SKILL_FILE = SKILL_DIR / "SKILL.md"
REFERENCES_DIR = SKILL_DIR / "references"


def _parse_frontmatter(text: str) -> tuple[dict, str]:
    match = re.match(r"^---\r?\n(.*?)\r?\n---\r?\n(.*)$", text, re.DOTALL)
    assert match is not None, "SKILL.md must start with a valid YAML frontmatter block delimited by ---"
    meta = yaml.safe_load(match.group(1))
    assert isinstance(meta, dict), "YAML frontmatter must parse into a dictionary"
    return meta, match.group(2)


def test_skill_frontmatter_and_size_limits() -> None:
    assert SKILL_FILE.is_file(), f"Missing skill file: {SKILL_FILE}"
    raw = SKILL_FILE.read_text(encoding="utf-8")
    assert len(raw.encode("utf-8")) <= MAX_SKILL_FILE_SIZE

    meta, body = _parse_frontmatter(raw)
    assert meta.get("name") == "four-levels-he-deck"
    assert len(meta["name"]) <= MAX_SKILL_NAME_LENGTH

    desc = meta.get("description", "")
    assert isinstance(desc, str) and len(desc.strip()) >= 40
    assert len(desc) <= MAX_SKILL_DESCRIPTION_LENGTH
    assert "Hebrew" in desc and "LangChain" in desc
    assert len(body.strip()) > 1000


def test_skill_contains_required_operational_sections_and_no_todos() -> None:
    raw = SKILL_FILE.read_text(encoding="utf-8")
    assert not re.search(
        r"\b(TODO|TBD|FIXME)\s*:", raw
    ), "SKILL.md must not contain unfinished TODO:/TBD:/FIXME: skeleton items"

    required_tokens = [
        "## When to Use",
        "## End-to-End Workflow",
        "## Hebrew RTL, Python LTR, Layout & Density Rules",
        "/brief.json",
        "/sources.json",
        "build_deck",
        "output_name",
        "20-24",
        "20-60",
        "2 automatic repair rounds",
        "measured_local",
        "illustrative_llm",
        'rtl="1"',
        'rtl="0"',
        "Consolas",
        "Segoe UI",
        "PATH_SECURITY_ERROR",
        "references/course_api_facts.md",
        "references/slide_schema_contract.md",
    ]
    for token in required_tokens:
        assert token in raw, f"Expected required guidance token missing in SKILL.md: {token}"


def test_skill_supporting_references_exist_and_have_no_todos() -> None:
    expected_refs = [
        REFERENCES_DIR / "course_api_facts.md",
        REFERENCES_DIR / "slide_schema_contract.md",
    ]
    for ref_path in expected_refs:
        assert ref_path.is_file(), f"Missing skill reference file: {ref_path}"
        content = ref_path.read_text(encoding="utf-8")
        assert len(content) > 500
        assert not re.search(r"\b(TODO|TBD|FIXME)\b", content)

    contract = (REFERENCES_DIR / "slide_schema_contract.md").read_text(encoding="utf-8")
    for slide_type in [
        "cover",
        "explanation",
        "architecture",
        "code_example",
        "outcome_limitation",
        "comparison_table",
        "process_diagram",
        "summary",
        "sources",
    ]:
        assert f'"{slide_type}"' in contract, f"Missing slide_type contract: {slide_type}"


def test_skill_accessible_via_virtual_filesystem_backend() -> None:
    backend = FilesystemBackend(root_dir=str(WORKSPACE_DIR), virtual_mode=True)

    ls_skill = backend.ls("/skills/four-levels-he-deck")
    assert ls_skill.error is None
    paths = {entry["path"] for entry in ls_skill.entries}
    assert "/skills/four-levels-he-deck/SKILL.md" in paths
    assert "/skills/four-levels-he-deck/references/" in paths

    read_skill = backend.read("/skills/four-levels-he-deck/SKILL.md", offset=0, limit=50)
    assert read_skill.error is None
    content = read_skill.file_data["content"]
    assert "name: four-levels-he-deck" in content

    read_contract = backend.read(
        "/skills/four-levels-he-deck/references/slide_schema_contract.md",
        offset=0,
        limit=30,
    )
    assert read_contract.error is None
    assert "DeckSpec" in read_contract.file_data["content"]


def test_create_deep_agent_accepts_workspace_skill_without_llm_call() -> None:
    """Verify Deep Agent compiles cleanly with FilesystemBackend(virtual_mode=True) and skills=['/skills/']."""
    backend = FilesystemBackend(root_dir=str(WORKSPACE_DIR), virtual_mode=True)
    dummy_model = ChatOpenAI(model="nvidia/nemotron-3.5-super-vl:free", api_key="test-key-no-network")
    agent = create_deep_agent(
        model=dummy_model,
        backend=backend,
        skills=["/skills/"],
        system_prompt="Follow the four-levels-he-deck skill when creating presentations.",
    )
    assert agent is not None
    assert hasattr(agent, "invoke")
