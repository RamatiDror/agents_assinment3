"""Unit tests for workspace path containment and build_deck security boundaries."""

from __future__ import annotations

import json
from pathlib import Path

import pytest

from src.security import (
    PathSecurityError,
    resolve_safe_output_path,
    resolve_safe_spec_path,
)
from src.tools import make_build_deck_tool


def test_resolve_safe_spec_path_accepts_virtual_and_relative(tmp_path: Path) -> None:
    ws = tmp_path / "workspace"
    (ws / "outlines").mkdir(parents=True)
    target = ws / "outlines" / "outline_v0.json"
    target.write_text("{}", encoding="utf-8")

    assert resolve_safe_spec_path("/outlines/outline_v0.json", ws) == target.resolve()
    assert resolve_safe_spec_path("outlines/outline_v0.json", ws) == target.resolve()


@pytest.mark.parametrize(
    "bad_spec",
    [
        "",
        "   ",
        "../secret.json",
        "/outlines/../../secret.json",
        r"C:\Windows\System32\config.json",
        r"D:/outside/outline.json",
        r"\\server\share\outline.json",
        "/outlines/not_json.txt",
        "/outlines/bad\x00.json",
    ],
)
def test_resolve_safe_spec_path_rejects_escapes(tmp_path: Path, bad_spec: str) -> None:
    ws = tmp_path / "workspace"
    ws.mkdir()
    with pytest.raises(PathSecurityError):
        resolve_safe_spec_path(bad_spec, ws)


def test_resolve_safe_output_path_accepts_bare_pptx(tmp_path: Path) -> None:
    out_dir = tmp_path / "outputs"
    out_dir.mkdir()
    resolved = resolve_safe_output_path("four_levels_v0.pptx", out_dir)
    assert resolved == (out_dir / "four_levels_v0.pptx").resolve()


@pytest.mark.parametrize(
    "bad_output",
    [
        "",
        "../escape.pptx",
        "..\\escape.pptx",
        "sub/deck.pptx",
        "sub\\deck.pptx",
        r"C:\Temp\escape.pptx",
        "/abs/deck.pptx",
        ".hidden.pptx",
        "deck..pptx",
        "deck.pdf",
        "deck.pptx\x00.txt",
    ],
)
def test_resolve_safe_output_path_rejects_escapes(tmp_path: Path, bad_output: str) -> None:
    out_dir = tmp_path / "outputs"
    out_dir.mkdir()
    with pytest.raises(PathSecurityError):
        resolve_safe_output_path(bad_output, out_dir)


def test_build_deck_tool_blocks_escape_and_writes_nothing(tmp_path: Path) -> None:
    ws = tmp_path / "workspace"
    out_dir = ws / "outputs"
    (ws / "outlines").mkdir(parents=True)
    out_dir.mkdir(parents=True)

    spec_file = ws / "outlines" / "mini.json"
    spec_file.write_text(json.dumps({}), encoding="utf-8")

    build_deck = make_build_deck_tool(ws, out_dir)

    res1 = build_deck.invoke({"spec_path": "/outlines/mini.json", "output_name": "../escape.pptx"})
    assert res1["status"] == "error"
    assert res1["error_code"] == "PATH_SECURITY_ERROR"
    assert res1["reopen_verified"] is False
    assert not (ws / "escape.pptx").exists()

    res2 = build_deck.invoke({"spec_path": "../../outside.json", "output_name": "safe.pptx"})
    assert res2["status"] == "error"
    assert res2["error_code"] == "PATH_SECURITY_ERROR"
    assert not (out_dir / "safe.pptx").exists()
