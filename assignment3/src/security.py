"""Workspace path containment guards for custom Python tools.

IMPORTANT SECURITY NOTE:
Deep Agents' FilesystemBackend(virtual_mode=True) sandboxes only the built-in
file tools (read_file, write_file, edit_file, ls, glob, grep). Custom Python
@tool functions (such as build_deck) execute directly in the host Python
process and MUST enforce strict path containment themselves.

Original module authored for Assignment 3. All code and comments are in English.
"""

from __future__ import annotations

import re
from pathlib import Path, PurePosixPath, PureWindowsPath

SAFE_PPTX_FILENAME_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9._-]{0,119}\.pptx$")


class PathSecurityError(ValueError):
    """Raised when an input or output path attempts to escape the allowed workspace."""

    error_code: str = "PATH_SECURITY_ERROR"


def _has_forbidden_raw_syntax(raw_path: str) -> str | None:
    """Return a rejection reason if raw_path contains null bytes, drive letters, UNC prefixes, or traversal."""
    if not isinstance(raw_path, str) or not raw_path.strip():
        return "Path must be a non-empty string."
    if "\x00" in raw_path:
        return "Path contains forbidden null byte."
    stripped = raw_path.strip()
    if stripped.startswith(("\\\\", "//")):
        return f"UNC/network paths are forbidden: {raw_path!r}"
    win_path = PureWindowsPath(stripped)
    if win_path.drive:
        return f"Absolute host drive paths are forbidden: {raw_path!r}"
    if ":" in stripped:
        return f"Colon / drive syntax is forbidden: {raw_path!r}"
    # Check both POSIX and Windows segments for parent directory traversal
    parts = re.split(r"[\\/]+", stripped)
    if any(part == ".." for part in parts):
        return f"Parent directory traversal ('..') is forbidden: {raw_path!r}"
    return None


def resolve_safe_spec_path(spec_path: str, workspace_root: Path) -> Path:
    """Resolve a virtual ('/outlines/x.json') or relative JSON spec path strictly inside workspace_root.

    Rejects Windows drive letters, UNC paths, '..', symlinks escaping workspace_root,
    and non-JSON file extensions.
    """
    reason = _has_forbidden_raw_syntax(spec_path)
    if reason:
        raise PathSecurityError(f"Invalid spec_path: {reason}")

    cleaned = spec_path.strip().replace("\\", "/")
    # Strip leading virtual root slash used by FilesystemBackend(virtual_mode=True)
    rel_str = cleaned.lstrip("/")
    if not rel_str:
        raise PathSecurityError("spec_path cannot point to the workspace root directory itself.")

    posix_parts = PurePosixPath(rel_str).parts
    if any(part in ("..", "") for part in posix_parts):
        raise PathSecurityError(f"Invalid path segments in spec_path: {spec_path!r}")

    root_resolved = workspace_root.resolve()
    candidate = (root_resolved / Path(*posix_parts)).resolve()

    if not candidate.is_relative_to(root_resolved):
        raise PathSecurityError(
            f"Resolved spec_path escapes allowed workspace root: {spec_path!r}"
        )
    if candidate.suffix.lower() != ".json":
        raise PathSecurityError(f"spec_path must point to a .json file, got: {spec_path!r}")

    return candidate


def resolve_safe_output_path(output_name: str, outputs_dir: Path) -> Path:
    """Validate that output_name is a bare .pptx filename contained directly inside outputs_dir.

    Rejects absolute paths, directory separators ('/' or '\\'), '..', drive letters,
    hidden filenames, and non-.pptx extensions.
    """
    reason = _has_forbidden_raw_syntax(output_name)
    if reason:
        raise PathSecurityError(f"Invalid output_name: {reason}")

    stripped = output_name.strip()
    if "/" in stripped or "\\" in stripped:
        raise PathSecurityError(
            f"output_name must be a bare filename without directory separators: {output_name!r}"
        )
    if ".." in stripped:
        raise PathSecurityError(f"Traversal pattern '..' is forbidden in output_name: {output_name!r}")
    if not SAFE_PPTX_FILENAME_RE.fullmatch(stripped):
        raise PathSecurityError(
            "output_name must match ^[A-Za-z0-9][A-Za-z0-9._-]{0,119}\\.pptx$, "
            f"got: {output_name!r}"
        )

    out_root = outputs_dir.resolve()
    candidate = (out_root / stripped).resolve()

    if not candidate.is_relative_to(out_root) or candidate.parent != out_root:
        raise PathSecurityError(
            f"Resolved output_name escapes allowed outputs directory: {output_name!r}"
        )

    return candidate
