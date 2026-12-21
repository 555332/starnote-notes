#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Shared state I/O, atomic JSON writes, natural sorting, Win32 UTF-8 stdio,
and safe workspace-relative path validation for ppt-to-starnote-notes v4.5.
"""

from __future__ import annotations

import datetime as dt
import json
import os
import re
import sys
import tempfile
from pathlib import Path, PurePosixPath
from typing import Any, Dict, List, Optional, Tuple


def setup_win32_utf8_stdio() -> None:
    """Reconfigure stdout/stderr to UTF-8 on Windows to prevent GBK encoding errors."""
    if sys.platform == "win32":
        for stream in (sys.stdout, sys.stderr):
            try:
                if hasattr(stream, "reconfigure"):
                    stream.reconfigure(encoding="utf-8", errors="replace")
            except (AttributeError, OSError, ValueError):
                pass


def now_iso() -> str:
    return dt.datetime.now().isoformat(timespec="seconds")


def natural_sort_key(text: str) -> List[Any]:
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", str(text))]


def safe_filename(name: str, max_len: int = 48) -> str:
    cleaned = re.sub(r'[\\/:*?"<>|\s]+', "_", str(name)).strip("_")
    return cleaned[:max_len] or "chapter"


def rel_to_workspace(path: Path, workspace: Path) -> str:
    """Return a POSIX workspace-relative path, falling back to POSIX absolute if outside."""
    try:
        return path.resolve().relative_to(workspace.resolve()).as_posix()
    except ValueError:
        try:
            return path.relative_to(workspace).as_posix()
        except ValueError:
            return path.as_posix()


_RE_WIN_DRIVE = re.compile(r"^[A-Za-z]:")


def safe_workspace_relpath(workspace: Path, rel_path: Any) -> Tuple[Optional[Path], Optional[str]]:
    """
    Validate that `rel_path` is a safe workspace-relative path:
    - Rejects empty / non-string values
    - Rejects absolute paths (POSIX `/...`, Windows `C:...`, UNC `\\\\...`)
    - Rejects `..` path traversal components
    - Verifies resolved path stays inside `workspace.resolve()`

    Returns `(resolved_path, None)` on success or `(None, reason)` on failure.
    """
    if not isinstance(rel_path, str) or not rel_path.strip():
        return None, "路径为空"
    raw = rel_path.strip()
    if raw.startswith(("/", "\\")) or _RE_WIN_DRIVE.match(raw):
        return None, f"禁止使用绝对路径 -> {raw}"
    norm = raw.replace("\\", "/")
    if norm.startswith("/") or _RE_WIN_DRIVE.match(norm):
        return None, f"禁止使用绝对路径 -> {raw}"
    if Path(raw).is_absolute():
        return None, f"禁止使用绝对路径 -> {raw}"

    parts = PurePosixPath(norm).parts
    if ".." in parts:
        return None, f"禁止包含路径穿越 '..' -> {raw}"

    ws_root = workspace.resolve()
    try:
        resolved = (ws_root / norm).resolve()
    except Exception as exc:
        return None, f"非法路径 ({exc}) -> {raw}"

    try:
        resolved.relative_to(ws_root)
    except ValueError:
        return None, f"路径越出工作区边界 -> {raw}"
    return resolved, None


def atomic_write_text(path: Path, text: str, encoding: str = "utf-8") -> None:
    """Atomically write UTF-8 text via a sibling temporary file and os.replace()."""
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp_path: Optional[Path] = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            encoding=encoding,
            dir=str(path.parent),
            prefix=f".{path.name}.",
            suffix=".tmp",
            delete=False,
        ) as tf:
            tmp_path = Path(tf.name)
            tf.write(text)
            tf.flush()
            try:
                os.fsync(tf.fileno())
            except OSError:
                pass
        os.replace(str(tmp_path), str(path))
    except Exception:
        if tmp_path is not None and tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise


def atomic_write_json(
    path: Path,
    obj: Any,
    *,
    indent: Optional[int] = 2,
    separators: Optional[Tuple[str, str]] = None,
) -> None:
    payload = json.dumps(obj, ensure_ascii=False, indent=indent, separators=separators)
    atomic_write_text(path, payload, encoding="utf-8")


def load_build_state(meta_dir: Path) -> Dict[str, Any]:
    state_file = meta_dir / "build_state.json"
    if state_file.exists():
        try:
            loaded = json.loads(state_file.read_text(encoding="utf-8"))
            if isinstance(loaded, dict):
                loaded.setdefault("prep", {})
                loaded.setdefault("validation", {})
                loaded.setdefault("compiled", {})
                return loaded
        except (OSError, json.JSONDecodeError, ValueError) as exc:
            print(f"[WARN] 读取 build_state.json 失败，已重置默认状态: {exc}", file=sys.stderr)
    return {"updated_at": now_iso(), "prep": {}, "validation": {}, "compiled": {}}


def save_build_state(meta_dir: Path, state: Dict[str, Any]) -> None:
    meta_dir.mkdir(parents=True, exist_ok=True)
    state["updated_at"] = now_iso()
    atomic_write_json(meta_dir / "build_state.json", state, indent=2)


def update_build_state_section(meta_dir: Path, section: str, updates: Dict[str, Any]) -> Dict[str, Any]:
    state = load_build_state(meta_dir)
    sec_dict = state.setdefault(section, {})
    if isinstance(sec_dict, dict):
        sec_dict.update(updates)
    else:
        state[section] = dict(updates)
    save_build_state(meta_dir, state)
    return state
