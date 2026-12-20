"""Validation tests for plugin manifest, assets, agent prompt, skills frontmatter, and global rules."""

from __future__ import annotations

import json
import re
import xml.etree.ElementTree as ET
from pathlib import Path

import pytest

from conftest import GLOBAL_RULES_DIR, PLUGIN_ROOT, V45_SKILL_DIR, V50_SKILL_DIR

# Official Antigravity plugin.json schema whitelist
PLUGIN_JSON_WHITELIST = {
    "$schema",
    "name",
    "displayName",
    "version",
    "description",
    "logo",
    "author",
    "homepage",
    "repository",
    "license",
    "keywords",
    "suggestedPrompts",
    "disabled",
}


def _parse_frontmatter(md_path: Path) -> tuple[dict[str, str], str]:
    text = md_path.read_text(encoding="utf-8")
    m = re.match(r"^---\r?\n(.*?)\r?\n---\r?\n(.*)$", text, flags=re.DOTALL)
    assert m is not None, f"Missing YAML frontmatter in {md_path}"
    fm_block, body = m.group(1), m.group(2)
    fm: dict[str, str] = {}
    current_key: str | None = None
    for line in fm_block.splitlines():
        if re.match(r"^[A-Za-z0-9_\-]+\s*:", line):
            k, v = line.split(":", 1)
            current_key = k.strip()
            fm[current_key] = v.strip().strip('"').strip("'")
        elif current_key and line.startswith((" ", "\t")):
            fm[current_key] = (fm[current_key] + " " + line.strip()).strip()
    return fm, body


def test_plugin_json_schema_and_fields():
    manifest_path = PLUGIN_ROOT / "plugin.json"
    assert manifest_path.is_file(), "plugin.json must exist at plugin root"
    data = json.loads(manifest_path.read_text(encoding="utf-8"))
    assert isinstance(data, dict)

    unknown_keys = set(data.keys()) - PLUGIN_JSON_WHITELIST
    assert not unknown_keys, f"plugin.json contains non-whitelisted keys: {unknown_keys}"

    assert data.get("name") == "starnote-notes"
    assert isinstance(data.get("displayName"), str) and data["displayName"].strip()
    assert isinstance(data.get("version"), str) and re.match(r"^\d+\.\d+\.\d+", data["version"])
    assert isinstance(data.get("description"), str) and len(data["description"].strip()) >= 20
    assert isinstance(data.get("logo"), str) and (PLUGIN_ROOT / data["logo"]).is_file()
    author = data.get("author")
    assert (isinstance(author, str) and author.strip()) or (
        isinstance(author, dict) and isinstance(author.get("name"), str) and author["name"].strip()
    )
    prompts = data.get("suggestedPrompts")
    assert isinstance(prompts, list) and len(prompts) >= 1
    assert all(isinstance(p, str) and p.strip() for p in prompts)


def test_logo_svg_valid_xml_and_viewbox():
    logo_path = PLUGIN_ROOT / "assets" / "logo.svg"
    assert logo_path.is_file()
    root = ET.fromstring(logo_path.read_text(encoding="utf-8"))
    assert root.tag.endswith("svg"), f"Unexpected root tag: {root.tag}"
    viewbox = root.attrib.get("viewBox", "")
    parts = viewbox.split()
    assert len(parts) == 4, f"logo.svg must have 4-number viewBox, got: {viewbox!r}"
    nums = [float(x) for x in parts]
    assert nums[2] > 0 and nums[3] > 0, f"viewBox width/height must be positive: {nums}"


def test_both_skills_exist_with_distinct_frontmatter_names():
    v45_skill = V45_SKILL_DIR / "SKILL.md"
    v50_skill = V50_SKILL_DIR / "SKILL.md"
    assert v45_skill.is_file(), f"Missing v4.5 SKILL.md at {v45_skill}"
    assert v50_skill.is_file(), f"Missing v5.0 SKILL.md at {v50_skill}"

    fm45, body45 = _parse_frontmatter(v45_skill)
    fm50, body50 = _parse_frontmatter(v50_skill)

    assert fm45.get("name"), "v4.5 SKILL.md missing frontmatter name"
    assert fm50.get("name"), "v5.0 SKILL.md missing frontmatter name"
    assert fm45["name"] != fm50["name"], (
        f"v4.5 and v5.0 skills must have distinct frontmatter names, both are {fm45['name']!r}"
    )
    assert fm45["name"] == "ppt-to-starnote-notes"
    assert fm50["name"] == "ppt-to-starnote-notes-v5"
    assert fm45.get("description") and fm50.get("description")
    assert len(body45.strip()) > 200
    assert len(body50.strip()) > 200


def test_starnote_worker_agent_valid():
    agent_path = PLUGIN_ROOT / "agents" / "starnote-worker.md"
    assert agent_path.is_file()
    fm, body = _parse_frontmatter(agent_path)
    assert fm.get("name") == "starnote-worker"
    assert isinstance(fm.get("description"), str) and len(fm["description"]) > 20
    assert len(body.strip()) > 100


def test_global_rules_exist_concise_and_preserve_invariants():
    plain_path = GLOBAL_RULES_DIR / "plain-explanation.md"
    ws_path = GLOBAL_RULES_DIR / "workspace-output.md"
    assert plain_path.is_file(), f"Missing {plain_path}"
    assert ws_path.is_file(), f"Missing {ws_path}"

    fm_plain, body_plain = _parse_frontmatter(plain_path)
    fm_ws, body_ws = _parse_frontmatter(ws_path)
    assert fm_plain.get("trigger") == "always_on"
    assert fm_ws.get("trigger") == "always_on"

    # Disciplined size bounds (concise, high-signal, well under 24KB per-file limit)
    plain_bytes = len(plain_path.read_bytes())
    ws_bytes = len(ws_path.read_bytes())
    assert plain_bytes <= 1350, f"plain-explanation.md too bloated: {plain_bytes} bytes"
    assert ws_bytes <= 2200, f"workspace-output.md too bloated: {ws_bytes} bytes"

    # Behavioral invariants preserved & strengthened in plain-explanation.md
    for token in ("精准触发", "禁止套用", "1 句话", "类比", "第 1 步", "预期结果", "踩坑", "主干"):
        assert token in body_plain, f"Missing invariant {token!r} in plain-explanation.md"

    # Behavioral & tool-compatibility invariants preserved & strengthened in workspace-output.md
    for token in (
        "./outputs/",
        "./.tmp/",
        "./.ai_notes/",
        "回滚脚本",
        "docs/",
        "browser_sandbox",
        "RequestFeedback: true",
        "agy-cmd",
        "agy-dart",
        "ctx_execute",
        ".git/info/exclude",
        "AGENTS.md",
        "GEMINI.md",
    ):
        assert token in body_ws, f"Missing invariant {token!r} in workspace-output.md"
