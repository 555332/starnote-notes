"""Lossless automatic migration from v4 StarNote chapter JSON & course_config.json to v5."""

from __future__ import annotations

import copy
import json
from pathlib import Path
from typing import Any, Dict, List, Tuple

from .model import (
    SCHEMA_VERSION,
    BlockType,
    CalloutStyle,
    FigureKind,
    VALID_CALLOUT_STYLES,
    VALID_FIGURE_KINDS,
    infer_exercise_origin,
)


def _norm_anchor(img: Dict[str, Any]) -> str:
    raw = str(img.get("after") or img.get("anchor") or img.get("position") or "").strip().lower()
    if not raw or raw in ("default", "auto", "inline"):
        return "_default"
    return raw


def _make_figure_block(img: Dict[str, Any], is_aux: bool) -> Dict[str, Any]:
    raw_kind = str(img.get("kind") or "").strip().lower()
    if raw_kind in VALID_FIGURE_KINDS:
        kind = raw_kind
    elif is_aux or "非原图" in str(img.get("caption", "")):
        kind = FigureKind.AUX_IMAGE.value
    else:
        kind = FigureKind.PDF_RASTER.value

    layout = str(img.get("layout") or "inline").strip().lower()
    if layout not in ("inline", "full"):
        layout = "full" if is_aux else "inline"

    blk: Dict[str, Any] = {
        "type": BlockType.FIGURE.value,
        "kind": kind,
        "file": str(img.get("file", "") or "").replace("\\", "/").strip(),
        "caption": str(img.get("caption", "") or "").strip(),
        "layout": layout,
    }
    if img.get("source"):
        blk["source"] = str(img["source"]).strip()
    if img.get("legend"):
        blk["legend"] = str(img["legend"]).strip()
    if img.get("is_dir_slide"):
        blk["is_dir_slide"] = True
    return blk


def _migrate_exercise(ex: Dict[str, Any], placement: str) -> Dict[str, Any]:
    out = copy.deepcopy(ex)
    out["origin"] = infer_exercise_origin(out, placement=placement)
    if "question" in out and not out.get("stem"):
        out["stem"] = out.pop("question")
    if isinstance(out.get("figures"), list):
        norm_figs = []
        for fig in out["figures"]:
            if isinstance(fig, dict):
                nf = copy.deepcopy(fig)
                if isinstance(nf.get("file"), str):
                    nf["file"] = nf["file"].replace("\\", "/").strip()
                if "kind" not in nf:
                    is_aux = bool(nf.get("is_aux")) or "非原图" in str(nf.get("caption", ""))
                    nf["kind"] = FigureKind.AUX_IMAGE.value if is_aux else FigureKind.PDF_RASTER.value
                norm_figs.append(nf)
        out["figures"] = norm_figs
    return out


def _migrate_kp(kp: Dict[str, Any]) -> Dict[str, Any]:
    # Already v5 KP with explicit blocks? Normalize gently and preserve idempotently.
    if isinstance(kp.get("blocks"), list):
        out = copy.deepcopy(kp)
        out.setdefault("source_slides", [])
        out.setdefault("exam_level", "")
        norm_blocks: List[Dict[str, Any]] = []
        for blk in out["blocks"]:
            if not isinstance(blk, dict):
                continue
            nb = copy.deepcopy(blk)
            if nb.get("type") == BlockType.EXERCISE.value and isinstance(nb.get("exercise"), dict):
                nb["exercise"] = _migrate_exercise(nb["exercise"], placement="kp")
            norm_blocks.append(nb)
        out["blocks"] = norm_blocks
        return out

    # Collect v4 original_images & aux_figures by anchor key
    buckets: Dict[str, List[Dict[str, Any]]] = {}
    for oimg in kp.get("original_images") or []:
        if isinstance(oimg, dict):
            buckets.setdefault(_norm_anchor(oimg), []).append(_make_figure_block(oimg, is_aux=False))
    for aimg in kp.get("aux_figures") or []:
        if isinstance(aimg, dict):
            buckets.setdefault(_norm_anchor(aimg), []).append(_make_figure_block(aimg, is_aux=True))

    blocks: List[Dict[str, Any]] = []

    def _flush(anchor_key: str) -> None:
        figs = buckets.pop(anchor_key, [])
        if figs:
            blocks.extend(figs)

    # 1. definition
    def_val = kp.get("definition")
    if def_val:
        blocks.append({"type": BlockType.DEFINITION.value, "content": copy.deepcopy(def_val)})
        _flush("definition")

    # 2. mechanism (support per-item anchors like mechanism:0)
    mech_val = kp.get("mechanism")
    mech_title = str(kp.get("mechanism_title") or "").strip()
    has_mech_idx = isinstance(mech_val, list) and any(k.startswith("mechanism:") for k in buckets)
    if has_mech_idx and isinstance(mech_val, list):
        for idx, item in enumerate(mech_val):
            blk: Dict[str, Any] = {"type": BlockType.MECHANISM.value, "content": copy.deepcopy(item)}
            if idx == 0 and mech_title:
                blk["title"] = mech_title
            blocks.append(blk)
            _flush(f"mechanism:{idx}")
        _flush("mechanism")
    elif mech_val:
        blk = {"type": BlockType.MECHANISM.value, "content": copy.deepcopy(mech_val)}
        if mech_title:
            blk["title"] = mech_title
        blocks.append(blk)
        _flush("mechanism")

    # 3. steps
    steps_val = kp.get("steps")
    if steps_val:
        blk = {"type": BlockType.STEPS.value, "items": copy.deepcopy(steps_val)}
        if kp.get("steps_title"):
            blk["title"] = str(kp["steps_title"]).strip()
        blocks.append(blk)
        _flush("steps")

    # Default figures sit right after core explanation & steps
    _flush("_default")

    # 4. formulas
    formulas_val = kp.get("formulas")
    if formulas_val:
        blocks.append({"type": BlockType.FORMULA.value, "items": copy.deepcopy(formulas_val)})
        _flush("formulas")

    # 5. code
    code_val = kp.get("code")
    if code_val:
        if isinstance(code_val, dict):
            c_blk: Dict[str, Any] = {
                "type": BlockType.CODE.value,
                "code": str(code_val.get("code", "")),
            }
            if code_val.get("title"):
                c_blk["title"] = str(code_val["title"]).strip()
            if code_val.get("language"):
                c_blk["language"] = str(code_val["language"]).strip()
            if code_val.get("notes"):
                c_blk["notes"] = str(code_val["notes"])
            blocks.append(c_blk)
        elif isinstance(code_val, str) and code_val.strip():
            blocks.append({"type": BlockType.CODE.value, "code": code_val})
        _flush("code")

    # 6. fields
    fields_val = kp.get("fields")
    if fields_val:
        norm_fields = []
        for f in fields_val:
            if isinstance(f, dict):
                norm_fields.append({
                    "name": str(f.get("name", "")),
                    "size_or_type": str(f.get("size_or_type", f.get("size", ""))),
                    "meaning": str(f.get("meaning", "")),
                })
        if norm_fields:
            blocks.append({"type": BlockType.FIELDS.value, "items": norm_fields})
            _flush("fields")

    # 7. tables
    tables_val = kp.get("tables") or []
    for t_idx, tbl in enumerate(tables_val):
        if isinstance(tbl, dict):
            t_blk: Dict[str, Any] = {
                "type": BlockType.TABLE.value,
                "headers": copy.deepcopy(tbl.get("headers") or []),
                "rows": copy.deepcopy(tbl.get("rows") or []),
            }
            if tbl.get("title"):
                t_blk["title"] = str(tbl["title"]).strip()
            blocks.append(t_blk)
            _flush(f"tables:{t_idx}")
    if tables_val:
        _flush("tables")

    # 8. examples
    examples_val = kp.get("examples") or []
    for ex_item in examples_val:
        if ex_item:
            blocks.append({"type": BlockType.EXAMPLE.value, "content": copy.deepcopy(ex_item)})
    if examples_val:
        _flush("examples")

    # Flush any remaining unmatched figure anchors (zero-loss guarantee)
    for rem_key in list(buckets.keys()):
        _flush(rem_key)

    # 9. pitfalls
    pitfalls_val = kp.get("pitfalls")
    if pitfalls_val:
        blocks.append({"type": BlockType.PITFALL.value, "items": copy.deepcopy(pitfalls_val)})

    # 10. callouts
    for co in kp.get("callouts") or []:
        if not isinstance(co, dict):
            continue
        raw_style = str(co.get("style") or "exam").strip().lower()
        style = raw_style if raw_style in VALID_CALLOUT_STYLES else CalloutStyle.TIP.value
        c_blk = {
            "type": BlockType.CALLOUT.value,
            "style": style,
            "content": copy.deepcopy(co.get("content", "")),
        }
        if co.get("heading"):
            c_blk["heading"] = str(co["heading"]).strip()
        blocks.append(c_blk)

    # 11. inline exercises
    for iex in kp.get("exercises") or []:
        if isinstance(iex, dict):
            blocks.append({
                "type": BlockType.EXERCISE.value,
                "exercise": _migrate_exercise(iex, placement="kp"),
            })

    # 12. inline exercise_refs
    if kp.get("exercise_refs"):
        blocks.append({
            "type": BlockType.EXERCISE_REF.value,
            "refs": copy.deepcopy(kp["exercise_refs"]),
        })

    out_kp: Dict[str, Any] = {
        "kp_id": str(kp.get("kp_id", "")).strip(),
        "kp_title": str(kp.get("kp_title", "")).strip(),
        "ppt_source": str(kp.get("ppt_source", "")).strip(),
        "source_slides": copy.deepcopy(kp.get("source_slides") or []),
        "exam_level": str(kp.get("exam_level") or "").strip().lower(),
        "blocks": blocks,
    }
    if kp.get("named_exercises"):
        out_kp["named_exercises"] = copy.deepcopy(kp["named_exercises"])
    if kp.get("teacher_notes"):
        out_kp["teacher_notes"] = copy.deepcopy(kp["teacher_notes"])
    return out_kp


def migrate_v4_chapter_to_v5(v4_data: Dict[str, Any]) -> Dict[str, Any]:
    """Losslessly convert a v4 (or already v5) chapter JSON dict into schema_version: 5."""
    if not isinstance(v4_data, dict):
        raise ValueError("Chapter JSON top-level must be a dict")

    out: Dict[str, Any] = {
        "schema_version": SCHEMA_VERSION,
        "chapter_num": v4_data.get("chapter_num"),
        "chapter_title": v4_data.get("chapter_title", ""),
        "ppt_range": v4_data.get("ppt_range", ""),
        "sections": [],
        "terms": copy.deepcopy(v4_data.get("terms") or []),
        "formulas": copy.deepcopy(v4_data.get("formulas") or []),
        "comparisons": copy.deepcopy(v4_data.get("comparisons") or []),
        "uncertainties": copy.deepcopy(v4_data.get("uncertainties") or []),
    }

    for sec in v4_data.get("sections") or []:
        if not isinstance(sec, dict):
            continue
        new_sec: Dict[str, Any] = {
            "sec_id": str(sec.get("sec_id", "")).strip(),
            "sec_title": str(sec.get("sec_title", "")).strip(),
            "exam_level": str(sec.get("exam_level") or "").strip().lower(),
            "knowledge_points": [
                _migrate_kp(kp) for kp in (sec.get("knowledge_points") or []) if isinstance(kp, dict)
            ],
        }
        if sec.get("named_exercises"):
            new_sec["named_exercises"] = copy.deepcopy(sec["named_exercises"])
        if sec.get("summary"):
            new_sec["summary"] = copy.deepcopy(sec["summary"])
        if sec.get("teacher_notes"):
            new_sec["teacher_notes"] = copy.deepcopy(sec["teacher_notes"])
        if sec.get("source_slides"):
            new_sec["source_slides"] = copy.deepcopy(sec["source_slides"])
        if sec.get("exercises"):
            new_sec["exercises"] = [
                _migrate_exercise(ex, placement="section")
                for ex in sec["exercises"]
                if isinstance(ex, dict)
            ]
        if sec.get("exercise_refs"):
            new_sec["exercise_refs"] = copy.deepcopy(sec["exercise_refs"])
        out["sections"].append(new_sec)

    # Combine mock_exercises + legacy top-level exercises losslessly
    combined_mock: List[Dict[str, Any]] = []
    for ex in v4_data.get("mock_exercises") or []:
        if isinstance(ex, dict):
            combined_mock.append(_migrate_exercise(ex, placement="chapter"))
    for ex in v4_data.get("exercises") or []:
        if isinstance(ex, dict):
            combined_mock.append(_migrate_exercise(ex, placement="chapter"))
    out["mock_exercises"] = combined_mock

    for opt_k in (
        "exercises_title",
        "exercise_refs",
        "total_slides",
        "excluded_slides",
        "syllabus_card",
        "protocols",
        "mechanisms",
        "coverage_table",
    ):
        if opt_k in v4_data and v4_data[opt_k] is not None:
            out[opt_k] = copy.deepcopy(v4_data[opt_k])

    return out


def migrate_v4_config_to_v5(v4_cfg: Dict[str, Any]) -> Dict[str, Any]:
    """Losslessly convert a v4 course_config.json dict into schema_version: 5."""
    if not isinstance(v4_cfg, dict):
        raise ValueError("course_config.json top-level must be a dict")
    out = copy.deepcopy(v4_cfg)
    out["schema_version"] = SCHEMA_VERSION
    if not isinstance(out.get("appendix"), dict):
        out["appendix"] = {}
    return out


def migrate_v4_to_v5(data: Dict[str, Any]) -> Dict[str, Any]:
    """Smart dispatcher: converts either a v4 chapter JSON or course_config.json to v5."""
    if not isinstance(data, dict):
        raise ValueError("Input JSON top-level must be a dict")
    if "sections" in data or "chapter_num" in data:
        return migrate_v4_chapter_to_v5(data)
    return migrate_v4_config_to_v5(data)


def migrate_directory(src_dir: Path, dst_dir: Path) -> Tuple[int, List[Path]]:
    """Batch-migrate all .json files in src_dir to dst_dir in v5 format."""
    src_dir = Path(src_dir)
    dst_dir = Path(dst_dir)
    dst_dir.mkdir(parents=True, exist_ok=True)
    written: List[Path] = []
    for fp in sorted(src_dir.glob("*.json")):
        raw = json.loads(fp.read_text(encoding="utf-8"))
        migrated = migrate_v4_to_v5(raw)
        out_fp = dst_dir / fp.name
        out_fp.write_text(json.dumps(migrated, ensure_ascii=False, indent=2), encoding="utf-8")
        written.append(out_fp)
    return len(written), written
