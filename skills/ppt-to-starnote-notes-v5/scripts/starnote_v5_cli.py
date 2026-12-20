#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Unified CLI entrypoint for StarNote v5 (ppt-to-starnote-notes-v5).

Subcommands:
  prep      Ingest .pptx (native speaker notes + styles + media) / .ppt / .pdf (vector clustering)
  validate  Strict schema_version: 5 validator (with optional --auto-migrate for v4 JSONs)
  migrate   Lossless v4 -> v5 chapter JSON & course_config.json converter
  diagram   Render declarative JSON diagram spec into crisp SVG (or PNG via --format png)
  compile   Compile v5 (or auto-migrated v4) JSONs into Portrait A4 StarNote PDF and/or --web HTML
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import List

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
        sys.stderr.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

_SCRIPTS_DIR = Path(__file__).resolve().parent
if str(_SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(_SCRIPTS_DIR))

from starnote_v5 import __version__
from starnote_v5.export.pdf_compiler import compile_starnote_v5, natural_sort_key
from starnote_v5.ingest.pdf_ingest import prep_workspace
from starnote_v5.render.svg_diagrams import export_diagram_file
from starnote_v5.schema.migrate import migrate_directory, migrate_v4_to_v5
from starnote_v5.schema.validator import validate_chapters_batch


def _cmd_prep(args: argparse.Namespace) -> int:
    ws = Path(args.workspace).resolve()
    meta = Path(args.meta_dir).resolve() if args.meta_dir else (ws / ".tmp" / "notes_build")
    manifest = prep_workspace(
        workspace=ws,
        meta_dir=meta,
        max_pages_per_shard=args.max_pages,
        index_only=args.index_only,
        com_fallback=args.com_fallback,
    )
    print(json.dumps(manifest, ensure_ascii=False, indent=2))
    return 0


def _cmd_validate(args: argparse.Namespace) -> int:
    ws = Path(args.workspace).resolve()
    meta = Path(args.meta_dir).resolve() if args.meta_dir else (ws / ".tmp" / "notes_build")
    data_dir = Path(args.data_dir).resolve() if args.data_dir else (meta / "chapters")
    targets: List[Path] = []
    if args.all or not args.files:
        if data_dir.exists():
            targets = sorted(data_dir.glob("*.json"), key=lambda p: natural_sort_key(p.name))
    else:
        for f in args.files:
            p = Path(f)
            if not p.is_absolute():
                p = (ws / f) if (ws / f).exists() else (data_dir / f)
            targets.append(p.resolve())

    if not targets:
        print(f"[ERROR] 未找到任何待校验的章节 JSON 文件（目录：{data_dir}）")
        return 1

    cfg_path = Path(args.config).resolve() if args.config else None
    errors, warnings, summary = validate_chapters_batch(
        targets,
        workspace=ws,
        auto_migrate=args.auto_migrate,
        config_path=cfg_path,
    )
    for w in warnings:
        print(f"[WARN] {w}")
    for e in errors:
        print(f"[ERROR] {e}")
    print(f"[SUMMARY] {json.dumps(summary, ensure_ascii=False)}")
    return 0 if not errors else 1


def _cmd_migrate(args: argparse.Namespace) -> int:
    src = Path(args.input).resolve()
    dst = Path(args.output).resolve()
    if src.is_dir():
        count, files = migrate_directory(src, dst)
        print(f"[OK] 已无损迁移 {count} 个 JSON 文件到 {dst}")
        for fp in files:
            print(f"  - {fp.name}")
        return 0
    if not src.exists():
        print(f"[ERROR] 输入文件不存在: {src}")
        return 1
    raw = json.loads(src.read_text(encoding="utf-8"))
    migrated = migrate_v4_to_v5(raw)
    dst.parent.mkdir(parents=True, exist_ok=True)
    dst.write_text(json.dumps(migrated, ensure_ascii=False, indent=2), encoding="utf-8")
    print(f"[OK] 已无损迁移 {src.name} -> {dst}")
    return 0


def _cmd_diagram(args: argparse.Namespace) -> int:
    spec_path = Path(args.spec).resolve()
    if not spec_path.exists():
        print(f"[ERROR] 图表 spec 文件不存在: {spec_path}")
        return 1
    spec = json.loads(spec_path.read_text(encoding="utf-8"))
    out_path = Path(args.output).resolve()
    written = export_diagram_file(spec, out_path, fmt=args.format, scale=args.scale)
    print(f"[OK] 已生成矢量辅助图: {written}")
    return 0


def _cmd_compile(args: argparse.Namespace) -> int:
    ws = Path(args.workspace).resolve()
    meta = Path(args.meta_dir).resolve() if args.meta_dir else (ws / ".tmp" / "notes_build")
    data_dir = Path(args.data_dir).resolve() if args.data_dir else (meta / "chapters")
    out_dir = Path(args.out_dir).resolve() if args.out_dir else ws

    res = compile_starnote_v5(
        workspace=ws,
        meta_dir=meta,
        data_dir=data_dir,
        config_path=args.config,
        course_name=args.course_name,
        out_prefix=args.out_prefix,
        out_dir=out_dir,
        outline_depth=args.outline_depth,
        only_chapter=args.only_chapter,
        export_pdf=not args.no_pdf,
        export_web=args.web,
        verify=args.verify,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    if res["verify_errors"]:
        for err in res["verify_errors"]:
            print(f"[VERIFY ERROR] {err}")
        return 1
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="starnote_v5_cli.py",
        description=f"StarNote Course Notes v{__version__} Unified CLI (prep | validate | migrate | diagram | compile).",
    )
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    sub = parser.add_subparsers(dest="command", required=True)

    # prep
    p_prep = sub.add_parser("prep", help="Ingest .pptx/.ppt/.pdf decks into compact v5 shards and curated assets.")
    p_prep.add_argument("--workspace", default=".", help="Workspace root directory.")
    p_prep.add_argument("--meta-dir", default="", help="Metadata build dir (default: <workspace>/.tmp/notes_build).")
    p_prep.add_argument("--max-pages", type=int, default=35, help="Max pages per PDF shard (default: 35).")
    p_prep.add_argument("--index-only", action="store_true", help="Fast scan only, do not extract assets/shards.")
    p_prep.add_argument("--com-fallback", action="store_true", help="Use Windows PowerPoint COM to convert legacy .ppt to PDF.")
    p_prep.set_defaults(func=_cmd_prep)

    # validate
    p_val = sub.add_parser("validate", help="Validate v5 chapter JSONs and optional course_config.json.")
    p_val.add_argument("files", nargs="*", help="Specific JSON files to validate.")
    p_val.add_argument("--workspace", default=".", help="Workspace root directory.")
    p_val.add_argument("--meta-dir", default="", help="Metadata build dir.")
    p_val.add_argument("--data-dir", default="", help="Chapter JSON dir.")
    p_val.add_argument("--config", default="", help="Optional course_config.json path.")
    p_val.add_argument("--all", action="store_true", help="Validate all JSONs in --data-dir.")
    p_val.add_argument("--auto-migrate", action="store_true", help="Auto-migrate v4 JSONs in memory during validation.")
    p_val.set_defaults(func=_cmd_validate)

    # migrate
    p_mig = sub.add_parser("migrate", help="Losslessly migrate v4 chapter JSON or directory to v5 schema.")
    p_mig.add_argument("input", help="Input v4 JSON file or directory.")
    p_mig.add_argument("output", help="Output v5 JSON file or directory.")
    p_mig.set_defaults(func=_cmd_migrate)

    # diagram
    p_dia = sub.add_parser("diagram", help="Render declarative JSON diagram spec to crisp SVG or PNG.")
    p_dia.add_argument("spec", help="Path to diagram spec JSON file.")
    p_dia.add_argument("output", help="Output .svg or .png path.")
    p_dia.add_argument("--format", choices=("svg", "png"), default="svg", help="Output format (default: svg).")
    p_dia.add_argument("--scale", type=int, default=2, help="Device scale factor for PNG export (default: 2).")
    p_dia.set_defaults(func=_cmd_diagram)

    # compile
    p_cmp = sub.add_parser("compile", help="Compile v5 (or auto-migrated v4) JSONs into A4 StarNote PDF and/or --web HTML.")
    p_cmp.add_argument("--workspace", default=".", help="Workspace root directory.")
    p_cmp.add_argument("--meta-dir", default="", help="Metadata build dir.")
    p_cmp.add_argument("--data-dir", default="", help="Chapter JSON dir.")
    p_cmp.add_argument("--out-dir", default="", help="Output directory (default: workspace root).")
    p_cmp.add_argument("--config", default="", help="Optional course_config.json path.")
    p_cmp.add_argument("--course-name", default="", help="Course display title.")
    p_cmp.add_argument("--out-prefix", default="", help="Output file prefix.")
    p_cmp.add_argument("--outline-depth", choices=("auto", "2", "3"), default="auto", help="Native PDF outline depth.")
    p_cmp.add_argument("--only-chapter", type=int, default=None, help="Preview-compile a single chapter.")
    p_cmp.add_argument("--web", action="store_true", help="Export next-gen offline interactive study web app HTML.")
    p_cmp.add_argument("--no-pdf", action="store_true", help="Skip PDF compilation.")
    p_cmp.add_argument("--verify", action="store_true", help="Run strict HTML/PDF/Outline verification & audit sheet.")
    p_cmp.set_defaults(func=_cmd_compile)

    return parser


def main(argv: List[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return int(args.func(args))


if __name__ == "__main__":
    raise SystemExit(main())
