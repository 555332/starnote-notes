#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Unified HTML/CSS renderer facade for ppt-to-starnote-notes (v4.5 · PDF-First + Interactive Web).

Re-exports the complete v4 public helper API from `scripts/_core/` for 100% backward
compatibility, and supports standalone `--verify <html_file>` CLI verification.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

_SCRIPT_DIR = str(Path(__file__).resolve().parent)
if _SCRIPT_DIR not in sys.path:
    sys.path.insert(0, _SCRIPT_DIR)

from _core.rich_text import (  # noqa: E402,F401
    _protect_code_plus_tokens,
    _restore_code_plus_tokens,
    esc,
    esc_br,
    format_chapter_heading,
    render_code_with_lab_highlights,
    render_rich_block,
    render_rich_inline,
    strip_rich_markup,
)
from _core.schema_spec import (  # noqa: E402,F401
    DIR_SLIDE_EXACT,
    DIR_SLIDE_PAT,
    compact_orig_caption,
    is_dir_or_cover_slide,
)
from _core.state_io import setup_win32_utf8_stdio  # noqa: E402
from _core.web_render import (  # noqa: E402,F401
    DOMIdAllocator,
    _bucket_kp_images,
    _build_appendix_html,
    _collect_needed_images,
    _encode_image_bytes,
    _norm_img_anchor,
    _supports_webp,
    anchor_div,
    build_html_document,
    export_web_images,
    export_web_reader,
    format_slides_pill,
    format_source_pill,
    render_exercise_card_html,
    render_exercise_refs_html,
    render_figure_card,
    render_image_list_html,
    render_kp_images_html,
    render_table_html,
    slug,
    verify_web_output,
)
from _core.web_template import (  # noqa: E402,F401
    STATIC_TEMPLATE_IDS,
    TEMPLATE_HTML,
    substitute_template,
)

setup_win32_utf8_stdio()


def main() -> int:
    parser = argparse.ArgumentParser(
        description="Unified HTML/CSS renderer & verifier for ppt-to-starnote-notes v4.5 (usually invoked by doc_compiler.py)."
    )
    parser.add_argument("--verify", metavar="HTML_FILE", default="", help="Verify an exported web HTML file for broken images/anchors and duplicate DOM IDs.")
    args = parser.parse_args()
    if args.verify:
        errs = verify_web_output(Path(args.verify))
        if errs:
            for e in errs:
                print(f"[FAIL] {e}")
            return 1
        print(f"[PASS] {args.verify} 校验通过！")
        return 0
    parser.print_help()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
