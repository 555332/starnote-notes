# course ppt v5 (`starnote-notes`)

Unified flagship Antigravity plugin for converting multi-file course `.pptx` / `.ppt` / `.pdf` slide decks into Portrait A4 StarNote study PDFs and self-contained interactive offline quiz web apps.

## Core Capabilities (v4.5 Base + v5.0 Upgrades)

1. **100% v4.5 Backward Compatibility**: Preserves all existing CLI flags (`prep_slides.py`, `schema_validator.py`, `doc_compiler.py`, `web_exporter.py`, `plot_style.py`), frontmatter skill name (`ppt-to-starnote-notes`), and v4 chapter JSON schema.
2. **Native PPTX + PDF Vector Clustering (`scripts/prep_slides.py` & `_core/pptx_native.py`)**: Extracts speaker notes (`!NOTE:`), exact run-level red/underline/bold styles, native tables (`!TABLE`), lossless `ppt/media/*` images, and complex-slide `!FALLBACK:` markers via `python-pptx`, plus rotation-aware PyMuPDF vector diagram region clustering (`pdf_vector_crop`) and `--com-fallback`/`--auto-convert-ppt` for legacy `.ppt`.
3. **100% Offline LaTeX → MathML Core (`scripts/_core/rich_text.py`)**: Atomic inline tokenizer isolates `$...$`, `$$...$$`, and `<code>...</code>` before emphasis parsing, rendering native MathML Core with zero external CDN/JS runtime while preserving recursive non-interleaving emphasis and code-operator protection.
4. **Declarative Inline SVG Diagrams + Anti-Redundancy Lint (`scripts/_core/svg_diagrams.py`)**: `aux_figures` supports inline `svg_spec` (`flow` / `architecture` / `timeline` / `card_grid` / `compare_table`) with East-Asian-Width CJK wrapping, unique per-diagram marker IDs, and validator warnings blocking bloated nodes / prose restatement / `compare_table` misuse.
5. **Interactive Offline Quiz Web App & Print Optimization (`_core/web_template.py` & `_core/web_render.py`)**: Adds blind-quiz mode (`🎯 盲刷`), `localStorage` mastery & wrong-question bank (`✓ 会了` / `✗ 标错题`), multi-dimensional filter bar (chapter / exam level / origin / status), keyboard shortcuts (`j`/`k`/`Space`/`m`/`w`/`/`), dark mode with forced-light `@media print`, and refined A4 pagination.

## Running Tests

```powershell
pytest -q
```

## Backup & Rollback

Original v4.0 and pre-consolidation dual-edition snapshots are preserved in Git commit history (`git log`) and archived at `d:\chat\antigravity\outputs\_backup_ppt-to-starnote-notes_v4.0`.
