# course ppt v6 (`starnote-notes`)

Unified flagship Antigravity plugin for converting multi-file course `.pptx` / `.ppt` / `.pdf` slide decks into Portrait A4 StarNote study PDFs and self-contained interactive offline quiz web apps.

## Core Capabilities (v4.5/v5 Base + v6.0 Upgrades)

1. **100% v4.5/v5 Backward Compatibility**: Preserves all existing CLI flags (`prep_slides.py`, `schema_validator.py`, `doc_compiler.py`, `web_exporter.py`, `plot_style.py`), frontmatter skill name (`ppt-to-starnote-notes`), and v4/v5 chapter JSON schema.
2. **Native PPTX + PDF Vector Clustering (`scripts/prep_slides.py` & `_core/pptx_native.py`)**: Extracts speaker notes (`!NOTE:`), exact run-level red/underline/bold styles, native tables (`!TABLE`), lossless `ppt/media/*` images, and complex-slide `!FALLBACK:` markers via `python-pptx`, plus rotation-aware PyMuPDF vector diagram region clustering (`pdf_vector_crop`) and `--com-fallback`/`--auto-convert-ppt` for legacy `.ppt`.
3. **100% Offline LaTeX → MathML Core (`scripts/_core/rich_text.py`)**: Atomic inline tokenizer isolates `$...$`, `$$...$$`, and `<code>...</code>` before emphasis parsing, rendering native MathML Core with zero external CDN/JS runtime while preserving recursive non-interleaving emphasis and code-operator protection.
4. **Declarative Inline SVG Diagrams + Anti-Redundancy Lint (`scripts/_core/svg_diagrams.py`)**: `aux_figures` supports inline `svg_spec` (`flow` / `architecture` / `timeline` / `card_grid` / `compare_table`) with East-Asian-Width CJK wrapping, unique per-diagram marker IDs, and validator warnings blocking bloated nodes / prose restatement / `compare_table` misuse.
5. **Multi-Hue Editorial Palette & Interactive Offline Quiz Web App (`_core/web_template.py` & `_core/web_render.py`)**: Cobalt-indigo primary anchor, amber core focus, violet formulas, cerulean examples, tangerine pitfalls, mulberry teacher notes, crimson traps, and jade reserved for mastery/success; live `stone`/`ink` code cards with wrap toggle, knowledge-code interleaving, interactive MCQ option picking, blind-quiz mode (`🎯 盲刷`), `localStorage` mastery & wrong-question bank, multi-dimensional filters, shortcuts (`j`/`k`/`Space`/`m`/`w`/`c`/`/`/`?`), dark mode with forced-light `@media print`, and refined A4 pagination.
6. **6-Signal Core-Focus Highlight Engine (`scripts/_core/focus_engine.py`)**: 100% offline highlight intelligence fusing exercise answer back-propagation, syllabus authority, pitfall/teacher cues, technical specificity, author emphasis/cross-KP centrality, and filler/stopword penalties — powering tiered focus styling (`core`/`key`/`aux`), sparse-KP auto-promotion, **3-tier Smart Cloze** (`core` / `core+key` / `all`), **Core Focus Radar**, and `prep_slides.py` boilerplate-filtered `!CORE_FOCUS:` shard rankings.

## Running Tests

```powershell
pytest -q
```

## License

MIT — see [LICENSE](LICENSE).
