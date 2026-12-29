# course ppt v6.5 (`starnote-notes`)

Unified flagship Antigravity plugin for converting multi-file course `.pptx` / `.ppt` / `.pdf` slide decks into Portrait A4 StarNote study PDFs and self-contained interactive offline quiz web apps.

## Core Capabilities (v4.5/v5/v6 Base + v6.5 Upgrades)

1. **100% v4.5/v5/v6 Backward Compatibility**: Preserves all existing CLI flags (`prep_slides.py`, `schema_validator.py`, `doc_compiler.py`, `web_exporter.py`, `plot_style.py`), frontmatter skill name (`ppt-to-starnote-notes`), and v4/v5/v6 chapter JSON schema.
2. **Native PPTX + PDF Vector Clustering (`scripts/prep_slides.py` & `_core/pptx_native.py`)**: Extracts speaker notes (`!NOTE:`), exact run-level red/underline/bold styles, native tables (`!TABLE`), lossless `ppt/media/*` images, and complex-slide `!FALLBACK:` markers via `python-pptx`, plus rotation-aware PyMuPDF vector diagram region clustering (`pdf_vector_crop`) and `--com-fallback`/`--auto-convert-ppt` for legacy `.ppt`.
3. **100% Offline LaTeX → MathML Core (`scripts/_core/rich_text.py`)**: Atomic inline tokenizer isolates `$...$`, `$$...$$`, and `<code>...</code>` before emphasis parsing, rendering native MathML Core with zero external CDN/JS runtime while preserving recursive non-interleaving emphasis and code-operator protection.
4. **Declarative Inline SVG Diagrams + Anti-Redundancy Lint (`scripts/_core/svg_diagrams.py`)**: `aux_figures` supports inline `svg_spec` (`flow` / `architecture` / `timeline` / `card_grid` / `compare_table`) with East-Asian-Width CJK wrapping, unique per-diagram marker IDs, and validator warnings blocking bloated nodes / prose restatement / `compare_table` misuse.
5. **Multi-Hue Editorial Palette & Interactive Offline Quiz Web App (`_core/web_template.py` & `_core/web_render.py`)**: Cobalt-indigo primary anchor, amber core focus, violet formulas, cerulean examples, tangerine pitfalls, mulberry teacher notes, crimson traps, and jade reserved for mastery/success; live `stone`/`ink` code cards with wrap toggle, knowledge-code interleaving, interactive MCQ option picking, blind-quiz mode (`🎯 盲刷`), `localStorage` mastery & wrong-question bank, multi-dimensional filters, shortcuts (`j`/`k`/`Space`/`m`/`w`/`c`/`/`/`?`), dark mode with forced-light `@media print`, and refined A4 pagination.
6. **6-Signal Core-Focus Highlight Engine (`scripts/_core/focus_engine.py`)**: 100% offline highlight intelligence fusing exercise answer back-propagation, syllabus authority, pitfall/teacher cues, technical specificity, author emphasis/cross-KP centrality, and filler/stopword penalties — powering tiered focus styling (`core`/`key`/`aux`), sparse-KP auto-promotion, **3-tier Smart Cloze** (`core` / `core+key` / `all`), **Core Focus Radar**, and `prep_slides.py` boilerplate-filtered `!CORE_FOCUS:` shard rankings.
7. **156-Page Whole-Chapter Cache-Locked Sharding & Semantic Section Snapping (`scripts/prep_slides.py`)**: Defaults to `--shard-max-pages 156 --shard-max-pdfs 0` so `<= 156`-page chapters run in a single worker to maximize prompt prefix-cache hits and eliminate cross-shard emphasis/KP drift; `> 156`-page chapters split via minimum-`K` balanced DP packing (multi-file) or semantic section-boundary snapping avoiding animation builds/continuations (single-file) with `!SHARD_SPAN:` and `!CHAPTER_OUTLINE:` headers plus `text_lines` metadata for parallel ranged Turn-1 reads.
8. **NotebookLM / Gemini Per-Chapter Markdown Export (`scripts/_core/notebooklm_export.py` & `doc_compiler.py --notebooklm`)**: Exports structured per-chapter `.md` files alongside a book overview (`00_全书学习导览.md`) and appendix (`99_复习大纲与专题附录.md`), preserving native `$LaTeX$` formulas, fenced code blocks, and explicit original vs. mock exercise tags for direct NotebookLM/Gemini ingestion.

## Installation & Quick Start

### Prerequisites

- **Python 3.10+**
- **Microsoft Edge or Google Chrome** (used in headless mode for Portrait A4 PDF rendering with native MathML Core & inline SVG)
- *(Optional, legacy `.ppt` only)* LibreOffice (`soffice`) or Microsoft PowerPoint / WPS on Windows

```powershell
# 1. Clone the plugin (Antigravity plugin directory on Windows / macOS / Linux)
git clone https://github.com/555332/starnote-notes.git

# 2. Install Python dependencies
pip install -r requirements.txt
```

- **Antigravity**: Place this repository inside `~/.gemini/config/plugins/starnote-notes` (or install via Plugins Manager), then invoke the skill with prompts like `"用 course ppt v6.5 把当前文件夹里的课程 PPTX/PPT/PDF 整理成 StarNote A4 复习笔记和离线刷题网页"`.
- **Other AI coding agents (Claude Code, Cursor, Codex, etc.)**: Copy `skills/ppt-to-starnote-notes/` into your agent's skills directory. All Python CLI scripts (`prep_slides.py`, `schema_validator.py`, `doc_compiler.py`, `web_exporter.py`, `plot_style.py`) are standalone and cross-agent compatible (Antigravity-specific subagent orchestration hints in `SKILL.md` gracefully fall back to your agent's own parallel or sequential workflow).

## Running Tests

```powershell
pytest -q
```

## License

MIT — see [LICENSE](LICENSE).
