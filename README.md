# StarNote Notes Studio (`starnote-notes`)

Personal Antigravity plugin packaging dual editions of the course slide-to-notes compiler for Portrait A4 StarNote PDFs and interactive offline quiz web apps.

## Included Editions (A/B Side-by-Side)

- **`ppt-to-starnote-notes` (v4.5 稳健兼容版)**: 100% backward-compatible with v4 CLI flags and JSON Schema. Modularized via `scripts/_core/`, all audited bugs fixed across extraction, validation, compilation, web export, and plotting, plus zero-dep Windows PPT/PPTX auto-conversion (`--auto-convert-ppt`) and intra-PDF sharding.
- **`ppt-to-starnote-notes-v5` (v5.0 架构革新版)**: Next-gen hybrid native PPTX + PDF extraction (speaker notes, exact run styles, lossless media, vector region clustering), offline KaTeX math (`$...$`/`$$...$$`), HTML/SVG auxiliary diagrams via Headless Chrome/Edge, upgraded A4 typography & interactive study web app (wrong-question bank, mastery persistence, keyboard navigation), plus automatic v4→v5 JSON migration.

## Running Tests

```powershell
pytest -q
```

## Backup & Rollback

Original v4.0 skill snapshot is preserved in Git commit history (`git log`) and archived at `d:\chat\antigravity\outputs\_backup_ppt-to-starnote-notes_v4.0`.
