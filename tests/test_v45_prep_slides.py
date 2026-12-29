"""Comprehensive regression tests for v4.5 prep_slides.py bug fixes and features."""

from __future__ import annotations

import json
import shutil
from pathlib import Path

import pymupdf as fitz
import pytest
from PIL import Image

from conftest import (
    V45_SCRIPTS_DIR,
    load_script_module,
    make_animated_pdf,
    make_oversized_pdf,
    make_rotated_pdf,
    make_sample_png,
    make_underlined_paragraph_pdf,
    make_widescreen_pdf,
    run_cli,
)

PREP_SCRIPT = V45_SCRIPTS_DIR / "prep_slides.py"


@pytest.fixture
def prep_mod():
    return load_script_module(PREP_SCRIPT, "v45_prep_slides", extra_sys_path=V45_SCRIPTS_DIR)


def test_prep_cli_help_clean():
    res = run_cli(PREP_SCRIPT, ["--help"])
    assert res.returncode == 0, res.stderr
    assert "--assets-mode" in res.stdout
    assert "--auto-convert-ppt" in res.stdout


def test_infer_chapter_num_boundaries_and_chinese_numerals(prep_mod):
    fn = prep_mod.infer_chapter_num
    # Chinese numerals
    assert fn("第一章_导论.pdf", fallback=99) == 1
    assert fn("第十二章_进阶.pdf", fallback=99) == 12
    assert fn("第三章_网络协议.pdf", fallback=99) == 3

    # Leading word boundary: must NOT misclassify 'switch_03' as 'ch_03' ahead of real chapter prefix
    assert fn("4-2_switch_03.pdf", fallback=9) == 4
    assert fn("chapter_02/switch_03.pdf", fallback=9) == 2
    assert fn("01_bench_02.pdf", fallback=7) == 1
    assert fn("no_number_intro.pdf", fallback=9) == 9

    # 00_导论.pdf must NOT collide with chapter 1
    ch0 = fn("00_导论.pdf", fallback=99)
    ch1 = fn("01_基础.pdf", fallback=99)
    assert ch0 != ch1, f"00_导论.pdf ({ch0}) must not collide with 01_基础.pdf ({ch1})"
    assert ch0 == 0
    assert ch1 == 1


def test_rotation_matrix_crop_on_rotated_pages(tmp_path: Path):
    ws = tmp_path / "rot_ws"
    ws.mkdir()
    pdf_path = make_rotated_pdf(ws / "01_rotated.pdf", tmp_path)
    assert pdf_path.is_file()

    res = run_cli(PREP_SCRIPT, ["--workspace", str(ws), "--assets-mode", "curated"])
    assert res.returncode == 0, f"STDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}"

    raw_json = ws / ".tmp" / "notes_build" / "raw_slides" / "ch01.json"
    assert raw_json.is_file()
    data = json.loads(raw_json.read_text(encoding="utf-8"))
    slides = data["files"][0]["slides"]
    assert len(slides) == 3

    # Every rotated page (90, 180, 270) should extract its embedded central diagram cleanly
    for s in slides:
        figs = s.get("extracted_figures", [])
        assert len(figs) >= 1, f"Rotated page {s['page']} lost its embedded image: {s}"
        img_file = ws / figs[0]
        assert img_file.is_file(), f"Missing extracted image {img_file}"
        with Image.open(img_file) as im:
            assert im.width >= 100 and im.height >= 100, f"Degenerate rotated crop: {im.size}"
        assert "Rotated Slide" in s.get("text", "")


def test_repeated_xrefs_animation_survival_and_repeated_lines_whitespace(tmp_path: Path):
    ws = tmp_path / "anim_ws"
    ws.mkdir()
    make_animated_pdf(ws / "01_pipeline_anim.pdf", tmp_path)

    res = run_cli(PREP_SCRIPT, ["--workspace", str(ws), "--assets-mode", "curated"])
    assert res.returncode == 0, f"STDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}"

    raw_json = ws / ".tmp" / "notes_build" / "raw_slides" / "ch01.json"
    data = json.loads(raw_json.read_text(encoding="utf-8"))
    slides = data["files"][0]["slides"]
    assert len(slides) == 4

    # 1) Central animated diagram (shared xref >= 3 pages) MUST survive,
    #    while tiny top-right corner logo (edge band) MUST be filtered out.
    total_central = 0
    for s in slides:
        figs = s.get("extracted_figures", [])
        assert len(figs) == 1, (
            f"Page {s['page']} expected exactly 1 surviving central diagram (corner logo filtered), got {figs}"
        )
        with Image.open(ws / figs[0]) as im:
            assert im.width >= 150 and im.height >= 100, f"Expected central diagram, got small image {im.size}"
        total_central += 1
    assert total_central == 4

    # 2) Repeated header with varying internal whitespace ("Compiler   Design  Course" vs "Compiler Design Course")
    #    must be normalized and stripped on all pages.
    for s in slides:
        assert "Compiler" not in s["text"], f"Repeated header not stripped on page {s['page']}: {s['text']!r}"

    # 3) Animation folding in compact shard text should fold the incremental 4-slide build
    shard_txt = ws / ".tmp" / "notes_build" / "shards" / "ch01.txt"
    assert shard_txt.is_file()
    txt = shard_txt.read_text(encoding="utf-8")
    assert "4. Emit optimized target bytecode" in txt
    manifest = json.loads((ws / ".tmp" / "notes_build" / "shards" / "manifest.json").read_text(encoding="utf-8"))
    anim_folded = manifest["chapters"]["1"]["shards"][0]["anim_folded_pages"]
    assert anim_folded >= 2, f"Expected animated incremental build pages to fold, got anim_folded={anim_folded}"


def test_anim_config_works_in_curated_mode(tmp_path: Path):
    ws = tmp_path / "anim_cfg_ws"
    ws.mkdir()
    make_animated_pdf(ws / "01_anim.pdf", tmp_path)

    anim_cfg = {
        "01": [
            {
                "file": "01_anim.pdf",
                "pages": [1, 2, 4],
                "name": "ch01_pipeline_strip.png",
            }
        ]
    }
    cfg_path = ws / "anim_config.json"
    cfg_path.write_text(json.dumps(anim_cfg, ensure_ascii=False), encoding="utf-8")

    res = run_cli(
        PREP_SCRIPT,
        [
            "--workspace", str(ws),
            "--assets-mode", "curated",
            "--anim-config", str(cfg_path),
        ],
    )
    assert res.returncode == 0, f"STDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}"

    strip_path = ws / "assets" / "ch01" / "ch01_pipeline_strip.png"
    assert strip_path.is_file(), "anim-config strip must be rendered on-demand even in curated mode"
    with Image.open(strip_path) as im:
        assert im.width >= 300 and im.height >= 100

    manifest = json.loads(
        (ws / ".tmp" / "notes_build" / "extracted_assets_manifest.json").read_text(encoding="utf-8")
    )
    strips = manifest["chapters"]["1"]["strips"]
    assert any("ch01_pipeline_strip.png" in s for s in strips)
    assert all(not Path(s).is_absolute() for s in strips), f"Strip path must be workspace-relative: {strips}"


def test_underline_detection_tight_spacing_and_filled_rect(prep_mod, underlined_pdf: Path):
    doc = fitz.open(str(underlined_pdf))
    try:
        page = doc[0]
        segs = prep_mod.collect_underline_segments(page)
        assert len(segs) >= 2, f"Expected both line and filled-rect underline segments, got {segs}"

        text_dict = page.get_text("dict")
        page_spans = []
        span_records = []
        for b in text_dict.get("blocks", []):
            if b.get("type") != 0:
                continue
            for ln in b.get("lines", []):
                for sp in ln.get("spans", []):
                    t = sp.get("text", "").strip()
                    if t:
                        bb = tuple(float(v) for v in sp["bbox"])
                        page_spans.append(bb)
                        span_records.append((t, bb))

        detected = [
            t for t, bb in span_records if prep_mod.span_is_underlined(bb, segs, page_spans)
        ]
        assert any("KeyTheorem" in t for t in detected), (
            f"Mid-paragraph 1.15x spaced underline on 'KeyTheorem' was missed! Detected: {detected}"
        )
        assert any("FilledTarget" in t for t in detected), (
            f"Filled rect ('re') underline on 'FilledTarget' was missed! Detected: {detected}"
        )
        assert not any("Second line" in t for t in detected), (
            f"Non-underlined line 2 was falsely flagged as underlined! Detected: {detected}"
        )
    finally:
        doc.close()


def test_widescreen_high_pt_title_threshold_scaling(tmp_path: Path):
    ws = tmp_path / "wide_ws"
    ws.mkdir()
    make_widescreen_pdf(ws / "01_wide.pdf")

    res = run_cli(PREP_SCRIPT, ["--workspace", str(ws), "--assets-mode", "curated"])
    assert res.returncode == 0, res.stderr
    raw_json = ws / ".tmp" / "notes_build" / "raw_slides" / "ch01.json"
    data = json.loads(raw_json.read_text(encoding="utf-8"))
    slide = data["files"][0]["slides"][0]
    assert "Widescreen 1080p Lecture Title" in slide["text"]
    assert "Body paragraph at 28pt" in slide["text"]


def test_slug_disambiguation_for_long_and_colliding_names(tmp_path: Path):
    ws = tmp_path / "slug_ws"
    ws.mkdir()
    prefix = "01_" + "long_lecture_name_" * 4  # > 60 chars
    img = make_sample_png(tmp_path / "s_img.png")
    for suffix in ("partA", "partB"):
        doc = fitz.open()
        page = doc.new_page(width=720, height=540)
        page.insert_text((40, 60), f"Slide from {suffix}", fontsize=20)
        page.insert_image(fitz.Rect(140, 120, 560, 420), filename=str(img))
        doc.save(str(ws / f"{prefix}_{suffix}.pdf"))
        doc.close()

    res = run_cli(PREP_SCRIPT, ["--workspace", str(ws), "--assets-mode", "curated"])
    assert res.returncode == 0, res.stderr

    raw_json = ws / ".tmp" / "notes_build" / "raw_slides" / "ch01.json"
    data = json.loads(raw_json.read_text(encoding="utf-8"))
    assert len(data["files"]) == 2
    figs_a = set(data["files"][0]["slides"][0]["extracted_figures"])
    figs_b = set(data["files"][1]["slides"][0]["extracted_figures"])
    assert figs_a and figs_b
    assert figs_a.isdisjoint(figs_b), f"Colliding slugs overwrote figures: {figs_a} vs {figs_b}"


def test_intra_pdf_sharding_on_oversized_pdf(tmp_path: Path):
    ws = tmp_path / "big_ws"
    ws.mkdir()
    make_oversized_pdf(ws / "01_big_deck.pdf", num_pages=75)

    res = run_cli(
        PREP_SCRIPT,
        ["--workspace", str(ws), "--assets-mode", "curated", "--shard-max-pages", "30"],
    )
    assert res.returncode == 0, f"STDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}"

    manifest = json.loads(
        (ws / ".tmp" / "notes_build" / "shards" / "manifest.json").read_text(encoding="utf-8")
    )
    ch1 = manifest["chapters"]["1"]
    assert ch1["total_pages"] == 75
    assert ch1["shard_count"] >= 3, f"75-page single PDF with --shard-max-pages 30 must split into >=3 shards: {ch1}"
    assert sum(s["pages"] for s in ch1["shards"]) == 75

    combined_text = ""
    for s in ch1["shards"]:
        sf = ws / s["text_file"]
        assert sf.is_file()
        combined_text += sf.read_text(encoding="utf-8") + "\n"
    assert "Chapter 1 Topic 1" in combined_text
    assert "Chapter 1 Topic 40" in combined_text
    assert "Chapter 1 Topic 75" in combined_text


def test_cache_invalidation_and_force_stale_shard_cleanup(tmp_path: Path):
    ws = tmp_path / "cache_ws"
    ws.mkdir()
    pdf_path = ws / "01_deck.pdf"
    make_oversized_pdf(pdf_path, num_pages=65)

    # First run with max-pages 30 -> 3 shards (p1, p2, p3)
    res1 = run_cli(PREP_SCRIPT, ["--workspace", str(ws), "--shard-max-pages", "30"])
    assert res1.returncode == 0, res1.stderr
    shards_dir = ws / ".tmp" / "notes_build" / "shards"
    initial_txts = sorted(p.name for p in shards_dir.glob("ch01*.txt"))
    assert len(initial_txts) >= 3, f"Expected >=3 shard files, got {initial_txts}"

    # Second identical run -> must hit cache ([SKIP])
    res2 = run_cli(PREP_SCRIPT, ["--workspace", str(ws), "--shard-max-pages", "30"])
    assert res2.returncode == 0, res2.stderr
    assert "[SKIP]" in res2.stdout, f"Expected cache skip on identical rerun, got:\n{res2.stdout}"

    # Changing CLI flag (--shard-max-pages 40) -> must invalidate cache and re-extract
    res3 = run_cli(PREP_SCRIPT, ["--workspace", str(ws), "--shard-max-pages", "40"])
    assert res3.returncode == 0, res3.stderr
    assert "[SKIP]" not in res3.stdout, f"Changing --shard-max-pages must invalidate cache:\n{res3.stdout}"

    # Shrink PDF to 10 pages and run with --force -> stale multi-part shard files must be purged
    make_oversized_pdf(pdf_path, num_pages=10)
    res4 = run_cli(PREP_SCRIPT, ["--workspace", str(ws), "--shard-max-pages", "30", "--force"])
    assert res4.returncode == 0, res4.stderr
    remaining_txts = sorted(p.name for p in shards_dir.glob("ch01*.txt"))
    assert remaining_txts == ["ch01.txt"], f"Stale shard files were not cleaned up on --force: {remaining_txts}"


def test_safe_path_handling_and_user_chapters_dir(prep_mod, tmp_path: Path):
    ws = tmp_path / "chapters_input_ws"
    user_ch_dir = ws / "chapters"
    user_ch_dir.mkdir(parents=True)
    # Place a valid PDF inside a user-named 'chapters/' folder (must not be silently excluded)
    make_widescreen_pdf(user_ch_dir / "01_from_chapters_dir.pdf")

    pdfs, _ = prep_mod.discover_source_files(ws, "*.pdf", True)
    assert any(p.name == "01_from_chapters_dir.pdf" for p in pdfs), (
        f"User input PDF inside chapters/ was silently excluded: {pdfs}"
    )

    # _rel_to_workspace must safely return posix relative path inside workspace
    rel = prep_mod._rel_to_workspace(user_ch_dir / "01_from_chapters_dir.pdf", ws)
    assert rel == "chapters/01_from_chapters_dir.pdf"

    # smart_crop_slide must guard short images (h < 34) without crashing
    tiny_img = Image.new("RGB", (100, 20), (255, 255, 255))
    cropped, theme = prep_mod.smart_crop_slide(tiny_img)
    assert cropped.height > 0 and cropped.width > 0


def test_whole_chapter_under_156_pages_stays_single_shard_even_above_4_files(prep_mod):
    docs = [
        {
            "file": f"01_{i}.pdf",
            "pages": 26,
            "slides": [{"page": p, "text": f"Topic {i}.{p}\nBody detail {p}"} for p in range(1, 27)],
        }
        for i in range(1, 7)
    ]
    shards = prep_mod.split_chapter_into_shards(docs)
    assert len(shards) == 1, f"156 pages across 6 files must stay 1 shard by default, got {len(shards)}"
    assert sum(d["pages"] for d in shards[0]) == 156

    capped = prep_mod.split_chapter_into_shards(docs, max_pdfs=2)
    assert len(capped) == 3, f"Explicit max_pdfs=2 across 6 files must yield 3 shards, got {len(capped)}"


def test_multi_file_over_156_pages_balanced_dp(prep_mod):
    counts = [45, 45, 45, 20, 25]
    docs = [
        {
            "file": f"02_{idx}.pdf",
            "pages": cnt,
            "slides": [{"page": p, "text": f"File {idx} Slide {p}\nContent {p}"} for p in range(1, cnt + 1)],
        }
        for idx, cnt in enumerate(counts, 1)
    ]
    shards = prep_mod.split_chapter_into_shards(docs)
    shard_pages = [sum(d["pages"] for d in sh) for sh in shards]
    assert shard_pages == [90, 90], f"Expected balanced DP [90, 90], got {shard_pages}"


def test_single_file_balanced_section_snapping_and_chapter_outline(prep_mod, tmp_path: Path):
    # 1) Uniform 160-slide deck -> exact balanced [80, 80]
    uniform_doc = {
        "file": "01_uniform.pdf",
        "pages": 160,
        "slides": [
            {
                "page": p,
                "text": f"Chapter 1 Topic {p}\nDetailed explanation line for slide {p}.\nFormula F({p}) = {p * 2}",
            }
            for p in range(1, 161)
        ],
    }
    u_shards = prep_mod.split_chapter_into_shards([uniform_doc])
    assert [sh[0]["pages"] for sh in u_shards] == [80, 80]

    # 2) 180-slide deck with animation build at slide 90->91 and explicit section start at slide 96
    slides_180 = []
    for p in range(1, 181):
        if p == 90:
            txt = "90号动画主题\n第一行要点内容\n第二行要点内容"
        elif p == 91:
            txt = "90号动画主题\n第一行要点内容\n第二行要点内容\n第三行动画增量补充"
        elif p == 96:
            txt = "1.3 路由选择算法\n距离向量与链路状态核心对比\n动态路由协议收敛流程"
        else:
            txt = f"主题 {p}\n详细概念讲解内容第 {p} 页\n核心结论与公式推导第 {p} 条"
        slides_180.append({"page": p, "text": txt})

    doc_180 = {"file": "01_snapping.pdf", "pages": 180, "slides": slides_180}
    snapped_shards = prep_mod.split_chapter_into_shards([doc_180])
    assert [sh[0]["pages"] for sh in snapped_shards] == [95, 85], (
        f"Expected section-snapped split [95, 85] avoiding 90->91 animation build, got {[sh[0]['pages'] for sh in snapped_shards]}"
    )

    outline = prep_mod.extract_chapter_outline_hints([doc_180])
    shard2_txt, _ = prep_mod.build_compact_shard_text(
        snapped_shards[1],
        tmp_path,
        shard_idx=1,
        shard_total=2,
        chapter_outline=outline,
    )
    assert "!SHARD_SPAN: 第 2/2 片" in shard2_txt
    assert "!CHAPTER_OUTLINE:" in shard2_txt
    assert "1.3 路由选择算法" in shard2_txt


def test_cli_default_85_page_pdf_stays_single_shard(tmp_path: Path):
    ws = tmp_path / "default_85_ws"
    ws.mkdir()
    make_oversized_pdf(ws / "01_deck85.pdf", num_pages=85)

    res = run_cli(PREP_SCRIPT, ["--workspace", str(ws), "--assets-mode", "curated"])
    assert res.returncode == 0, f"STDOUT:\n{res.stdout}\nSTDERR:\n{res.stderr}"

    manifest = json.loads(
        (ws / ".tmp" / "notes_build" / "shards" / "manifest.json").read_text(encoding="utf-8")
    )
    ch1 = manifest["chapters"]["1"]
    assert ch1["total_pages"] == 85
    assert ch1["shard_count"] == 1
    assert ch1["shards"][0]["shard_id"] == "ch01"
    assert ch1["shards"][0]["text_lines"] >= 85
    assert (ws / ".tmp" / "notes_build" / "shards" / "ch01.txt").is_file()
