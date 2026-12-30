"""Exercise public v6 editing, publication and narrative APIs."""

from zipfile import ZipFile

import pytest
from docx import Document
from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn
from pptx.util import Inches

from jlu_ppt.builder import DeckBuilder
from jlu_ppt.cli import main
from jlu_ppt.editor import patch_pptx_inplace
from jlu_ppt.inspect_diff import (
    check_manual_edit_conflict, compute_slide_fingerprints, diff_pptx_decks, inspect_pptx,
)
from jlu_ppt.qa import audit_deck_spec, audit_pptx_file
from jlu_ppt.schema import ALLOWED_LAYOUTS, load_deck_spec, strip_emphasis_markup
from jlu_ppt.script_gen import build_companion_docx, render_script_markdown


def test_external_patch_and_scope(tmp_path):
    source, output = tmp_path / "external.pptx", tmp_path / "edited.pptx"
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[5])
    slide.shapes.title.text = "Before"
    slide.shapes.add_textbox(Inches(1), Inches(2), Inches(2), Inches(1)).text = "Value A"
    slide.shapes.add_table(2, 2, Inches(1), Inches(4), Inches(4), Inches(2)).table.cell(1, 0).text = "old"
    slide.notes_slide.notes_text_frame.text = "draft"
    timing = etree.SubElement(slide._element, qn("p:timing"))
    nodes = etree.SubElement(timing, qn("p:tnLst"))
    par = etree.SubElement(nodes, qn("p:par"))
    etree.SubElement(par, qn("p:cTn"), id="1", dur="indefinite", nodeType="tmRoot")
    prs.slides.add_slide(prs.slide_layouts[5]).shapes.title.text = "Unchanged"
    prs.save(source)
    before = inspect_pptx(source)
    assert before["slide_count"] == 2 and before["masters"] and before["layouts"]
    assert before["slides"][0]["has_animations"] and before["slides"][0]["table_count"] == 1
    ops = [
        dict(slide=1, op="set_title", text="After"),
        dict(slide=1, op="replace_text", old="Value A", new="Value B"),
        dict(slide=1, op="set_table_cell", row=1, col=0, text="new"),
        dict(slide=1, op="set_notes", text="final"),
    ]
    assert patch_pptx_inplace(source, ops, output)["modified_slides"] == [1]
    edited = Presentation(output).slides[0]
    assert edited.shapes.title.text == "After"
    assert edited.shapes[1].text == "Value B"
    assert edited.shapes[2].table.cell(1, 0).text == "new"
    assert edited.notes_slide.notes_text_frame.text == "final"
    with ZipFile(source) as old, ZipFile(output) as new:
        assert old.namelist() == new.namelist()
        assert {n for n in old.namelist() if old.read(n) != new.read(n)} == {
            "ppt/slides/slide1.xml", "ppt/notesSlides/notesSlide1.xml"}
        def animation(package):
            root = etree.fromstring(package.read("ppt/slides/slide1.xml"))
            return etree.tostring(root.find(qn("p:timing")))
        assert animation(old) == animation(new)
    assert inspect_pptx(output)["slides"][0]["title"] == "After"
    assert compute_slide_fingerprints(source)[1] == compute_slide_fingerprints(output)[1]
    result = diff_pptx_decks(source, output, allowed_slides={1})
    assert result["passed"] and result["changed_slides"] == [1]
    assert diff_pptx_decks(source, output, allowed_slides={2})["unexpected_changes"] == [1]
    original = output.read_bytes()
    with pytest.raises(ValueError):
        patch_pptx_inplace(source, [dict(slide=3, op="set_title", text="invalid")], output)
    assert output.read_bytes() == original


def test_cli_manual_change_requires_force(tmp_path):
    config = tmp_path / "sample.yaml"
    config.write_text("meta: {title: 试验, theme: academic}\nslides:\n"
                      "  - {id: s, layout: key_claim, title: 结果, claim: 初始结论}\n", encoding="utf8")
    args = ["build", str(config), "-o", str(tmp_path), "--no-script", "--fail-on", "medium"]
    assert main(args) == 0
    path = tmp_path / "sample.pptx"
    assert check_manual_edit_conflict(path) is None
    assert audit_pptx_file(path).media_count == 0
    patch_pptx_inplace(path, [dict(slide=1, op="replace_text", old="初始结论", new="手工修改")], path)
    assert "--force" in check_manual_edit_conflict(path)
    manual = path.read_bytes()
    assert main(args) == 2 and path.read_bytes() == manual
    assert main([*args, "--force"]) == 0
    assert check_manual_edit_conflict(path) is None
    assert any(s.has_text_frame and s.text == "初始结论" for s in Presentation(path).slides[0].shapes)


def test_layout_catalog(tmp_path):
    from jlu_ppt.origin_charts import is_origin_available

    deck = load_deck_spec("examples/layout_catalog.yaml")
    assert len(ALLOWED_LAYOUTS) == 18
    assert {s.layout for s in deck.slides} == set(ALLOWED_LAYOUTS)
    assert not audit_deck_spec(deck)
    builder = DeckBuilder()
    path = builder.build(deck, tmp_path / "catalog.pptx")
    if is_origin_available():
        assert builder.last_origin_artifacts is not None
        assert builder.last_origin_artifacts.opju_path.is_file()
        assert len(builder.last_origin_artifacts.charts) == 4
        assert not builder.used_origin_fallback
        report = audit_pptx_file(path, expected_spec=deck, origin_manifest=builder.last_origin_artifacts.manifest_path)
    else:
        assert builder.last_origin_artifacts is None
        assert builder.used_origin_fallback
        report = audit_pptx_file(path, expected_spec=deck, origin_available=False)
    assert report.passed("medium"), report.findings
    info = inspect_pptx(path)
    assert info["slide_count"] == len(deck.slides)
    if is_origin_available():
        assert sum(s["native_chart_count"] for s in info["slides"]) == 0
    else:
        assert sum(s["native_chart_count"] for s in info["slides"]) == 3
    for page, slide, summary in zip(deck.slides, Presentation(path).slides, info["slides"]):
        if page.layout in {"cover", "toc", "closing"}:
            assert summary["layout_name"] == page.layout
            continue
        assert summary["layout_name"] == f"body_sec_{page.section_index}"
        text = "\n".join("".join(t.text or "" for t in p.iter(qn("a:t")))
                         for p in slide._element.iter(qn("a:p")))
        if page.message and page.layout != "key_claim":
            assert strip_emphasis_markup(page.message) not in text
        if page.layout == "key_claim":
            assert strip_emphasis_markup(page.claim) in text
        elif page.layout == "lit_matrix":
            assert summary["table_count"] == 1
            assert page.table.headers[0] in text
        elif page.layout == "timeline":
            assert all(item.year in text and item.title in text for item in page.timeline_items)
        elif page.layout == "gantt":
            assert all(item.task in text for item in page.gantt_items)
            assert all(period in text for period in page.gantt_periods)
        elif page.layout == "achievements":
            assert all(strip_emphasis_markup(item.citation) in text for item in page.achievements)


def test_narrative_in_both_scripts(tmp_path):
    deck = load_deck_spec("examples/layout_catalog.yaml")
    story = deck.meta.storyline
    page = next(s for s in deck.slides if s.message and s.evidence)
    markdown = render_script_markdown(deck)
    docx = Document(build_companion_docx(deck, tmp_path / "notes.docx"))
    for text in (markdown, "\n".join(p.text for p in docx.paragraphs)):
        for item in (story.audience, story.core_thesis, *story.chapter_logic, page.message, page.evidence):
            assert item and item in text


def test_set_title_preserves_siblings_and_refuses_ambiguous(tmp_path):
    """Ensure set_title preserves subtitle/chapter prefixes and fails safely on ambiguous slides."""
    deck = load_deck_spec("examples/layout_catalog.yaml")
    for sl in deck.slides:
        if sl.chart is not None:
            sl.chart.render_mode = "native" if sl.chart.kind in {"line", "bar", "scatter"} else "image"
    src = DeckBuilder().build(deck, tmp_path / "catalog.pptx")
    out = tmp_path / "patched.pptx"

    # Slide 1 (cover) has title + subtitle_en in one textbox; Slide 2 (chapter toc) has PART 01 / 01 / name / prose
    patch_pptx_inplace(
        src,
        [
            {"slide": 1, "op": "set_title", "text": "新封面主标题"},
            {"slide": 2, "op": "set_title", "text": "新第一章名称"},
        ],
        out,
    )
    prs = Presentation(out)
    s1_text = "\n".join(s.text for s in prs.slides[0].shapes if s.has_text_frame)
    assert "新封面主标题" in s1_text
    assert deck.meta.subtitle_en in s1_text  # subtitle preserved!

    s2_text = "\n".join(s.text for s in prs.slides[1].shapes if s.has_text_frame)
    assert "PART 01" in s2_text and "01" in s2_text
    assert "新第一章名称" in s2_text
    assert "凝练核心科学发现" in s2_text  # chapter prose preserved!

    # Ambiguous external slide with a single large (>=20pt) ordinary body textbox -> MUST refuse without guessing!
    ambig = tmp_path / "ambig.pptx"
    prs2 = Presentation()
    sl = prs2.slides.add_slide(prs2.slide_layouts[6])
    tb_big = sl.shapes.add_textbox(Inches(1), Inches(2), Inches(6), Inches(1))
    p_big = tb_big.text_frame.paragraphs[0]
    r_big = p_big.add_run()
    r_big.text = "页面中部唯一 20 磅普通正文"
    from pptx.util import Pt
    r_big.font.size = Pt(20)
    prs2.save(ambig)
    orig_bytes = ambig.read_bytes()
    with pytest.raises(ValueError, match="无法可靠识别标题框"):
        patch_pptx_inplace(ambig, [{"slide": 1, "op": "set_title", "text": "误改"}], ambig)
    assert ambig.read_bytes() == orig_bytes
    # Explicit shape_name succeeds cleanly when requested
    out_named = tmp_path / "named.pptx"
    patch_pptx_inplace(ambig, [{"slide": 1, "op": "set_title", "shape_name": tb_big.name, "text": "显式指定成功"}], out_named)
    assert Presentation(out_named).slides[0].shapes[0].text == "显式指定成功"

    # Missing notesSlide -> must raise instead of silently skipping
    with pytest.raises(ValueError, match="缺少备注页"):
        patch_pptx_inplace(ambig, [{"slide": 1, "op": "set_notes", "text": "新备注"}], ambig)


def test_unrecorded_existing_file_blocked_without_force(tmp_path):
    """Ensure pre-existing PPTX without a build fingerprint requires --force before overwriting."""
    existing = tmp_path / "legacy.pptx"
    existing.write_bytes(b"LEGACY-MANUAL-PPTX")
    cfg = tmp_path / "legacy.yaml"
    cfg.write_text(
        "meta: {title: 试验, theme: academic}\nslides:\n  - {id: s, layout: key_claim, title: 结果, claim: 结论}\n",
        encoding="utf-8",
    )
    assert check_manual_edit_conflict(existing) is not None
    rc = main(["build", str(cfg), "-o", str(tmp_path), "--no-script", "--fail-on", "medium"])
    assert rc == 2
    assert existing.read_bytes() == b"LEGACY-MANUAL-PPTX"
    rc_force = main(["build", str(cfg), "-o", str(tmp_path), "--no-script", "--fail-on", "medium", "--force"])
    assert rc_force == 0
    assert check_manual_edit_conflict(existing) is None


def test_diff_detects_layout_workbook_and_empty_allow(tmp_path):
    """Verify transitive layout/xlsx diff detection and strict empty --allow enforcement."""
    deck = load_deck_spec("examples/layout_catalog.yaml")
    for sl in deck.slides:
        if sl.chart is not None:
            sl.chart.render_mode = "native" if sl.chart.kind in {"line", "bar", "scatter"} else "image"
    src = DeckBuilder().build(deck, tmp_path / "base.pptx")

    # 1. Mutating shared slideLayout body_sec_0 must be detected on slides using body_sec_0
    mut_layout = tmp_path / "mut_layout.pptx"
    with ZipFile(src) as zin, ZipFile(mut_layout, "w") as zout:
        for name in zin.namelist():
            data = zin.read(name)
            if name.startswith("ppt/slideLayouts/") and b'name="body_sec_0"' in data:
                data = data.replace(b"JILIN UNIVERSITY", b"TAMPERED UNIVERSITY")
            zout.writestr(name, data)
    res_layout = diff_pptx_decks(src, mut_layout, allowed_slides={1})
    assert not res_layout["passed"]
    # Exact affected slides ONLY (slides 3-5 use body_sec_0; no false-positive leakage through slideMaster!)
    assert res_layout["changed_slides"] == [3, 4, 5]

    # 2. Corrupting embedded chart workbook must be detected by diff AND blocked by Gate 2 QA (even without spec!)
    mut_wb = tmp_path / "mut_wb.pptx"
    with ZipFile(src) as zin, ZipFile(mut_wb, "w") as zout:
        for name in zin.namelist():
            data = zin.read(name)
            if name.startswith("ppt/embeddings/") and name.endswith(".xlsx"):
                data = b"CORRUPT-XLSX-BYTES"
            zout.writestr(name, data)
    res_wb = diff_pptx_decks(src, mut_wb, allowed_slides={1})
    assert not res_wb["passed"]
    assert {8, 11, 13} <= set(res_wb["changed_slides"])
    qa_no_spec = audit_pptx_file(mut_wb)
    assert any(f.code == "chart_data_mismatch" and f.severity == "high" for f in qa_no_spec.findings)

    # 3. Empty CLI --allow must enforce zero changes allowed (return code 1), not unrestricted None
    rc_empty_allow = main(["diff", str(src), str(mut_wb), "--allow"])
    assert rc_empty_allow == 1


def test_v5_clean_visual_restoration_and_footer_overflow_guard(tmp_path):
    """Regression guard: no extra top message banner on body slides, seminar page accent, and footer overflow check."""
    # 1. Seminar master keeps v5 red 12pt native auto page number
    sem_yaml = tmp_path / "sem.yaml"
    sem_yaml.write_text(
        "meta: {title: 组会测试, theme: seminar}\n"
        "sections: [背景]\n"
        "slides:\n"
        "  - id: s1\n"
        "    layout: prose_figure\n"
        "    title: 测试页\n"
        "    section_index: 0\n"
        "    message: 仅进讲稿的叙事结论绝不叠放页面顶部横条\n"
        "    prose: 正文内容简明扼要。\n"
        "    takeaways:\n"
        "      - {label: 要点一, body: 保留清爽留白。}\n"
        "      - {label: 要点二, body: 绝不越过页脚线。}\n"
        "    chart: {kind: line, xlabel: t (h), ylabel: F(t), x: [0, 1], series: [{label: A, y: [1.0, 2.0]}], render_mode: image}\n",
        encoding="utf-8",
    )
    sem_deck = load_deck_spec(sem_yaml)
    sem_pptx = DeckBuilder().build(sem_deck, tmp_path / "sem.pptx")
    prs = Presentation(sem_pptx)
    slide = prs.slides[0]
    slide_text = "\n".join(s.text for s in slide.shapes if s.has_text_frame)
    assert "仅进讲稿的叙事结论绝不叠放页面顶部横条" not in slide_text
    assert audit_pptx_file(sem_pptx, expected_spec=sem_deck).passed("medium")

    page_shape = next(s for s in slide.slide_layout.shapes if s.name == "page")
    page_rpr = page_shape._element.find(".//" + qn("a:rPr"))
    assert page_rpr is not None and page_rpr.get("sz") == "1200"
    page_clr = page_rpr.find(qn("a:solidFill") + "/" + qn("a:srgbClr"))
    assert page_clr is not None and page_clr.get("val") == "C00000"

    # 2. Any body-slide content shape crossing the static footer line must be flagged high by Gate 2
    slide.shapes.add_textbox(Inches(0.6), Inches(6.20), Inches(4.0), Inches(0.85)).text = "越线卡片"
    overflow_pptx = tmp_path / "overflow.pptx"
    prs.save(overflow_pptx)
    rep = audit_pptx_file(overflow_pptx)
    assert any(f.code == "body_footer_overflow" and f.severity == "high" and f.slide == 1 for f in rep.findings)


def test_v7_builder_cli_and_gate2_origin_provenance_guards(tmp_path, monkeypatch):
    """Verify Origin batch wiring, staged-to-final CLI manifest rewrite, opju protection, rollback, and Gate 2 guards."""
    import hashlib
    import json
    import os
    from pathlib import Path
    from PIL import Image
    from jlu_ppt import builder as builder_mod
    from jlu_ppt import cli as cli_mod
    from jlu_ppt import qa as qa_mod
    from jlu_ppt.origin_charts import OriginBatchArtifacts, OriginChartResult
    from jlu_ppt.schema import chart_data_fingerprint

    csv_path = tmp_path / "exp_data.csv"
    csv_path.write_text("轮次,静态基线,主动学习\nR1,6.0,28.0\nR2,7.5,51.0\n", encoding="utf-8")
    cfg = tmp_path / "origin_demo.yaml"
    cfg.write_text(
        "meta: {title: Origin 溯源测试, theme: seminar}\n"
        "sections: [实验]\n"
        "slides:\n"
        "  - id: s1\n"
        "    layout: hero_figure\n"
        "    title: 实测命中率对比\n"
        "    section_index: 0\n"
        "    chart:\n"
        "      kind: bar\n"
        "      xlabel: 迭代轮次\n"
        "      ylabel: 稳定晶体命中率 (%)\n"
        "      data_file: exp_data.csv\n"
        "      x_col: 轮次\n"
        "      series:\n"
        "        - {label: 静态基线, y_col: 静态基线, color: '#C00000'}\n"
        "        - {label: 主动学习, y_col: 主动学习, color: '#144399'}\n",
        encoding="utf-8",
    )

    calls = []
    version_tag = [1]

    def fake_origin_runner(jobs, opju_path, figures_dir, manifest_path, **_kw):
        calls.append(len(jobs))
        opju_path.parent.mkdir(parents=True, exist_ok=True)
        figures_dir.mkdir(parents=True, exist_ok=True)
        opju_bytes = f"FAKE-ORIGIN-OPJU-V{version_tag[0]}".encode("utf-8")
        opju_path.write_bytes(opju_bytes)
        opju_sha = hashlib.sha256(opju_bytes).hexdigest()
        results = {}
        charts_json = {}
        for job in jobs:
            png = figures_dir / f"{job.key}.png"
            svg = figures_dir / f"{job.key}.svg"
            w_px, h_px = int(round(job.figsize_in[0] * 600)), int(round(job.figsize_in[1] * 600))
            tint = 255 - version_tag[0]
            Image.new("RGB", (w_px, h_px), (tint, 255, 255)).save(png, dpi=(300, 300))
            svg.write_text(f"<svg xmlns='http://www.w3.org/2000/svg' data-v='{version_tag[0]}'/>", encoding="utf-8")
            png_sha = hashlib.sha256(png.read_bytes()).hexdigest()
            svg_sha = hashlib.sha256(svg.read_bytes()).hexdigest()
            fp = chart_data_fingerprint(job.spec)
            results[job.key] = OriginChartResult(
                key=job.key,
                slide_no=job.slide_no,
                slot=job.slot,
                png_path=png,
                svg_path=svg,
                book_name="Book1",
                sheet_name="Sheet1",
                graph_name="Graph1",
                data_sha256=fp,
                source_file=job.spec.resolved_data_file,
                source_sha256=job.spec.source_sha256,
                png_sha256=png_sha,
                svg_sha256=svg_sha,
            )
            charts_json[job.key] = {
                "slide_no": job.slide_no,
                "slot": job.slot,
                "png_path": str(png),
                "svg_path": str(svg),
                "book_name": "Book1",
                "sheet_name": "Sheet1",
                "graph_name": "Graph1",
                "data_sha256": fp,
                "source_file": job.spec.resolved_data_file,
                "source_sha256": job.spec.source_sha256,
                "png_sha256": png_sha,
                "svg_sha256": svg_sha,
            }
        manifest_path.write_text(
            json.dumps(
                {
                    "version": 1,
                    "engine": "origin",
                    "dpi": 600,
                    "opju_path": str(opju_path),
                    "opju_sha256": opju_sha,
                    "figures_dir": str(figures_dir),
                    "charts": charts_json,
                },
                ensure_ascii=False,
                indent=2,
            ),
            encoding="utf-8",
        )
        return OriginBatchArtifacts(opju_path=opju_path, figures_dir=figures_dir, manifest_path=manifest_path, charts=results)

    monkeypatch.setattr(builder_mod, "render_deck_charts_in_origin", fake_origin_runner)
    monkeypatch.setattr(builder_mod, "is_origin_available", lambda: True)
    monkeypatch.setattr(qa_mod, "is_origin_available", lambda: True)

    out_dir = tmp_path / "published"
    rc = main(["build", str(cfg), "-o", str(out_dir), "--no-script", "--fail-on", "medium"])
    assert rc == 0
    assert calls == [1]

    final_pptx = out_dir / "origin_demo.pptx"
    final_opju = out_dir / "origin_demo_origin.opju"
    final_manifest = out_dir / "origin_demo_origin_manifest.json"
    final_figs = out_dir / "origin_demo_origin_figures"
    assert final_pptx.is_file() and final_opju.is_file() and final_manifest.is_file()
    assert (final_figs / "slide_01.png").is_file() and (final_figs / "slide_01.svg").is_file()

    # Manifest must point strictly to final published paths (zero leaked .jlu_build_stage_ temp paths!)
    manifest_text = final_manifest.read_text(encoding="utf-8")
    assert ".jlu_build_stage_" not in manifest_text
    assert json.loads(manifest_text)["opju_path"] == str(final_opju)

    # Post-publish Gate 2 QA (auto-discovering sibling manifest) passes cleanly even with Origin's pHYs=300 header!
    deck = load_deck_spec(cfg)
    assert deck.slides[0].chart.source_sha256
    rep_ok = audit_pptx_file(final_pptx, expected_spec=deck)
    assert rep_ok.passed("medium"), rep_ok.findings

    # Atomic rollback guard: locked SVG during v2 rebuild MUST roll back EVERY v1 artifact byte-for-byte!
    tracked_v1 = {
        p: hashlib.sha256(p.read_bytes()).hexdigest()
        for p in (
            final_pptx,
            final_opju,
            final_manifest,
            final_figs / "slide_01.png",
            final_figs / "slide_01.svg",
            out_dir / ".jlu_ppt_build_state.json",
        )
    }
    version_tag[0] = 2
    real_replace = os.replace

    def fail_on_svg(src, dst):
        if Path(dst).name == "slide_01.svg" and ".bak_" not in Path(src).name:
            raise PermissionError("模拟 SVG 文件被其他程序占用")
        return real_replace(src, dst)

    monkeypatch.setattr(cli_mod.os, "replace", fail_on_svg)
    with pytest.raises(PermissionError, match="SVG"):
        main(["build", str(cfg), "-o", str(out_dir), "--no-script", "--fail-on", "medium"])
    monkeypatch.setattr(cli_mod.os, "replace", real_replace)
    for p, expected_sha in tracked_v1.items():
        assert hashlib.sha256(p.read_bytes()).hexdigest() == expected_sha, f"{p.name} 未完整回滚"

    # Manual OPJU edit protection: editing .opju (while leaving .pptx untouched!) MUST block rebuild without --force
    orig_opju_bytes = final_opju.read_bytes()
    edited_opju = b"USER-MANUAL-ORIGIN-FIT-EDIT"
    final_opju.write_bytes(edited_opju)
    assert check_manual_edit_conflict(final_opju) is not None
    rc_blocked = main(["build", str(cfg), "-o", str(out_dir), "--no-script", "--fail-on", "medium"])
    assert rc_blocked == 2
    assert final_opju.read_bytes() == edited_opju

    # Gate 2 provenance guard catches altered .opju bytes (non-empty) & altered SVG & missing manifest & tampered PPTX image!
    rep_opju_tampered = audit_pptx_file(final_pptx, expected_spec=deck)
    assert any(f.code == "origin_provenance_mismatch" and f.severity == "high" for f in rep_opju_tampered.findings)
    final_opju.write_bytes(orig_opju_bytes)

    orig_svg = (final_figs / "slide_01.svg").read_bytes()
    (final_figs / "slide_01.svg").write_bytes(b"<svg>TAMPERED</svg>")
    rep_svg_tampered = audit_pptx_file(final_pptx, expected_spec=deck)
    assert any(f.code == "origin_provenance_mismatch" and f.severity == "high" and f.slide == 1 for f in rep_svg_tampered.findings)
    (final_figs / "slide_01.svg").write_bytes(orig_svg)

    # Replacing the embedded chart PNG inside the PPTX must also be caught by Gate 2!
    tampered_pptx = tmp_path / "swapped_img.pptx"
    alt_png = tmp_path / "alt.png"
    Image.new("RGB", (4080, 2640), (240, 240, 240)).save(alt_png, dpi=(600, 600))
    alt_bytes = alt_png.read_bytes()
    with ZipFile(final_pptx) as zin, ZipFile(tampered_pptx, "w") as zout:
        for name in zin.namelist():
            data = zin.read(name)
            if name.startswith("ppt/media/") and hashlib.sha256(data).hexdigest() == json.loads(manifest_text)["charts"]["slide_01"]["png_sha256"]:
                data = alt_bytes
            zout.writestr(name, data)
    rep_swapped = audit_pptx_file(tampered_pptx, expected_spec=deck, origin_manifest=final_manifest)
    assert any(f.code == "origin_provenance_mismatch" and f.severity == "high" and f.slide == 1 for f in rep_swapped.findings)

    # Missing sibling manifest when expected_spec has Origin charts must NOT silently pass!
    final_manifest.unlink()
    rep_no_manifest = audit_pptx_file(final_pptx, expected_spec=deck)
    assert any(f.code == "origin_provenance_mismatch" and f.severity == "high" for f in rep_no_manifest.findings)

    # Rebuild with --force succeeds cleanly even after manual .opju edit
    final_opju.write_bytes(edited_opju)
    rc_force = main(["build", str(cfg), "-o", str(out_dir), "--no-script", "--fail-on", "medium", "--force"])
    assert rc_force == 0
    assert check_manual_edit_conflict(final_opju) is None


def test_anti_hollow_cards_and_split_rhythm_guards(tmp_path):
    """Layout rhythm and density guards: catch duplicate TOCs, 3+ same-side splits, and hollow oversized cards."""
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.util import Pt
    from jlu_ppt.schema import DeckMeta, DeckSpec, SlideSpec, TableSpec

    # 1. Gate 1 catches consecutive TOC slides and 3 consecutive same-polarity left-right split slides
    bad_rhythm = DeckSpec(
        DeckMeta("节奏守卫测试", theme="seminar"),
        ["方法", "实验"],
        [
            SlideSpec("s1", "cover"),
            SlideSpec("s2", "toc", section_index=None),
            SlideSpec("s3", "toc", section_index=0, prose="导语"),
            SlideSpec("s4", "theory_result", title="模型一", section_index=0, prose="说明"),
            SlideSpec(
                "s5",
                "prose_table",
                title="对比二",
                section_index=0,
                prose="对比",
                table=TableSpec(["指标", "值"], [["A", "1"]]),
            ),
            SlideSpec("s6", "prose_figure", title="结果三", section_index=0, figure_position="right", prose="分析"),
        ],
    )
    codes = {f.code for f in audit_deck_spec(bad_rhythm)}
    assert "duplicate_toc_slide" in codes
    assert "consecutive_same_side_splits" in codes

    # Flipping figure_position on Slide 6 breaks the same-side streak cleanly
    bad_rhythm.slides.pop(1)  # remove duplicate generic TOC
    bad_rhythm.slides[-1].figure_position = "left"
    fixed_codes = {f.code for f in audit_deck_spec(bad_rhythm)}
    assert "duplicate_toc_slide" not in fixed_codes
    assert "consecutive_same_side_splits" not in fixed_codes

    # 2. Compact card heights on defense prose_table, timeline, key_claim, metrics_grid & block_flow (no hollow bloat!)
    deck = load_deck_spec("examples/layout_catalog.yaml")
    for sl in deck.slides:
        if sl.chart is not None:
            sl.chart.render_mode = "native" if sl.chart.kind in {"line", "bar", "scatter"} else "image"
    cat_pptx = DeckBuilder().build(deck, tmp_path / "compact_catalog.pptx")
    rep = audit_pptx_file(cat_pptx, expected_spec=deck)
    assert not [f for f in rep.findings if f.code == "hollow_oversized_card"], rep.findings
    prs = Presentation(cat_pptx)
    # block_flow cards (Slide 12) must stay compact (<= 2.65 in), never bloated 4.1 in hollow columns
    flow_cards = [s for s in prs.slides[11].shapes if s.name.startswith("bg_flow_card_")]
    assert len(flow_cards) == 4
    assert all(s.height <= Inches(2.65) for s in flow_cards)

    # defense prose_table with short 1-line prose + captioned multi-row table & note must NOT bloat into hollow card
    from jlu_ppt.schema import ChartSpec

    def_spec = DeckSpec(
        DeckMeta("答辩紧凑测试", theme="defense"),
        ["结果"],
        [
            SlideSpec(
                "d1",
                "prose_table",
                title="短文配带表题三线表",
                section_index=0,
                prose="本策略显著降低预测误差。",
                table=TableSpec(
                    ["策略", "形成能 MAE", "命中率"],
                    [["静态基线", "28.0", "9.4%"], ["成分通道", "16.5", "33.0%"], ["结构通道", "11.0", "82.0%"]],
                    caption="表 1  多策略量化对比",
                    note="注：独立测试集均值。",
                ),
            ),
            SlideSpec(
                "d2",
                "prose_figure",
                title="单条长结论自适应撑开",
                section_index=0,
                prose="右侧展示帕累托散点前沿。",
                takeaways=[
                    {
                        "label": "详细机理解释",
                        "body": "在百万级候选化学空间中联合对称替换与随机成分生成，不仅显著压低分布外形成能预测平均绝对误差，还能利用集成不确定度定向筛选高价值候选结构送入第一性原理弛豫，使计算开销与热力学稳定命中率在宽样本规模区间内保持同步改善且不出现过拟合抖动，从而全面优于传统单轮静态代理基线，具备良好泛化能力与可复现性。",
                    }
                ],
                chart=ChartSpec(
                    "scatter",
                    xlabel="形成能 MAE (meV/atom)",
                    ylabel="稳定晶体命中率 (%)",
                    x=[28.0, 16.5, 11.0],
                    series=[{"label": "主动学习", "y": [28.0, 68.0, 82.0]}],
                    render_mode="native",
                ),
            ),
        ],
    )
    def_pptx = DeckBuilder().build(def_spec, tmp_path / "def_compact.pptx")
    def_rep = audit_pptx_file(def_pptx, expected_spec=def_spec)
    assert def_rep.passed("medium"), def_rep.findings

    # 3. Gate 2 hollow_oversized_card catches a synthetic 4.2 in tall card containing only 2 short lines
    prs_bad = Presentation(def_pptx)
    sl_bad = prs_bad.slides[0]
    tall = sl_bad.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(1.4), Inches(2.8), Inches(4.2))
    tall.name = "synthetic_hollow_card"
    tall.fill.solid()
    tall.fill.fore_color.rgb = RGBColor(248, 250, 252)
    tb = sl_bad.shapes.add_textbox(Inches(0.95), Inches(2.9), Inches(2.5), Inches(0.7))
    p = tb.text_frame.paragraphs[0]
    r = p.add_run()
    r.text = "两行短文字\n空旷大框"
    r.font.size = Pt(12)
    hollow_path = tmp_path / "hollow.pptx"
    prs_bad.save(hollow_path)
    rep_hollow = audit_pptx_file(hollow_path)
    assert any(f.code == "hollow_oversized_card" and f.severity == "medium" and f.slide == 1 for f in rep_hollow.findings)


def test_paper_type_and_terminology_ledger_guard(tmp_path):
    """Verify paper_type validation, cross-slide terminology ledger Gate 1 checks, and script output."""
    from jlu_ppt.schema import DeckMeta, DeckSpec, SlideSpec, StorylineSpec, TableSpec, TermEntry
    from jlu_ppt.tokens import PAPER_TYPE_LABELS

    # 1. Invalid paper_type, cross-entry conflicts, and malformed YAML types rejected
    bad_spec = DeckSpec(
        DeckMeta(
            "校验测试",
            theme="seminar",
            storyline=StorylineSpec(
                paper_type="unknown_arc",
                terminology=[
                    TermEntry(canonical="", banned_variants=["x"]),
                    TermEntry(canonical="DFT", banned_variants=["DFT"]),
                    TermEntry(canonical="dft", banned_variants=[]),
                    TermEntry(canonical="MAE", banned_variants=["dFt"]),
                ],
            ),
        ),
        ["方法"],
        [SlideSpec("s1", "key_claim", title="结论", section_index=0, claim="核心论断")],
    )
    errs = bad_spec.validate()
    assert any("paper_type" in e for e in errs)
    assert any("non-empty canonical" in e for e in errs)
    assert sum("conflicts with a canonical" in e for e in errs) == 2
    assert any("Duplicate canonical" in e for e in errs)

    bad_yaml = tmp_path / "bad_ledger.yaml"
    bad_yaml.write_text(
        "meta:\n  title: 非法台账\n  storyline:\n    terminology:\n      - canonical: null\n"
        "slides:\n  - {id: s1, layout: key_claim, title: 结论, claim: 测试}\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="canonical must be a non-empty string"):
        load_deck_spec(bad_yaml)
    bad_yaml2 = tmp_path / "bad_ledger_dict.yaml"
    bad_yaml2.write_text(
        "meta:\n  title: 非法台账\n  storyline:\n    terminology: {}\n"
        "slides:\n  - {id: s1, layout: key_claim, title: 结论, claim: 测试}\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="must be a list"):
        load_deck_spec(bad_yaml2)

    # 2. Clean deck: canonical terms, long-variant-superset test, subscript CO_{2}, and ASCII non-word "redfting"
    ledger = [
        TermEntry("主动学习筛选", "Active Learning Screening", ["主动学习筛选法", "D.F.T."]),
        TermEntry("主动学习筛选 (DFT)", "含缩写全称", ["学习筛选"]),
        TermEntry("DFT", "密度泛函理论缩写", ["dft"]),
        TermEntry("CO_{2}", "二氧化碳化学式", ["CO2"]),
        TermEntry("GNoME", "材料探索图网络", ["GNOME", "gnome"]),
        TermEntry("P(A|B)", "条件概率记号", ["P(A / B)"]),
        TermEntry("热力学凸包能", "Energy Above Convex Hull", ["相图凸壳能"]),
    ]
    clean_deck = DeckSpec(
        DeckMeta(
            "术语一致性测试",
            theme="seminar",
            storyline=StorylineSpec(
                paper_type="discovery",
                core_thesis="采用主动学习筛选 (DFT) 优化热力学凸包能与 CO_{2} 催化材料探索。",
                terminology=ledger,
            ),
        ),
        ["方法"],
        [
            SlideSpec(
                "s1",
                "prose_table",
                title="主动学习筛选与 CO_{2} 催化分析",
                section_index=0,
                prose="本文采用 DFT 与 GNoME 计算 ==CO_{2}== 吸附及热力学凸包能，且 redfting 仅作示意词边界辅助。",
                table=TableSpec(["指标", "说明"], [["热力学凸包能", "DFT 5 轮收敛"]]),
                speaker_notes="口头讲稿统一使用主动学习筛选 (DFT)、CO_{2} 与热力学凸包能。",
            )
        ],
    )
    assert not clean_deck.validate()
    assert not audit_deck_spec(clean_deck)

    # 3. Drifted variants: long variant containing short canonical ("主动学习筛选法"), flat "CO2", deduplicated "GNOME"
    drifted = DeckSpec(
        DeckMeta(
            "术语漂移测试",
            theme="seminar",
            storyline=StorylineSpec(paper_type="engineering", terminology=ledger),
        ),
        ["方法"],
        [
            SlideSpec(
                "s1",
                "prose_table",
                title="主动学习筛选法与 CO2 评估",
                section_index=0,
                prose="这里误写成 ==相图凸壳能==、dft 与 GNOME 模型。",
                table=TableSpec(["方法"], [["D.F.T."]]),
                speaker_notes="讲稿里仍保留标准 DFT 与 CO_{2}。",
            )
        ],
    )
    term_findings = [f for f in audit_deck_spec(drifted) if f.code == "inconsistent_terminology"]
    # Exactly 6 unique findings (主动学习筛选法, CO2, 相图凸壳能, dft, GNOME deduplicated once, D.F.T.)
    assert len(term_findings) == 6, term_findings
    assert all(f.slide == 1 and f.severity == "medium" for f in term_findings)

    # 4. Both Markdown (with escaped pipe P(A\|B)) and Word (.docx) render paper_type label and terminology table
    md = render_script_markdown(clean_deck)
    assert r"P(A\|B)" in md
    docx_path = build_companion_docx(clean_deck, tmp_path / "ledger_notes.docx")
    doc = Document(docx_path)
    docx_text = "\n".join(
        [p.text for p in doc.paragraphs]
        + [cell.text for tbl in doc.tables for row in tbl.rows for cell in row.cells]
    )
    for out_text in (md, docx_text):
        assert PAPER_TYPE_LABELS["discovery"] in out_text
        assert "统一术语台账" in out_text
        assert "主动学习筛选 (DFT)" in out_text
        assert "相图凸壳能" in out_text


def test_no_origin_second_channel_fallback(tmp_path, monkeypatch):
    """Verify seamless Channel 2 fallback (native PPTX charts + Matplotlib 300 DPI) when Origin is unavailable."""
    from PIL import Image
    from jlu_ppt import builder as builder_mod
    from jlu_ppt import qa as qa_mod
    from jlu_ppt.charts import render_chart
    from jlu_ppt.origin_charts import OriginRenderError
    from jlu_ppt.schema import (
        ChartSpec,
        DeckMeta,
        DeckSpec,
        SlideSpec,
        should_use_native_chart,
        should_use_origin_chart,
    )

    # 1. Routing truth table under origin_available=False
    bar = ChartSpec("bar", x=["A", "B"], series=[{"label": "S", "y": [1, 2]}], render_mode="auto")
    dual = ChartSpec(
        "multi_zone",
        x=[10, 20],
        series=[{"label": "L", "y": [1, 2]}, {"label": "R", "y": [3, 4], "axis": "right"}],
        ylabel_right="R",
        render_mode="auto",
    )
    forced_origin = ChartSpec("bar", x=["A"], series=[{"label": "S", "y": [1]}], render_mode="origin")
    assert not should_use_origin_chart(bar, origin_available=False)
    assert should_use_native_chart(bar, origin_available=False)
    assert not should_use_origin_chart(dual, origin_available=False)
    assert not should_use_native_chart(dual, origin_available=False)
    assert should_use_origin_chart(forced_origin, origin_available=False)

    # 2. Matplotlib scatter rendering works directly for render_mode='image'
    sc_spec = ChartSpec(
        "scatter",
        xlabel="形成能 MAE (meV/atom)",
        ylabel="稳定晶体命中率 (%)",
        x=[28.0, 16.5, 11.0],
        series=[
            {"label": "主动学习", "y": [28.0, 68.0, 82.0], "color": "#144399"},
            {"label": "基线", "x": [38.0, 31.0, 27.5], "y": [6.0, 14.0, 20.0], "color": "#C00000", "linestyle": "--"},
        ],
        render_mode="image",
    )
    sc_png = render_chart(sc_spec, tmp_path / "scatter_fallback.png")
    with Image.open(sc_png) as im:
        assert im.format == "PNG" and im.width > 1200

    # 3. Simulate a machine with NO Origin installed -> full layout_catalog & defense_demo build & QA cleanly!
    monkeypatch.setattr(builder_mod, "is_origin_available", lambda: False)
    monkeypatch.setattr(qa_mod, "is_origin_available", lambda: False)

    out_cat = tmp_path / "cat_no_origin"
    rc_cat = main(["build", "examples/layout_catalog.yaml", "-o", str(out_cat), "--no-script", "--fail-on", "medium"])
    assert rc_cat == 0
    cat_pptx = out_cat / "layout_catalog.pptx"
    assert cat_pptx.is_file()
    assert not (out_cat / "layout_catalog_origin.opju").exists()
    assert not (out_cat / "layout_catalog_origin_manifest.json").exists()
    info = inspect_pptx(cat_pptx)
    # Slides 8 (line), 11 (bar), 13 (scatter) -> native editable Excel charts; Slide 15 (multi_zone) -> Matplotlib PNG
    assert sum(s["native_chart_count"] for s in info["slides"]) == 3
    # Standalone CLI qa also passes cleanly with 0 findings on a no-Origin host
    assert main(["qa", str(cat_pptx), "--spec", "examples/layout_catalog.yaml", "--fail-on", "medium"]) == 0

    out_def = tmp_path / "def_no_origin"
    rc_def = main(["build", "examples/defense_demo.yaml", "-o", str(out_def), "--no-script", "--fail-on", "medium"])
    assert rc_def == 0
    assert (out_def / "defense_demo.pptx").is_file()
    assert not (out_def / "defense_demo_origin.opju").exists()

    # 4. Explicit --no-origin works even when Origin IS detected on the host!
    monkeypatch.setattr(builder_mod, "is_origin_available", lambda: True)
    monkeypatch.setattr(qa_mod, "is_origin_available", lambda: True)
    out_flag = tmp_path / "flag_no_origin"
    rc_flag = main(
        ["build", "examples/layout_catalog.yaml", "-o", str(out_flag), "--no-origin", "--no-script", "--fail-on", "medium"]
    )
    assert rc_flag == 0
    assert not (out_flag / "layout_catalog_origin.opju").exists()
    assert main(["qa", str(out_flag / "layout_catalog.pptx"), "--spec", "examples/layout_catalog.yaml", "--no-origin", "--fail-on", "medium"]) == 0

    # 5. JLU_PPT_NO_ORIGIN=1 uniformly disables Origin across builder, qa, and availability detection
    monkeypatch.undo()
    monkeypatch.setenv("JLU_PPT_NO_ORIGIN", "1")
    from jlu_ppt.origin_charts import is_origin_available as real_origin_avail

    assert not real_origin_avail()
    out_env = tmp_path / "env_no_origin"
    assert main(["build", "examples/seminar_demo.yaml", "-o", str(out_env), "--no-script", "--fail-on", "medium"]) == 0
    assert main(["qa", str(out_env / "seminar_demo.pptx"), "--spec", "examples/seminar_demo.yaml", "--fail-on", "medium"]) == 0

    # 6. Explicit render_mode='origin' MUST still fail loudly when Origin is unavailable or --no-origin is set!
    explicit_deck = DeckSpec(
        DeckMeta("强制 Origin 测试", theme="seminar"),
        ["实验"],
        [SlideSpec("s1", "hero_figure", title="图", section_index=0, chart=forced_origin)],
    )
    with pytest.raises(OriginRenderError, match="render_mode='origin'"):
        DeckBuilder(allow_origin=False).build(explicit_deck, tmp_path / "fail_origin.pptx")

    # 7. Dual-axis scatter, bar, and hist_fit fallback: right-axis series render on twinx (never clipped to left ylim!)
    monkeypatch.undo()
    dual_sc = ChartSpec(
        "scatter",
        xlabel="样本",
        ylabel="左指标",
        ylabel_right="右指标",
        ylim=[0, 3],
        ylim_right=[0, 250],
        x=[1, 2],
        series=[
            {"label": "左轴散点", "y": [1, 2], "color": "#144399", "size": [45, 75]},
            {"label": "右轴散点", "y": [100, 200], "axis": "right", "color": "#C00000"},
        ],
        render_mode="image",
    )
    dual_bar = ChartSpec(
        "bar",
        xlabel="体系",
        ylabel="MAE (meV/atom)",
        ylabel_right="命中率 (%)",
        ylim=[0, 40],
        ylim_right=[0, 100],
        x=["M1", "M2"],
        series=[
            {"label": "误差", "y": [21, 11], "color": "#144399"},
            {"label": "命中率", "y": [51, 82], "axis": "right", "color": "#C00000"},
        ],
        render_mode="image",
    )
    dual_hf = ChartSpec(
        "hist_fit",
        xlabel="区间",
        ylabel="频次",
        ylabel_right="累计占比 (%)",
        ylim=[0, 10],
        ylim_right=[0, 100],
        x=[1, 2, 3],
        series=[
            {"type": "bar", "label": "频次", "y": [2, 5, 3]},
            {"type": "line", "label": "累计", "y": [20, 70, 100], "axis": "right"},
        ],
        render_mode="image",
    )
    import matplotlib.pyplot as plt

    captured_axes: list[tuple[tuple[float, float], tuple[float, float], int, int]] = []
    real_close = plt.close

    def _capture_close(fig=None):
        if fig is not None and hasattr(fig, "axes") and len(fig.axes) == 2:
            ax_l, ax_r = fig.axes[0], fig.axes[1]
            left_pts = len(ax_l.collections) + len(ax_l.patches) + len(ax_l.lines)
            right_pts = len(ax_r.collections) + len(ax_r.patches) + len(ax_r.lines)
            captured_axes.append((ax_l.get_ylim(), ax_r.get_ylim(), left_pts, right_pts))
        return real_close(fig)

    monkeypatch.setattr(plt, "close", _capture_close)
    for idx_c, cspec in enumerate((dual_sc, dual_bar, dual_hf), 1):
        out_img = render_chart(cspec, tmp_path / f"dual_{idx_c}.png")
        with Image.open(out_img) as im:
            assert im.format == "PNG" and im.width > 1200
    monkeypatch.setattr(plt, "close", real_close)
    assert len(captured_axes) == 3
    assert captured_axes[0][0] == (0.0, 3.0) and captured_axes[0][1] == (0.0, 250.0)
    assert captured_axes[1][0] == (0.0, 40.0) and captured_axes[1][1] == (0.0, 100.0)
    assert captured_axes[2][0] == (0.0, 10.0) and captured_axes[2][1] == (0.0, 100.0)
    assert all(lp > 0 and rp > 0 for _, _, lp, rp in captured_axes)

    # Verify right-axis scatter actually uses twinx (two axes created) by building a dual-axis scatter slide in Channel 2
    dual_sc_auto = ChartSpec(
        "scatter",
        xlabel="样本",
        ylabel="左指标",
        ylabel_right="右指标",
        ylim=[0, 3],
        ylim_right=[0, 250],
        x=[1, 2],
        series=[
            {"label": "左轴散点", "y": [1, 2], "color": "#144399"},
            {"label": "右轴散点", "y": [100, 200], "axis": "right", "color": "#C00000"},
        ],
        render_mode="auto",
    )
    dual_deck = DeckSpec(
        DeckMeta("双纵轴散点降级测试", theme="seminar"),
        ["实验"],
        [SlideSpec("s1", "hero_figure", title="双轴散点", section_index=0, chart=dual_sc_auto)],
    )
    dual_pptx = DeckBuilder(allow_origin=False).build(dual_deck, tmp_path / "dual_scatter.pptx")
    assert audit_pptx_file(dual_pptx, expected_spec=dual_deck).passed("medium")

    # 8. Channel provenance persistence across hosts and same-directory switches:
    # (a) Origin-built PPTX with deleted manifest MUST still fail high even on a no-Origin host or with --no-origin!
    # (b) Same-directory rebuild switching from Origin -> --no-origin MUST pass plain `qa --spec` while keeping .opju intact!
    import hashlib
    import json
    from jlu_ppt.origin_charts import OriginBatchArtifacts, OriginChartResult
    from jlu_ppt.schema import chart_data_fingerprint

    def _stub_origin(jobs, opju_path, figures_dir, manifest_path, **_kw):
        opju_path.parent.mkdir(parents=True, exist_ok=True)
        figures_dir.mkdir(parents=True, exist_ok=True)
        opju_bytes = b"STUB-OPJU-V1"
        opju_path.write_bytes(opju_bytes)
        charts_json = {}
        res_map = {}
        for job in jobs:
            png = figures_dir / f"{job.key}.png"
            svg = figures_dir / f"{job.key}.svg"
            Image.new("RGB", (int(job.figsize_in[0] * 600), int(job.figsize_in[1] * 600)), (250, 250, 255)).save(
                png, dpi=(600, 600)
            )
            svg.write_text("<svg xmlns='http://www.w3.org/2000/svg'/>", encoding="utf-8")
            psha = hashlib.sha256(png.read_bytes()).hexdigest()
            ssha = hashlib.sha256(svg.read_bytes()).hexdigest()
            fp = chart_data_fingerprint(job.spec)
            res_map[job.key] = OriginChartResult(
                job.key, job.slide_no, job.slot, png, svg, "B1", "S1", "G1", fp, "", "", psha, ssha
            )
            charts_json[job.key] = {
                "slide_no": job.slide_no,
                "slot": job.slot,
                "png_path": str(png),
                "svg_path": str(svg),
                "book_name": "B1",
                "sheet_name": "S1",
                "graph_name": "G1",
                "data_sha256": fp,
                "source_file": "",
                "source_sha256": "",
                "png_sha256": psha,
                "svg_sha256": ssha,
            }
        manifest_path.write_text(
            json.dumps(
                {
                    "version": 1,
                    "engine": "origin",
                    "dpi": 600,
                    "opju_path": str(opju_path),
                    "opju_sha256": hashlib.sha256(opju_bytes).hexdigest(),
                    "figures_dir": str(figures_dir),
                    "charts": charts_json,
                }
            ),
            encoding="utf-8",
        )
        return OriginBatchArtifacts(opju_path, figures_dir, manifest_path, res_map)

    monkeypatch.setattr(builder_mod, "render_deck_charts_in_origin", _stub_origin)
    monkeypatch.setattr(builder_mod, "is_origin_available", lambda: True)
    monkeypatch.setattr(qa_mod, "is_origin_available", lambda: True)

    shared_dir = tmp_path / "same_dir_switch"
    assert main(["build", "examples/layout_catalog.yaml", "-o", str(shared_dir), "--no-script", "--fail-on", "medium"]) == 0
    origin_pptx = shared_dir / "layout_catalog.pptx"
    origin_manifest_path = shared_dir / "layout_catalog_origin_manifest.json"
    origin_opju_path = shared_dir / "layout_catalog_origin.opju"
    assert origin_manifest_path.is_file() and origin_opju_path.is_file()

    # Copy Origin-built PPTX to a separate dir WITHOUT manifest, simulate no-Origin host -> MUST still fail high!
    isolated = tmp_path / "cross_host_no_manifest"
    isolated.mkdir()
    copied_origin_pptx = isolated / "layout_catalog.pptx"
    copied_origin_pptx.write_bytes(origin_pptx.read_bytes())
    monkeypatch.setattr(builder_mod, "is_origin_available", lambda: False)
    monkeypatch.setattr(qa_mod, "is_origin_available", lambda: False)
    rep_deleted_cross_host = audit_pptx_file(copied_origin_pptx, expected_spec=load_deck_spec("examples/layout_catalog.yaml"))
    assert any(f.code == "origin_provenance_mismatch" and f.severity == "high" for f in rep_deleted_cross_host.findings)
    assert main(["qa", str(copied_origin_pptx), "--spec", "examples/layout_catalog.yaml", "--no-origin", "--fail-on", "high"]) == 1

    # Now rebuild in SAME shared_dir with --no-origin (leaving stale manifest + .opju untouched!)
    assert main(["build", "examples/layout_catalog.yaml", "-o", str(shared_dir), "--no-origin", "--no-script", "--fail-on", "medium"]) == 0
    assert origin_opju_path.read_bytes() == b"STUB-OPJU-V1"  # existing .opju preserved untouched!
    assert origin_manifest_path.is_file()  # stale sibling manifest still present on disk
    # Plain `qa --spec` (no --no-origin flag!) MUST recognize recorded Channel 2 provenance and pass 0 findings!
    assert main(["qa", str(origin_pptx), "--spec", "examples/layout_catalog.yaml", "--fail-on", "medium"]) == 0

    # 9. Native bar/line category-label tamper detection: swapping A, B -> B, A in BOTH workbook & XML cache MUST be caught!
    monkeypatch.undo()
    cat_swap_spec = DeckSpec(
        DeckMeta("横轴篡改测试", theme="seminar"),
        ["实验"],
        [
            SlideSpec(
                "s1",
                "hero_figure",
                title="分类柱图",
                section_index=0,
                chart=ChartSpec("bar", xlabel="方案", ylabel="值", x=["方案甲", "方案乙"], series=[{"label": "得分", "y": [10, 20]}], render_mode="auto"),
            )
        ],
    )
    orig_bar_pptx = DeckBuilder(allow_origin=False).build(cat_swap_spec, tmp_path / "bar_orig.pptx")
    assert audit_pptx_file(orig_bar_pptx, expected_spec=cat_swap_spec).passed("medium")

    # Tamper category order in BOTH embedded XLSX AND chart XML c:strCache while leaving numeric Y values untouched!
    from io import BytesIO
    tampered_bar = tmp_path / "bar_cat_swapped.pptx"
    with ZipFile(orig_bar_pptx) as zin, ZipFile(tampered_bar, "w") as zout:
        for name in zin.namelist():
            data = zin.read(name)
            if name.startswith("ppt/charts/") and name.endswith(".xml"):
                txt = data.decode("utf-8").replace("方案甲", "__TMP__").replace("方案乙", "方案甲").replace("__TMP__", "方案乙")
                data = txt.encode("utf-8")
            elif name.startswith("ppt/embeddings/") and name.endswith(".xlsx"):
                wb_buf = BytesIO()
                with ZipFile(BytesIO(data)) as wbin, ZipFile(wb_buf, "w") as wbout:
                    for wname in wbin.namelist():
                        wdata = wbin.read(wname)
                        if wname.endswith(".xml"):
                            wtxt = wdata.decode("utf-8").replace("方案甲", "__TMP__").replace("方案乙", "方案甲").replace("__TMP__", "方案乙")
                            wdata = wtxt.encode("utf-8")
                        wbout.writestr(wname, wdata)
                data = wb_buf.getvalue()
            zout.writestr(name, data)
    rep_swapped_cat = audit_pptx_file(tampered_bar, expected_spec=cat_swap_spec)
    assert any(f.code == "chart_data_mismatch" and f.severity == "high" and f.slide == 1 for f in rep_swapped_cat.findings)

    # Also catch workbook-only category tamper even WITHOUT expected_spec!
    wb_only_tampered = tmp_path / "bar_wb_cat_only.pptx"
    with ZipFile(orig_bar_pptx) as zin, ZipFile(wb_only_tampered, "w") as zout:
        for name in zin.namelist():
            data = zin.read(name)
            if name.startswith("ppt/embeddings/") and name.endswith(".xlsx"):
                wb_buf = BytesIO()
                with ZipFile(BytesIO(data)) as wbin, ZipFile(wb_buf, "w") as wbout:
                    for wname in wbin.namelist():
                        wdata = wbin.read(wname)
                        if wname.endswith(".xml"):
                            wtxt = wdata.decode("utf-8").replace("方案甲", "__TMP__").replace("方案乙", "方案甲").replace("__TMP__", "方案乙")
                            wdata = wtxt.encode("utf-8")
                        wbout.writestr(wname, wdata)
                data = wb_buf.getvalue()
            zout.writestr(name, data)
    rep_wb_only = audit_pptx_file(wb_only_tampered)
    assert any(f.code == "chart_data_mismatch" and f.severity == "high" and f.slide == 1 for f in rep_wb_only.findings)

    # Leading-zero string category swap detection: ["001", "1"] swapped in BOTH workbook & XML cache MUST be caught!
    lz_spec = DeckSpec(
        DeckMeta("前导零分类测试", theme="seminar"),
        ["实验"],
        [
            SlideSpec(
                "s1",
                "hero_figure",
                title="前导零柱图",
                section_index=0,
                chart=ChartSpec("bar", xlabel="编号", ylabel="值", x=["001", "1"], series=[{"label": "得分", "y": [10, 20]}], render_mode="auto"),
            )
        ],
    )
    lz_orig = DeckBuilder(allow_origin=False).build(lz_spec, tmp_path / "lz_orig.pptx")
    assert audit_pptx_file(lz_orig, expected_spec=lz_spec).passed("medium")

    lz_swapped = tmp_path / "lz_swapped.pptx"
    with ZipFile(lz_orig) as zin, ZipFile(lz_swapped, "w") as zout:
        for name in zin.namelist():
            data = zin.read(name)
            if name.startswith("ppt/charts/") and name.endswith(".xml"):
                txt = data.decode("utf-8").replace(">001<", ">__TMP__<").replace(">1<", ">001<").replace(">__TMP__<", ">1<")
                data = txt.encode("utf-8")
            elif name.startswith("ppt/embeddings/") and name.endswith(".xlsx"):
                wb_buf = BytesIO()
                with ZipFile(BytesIO(data)) as wbin, ZipFile(wb_buf, "w") as wbout:
                    for wname in wbin.namelist():
                        wdata = wbin.read(wname)
                        if wname.endswith(".xml"):
                            wtxt = wdata.decode("utf-8").replace(">001<", ">__TMP__<").replace(">1<", ">001<").replace(">__TMP__<", ">1<")
                            wdata = wtxt.encode("utf-8")
                        wbout.writestr(wname, wdata)
                data = wb_buf.getvalue()
            zout.writestr(name, data)
    rep_lz = audit_pptx_file(lz_swapped, expected_spec=lz_spec)
    assert any(f.code == "chart_data_mismatch" and f.severity == "high" and f.slide == 1 for f in rep_lz.findings)


def test_restrained_red_defaults_and_deck_level_guards(tmp_path):
    """Ensure takeaways/key_claim cards default to pure blue, timeline/framework ban structural red, and decks cap red pages."""
    import xml.etree.ElementTree as ET
    from jlu_ppt.schema import ChartSpec, DeckMeta, DeckSpec, DiagramSpec, FrameworkLayer, SlideSpec, TimelineItem

    clean_deck = DeckSpec(
        DeckMeta("克制用红默认蓝白验证", theme="academic"),
        ["分析"],
        [
            SlideSpec(
                "kc",
                "key_claim",
                title="核心结论",
                section_index=0,
                claim="系统吞吐量提升 35%",
                takeaways=[{"label": "维度一", "body": "稳定收益"}, {"label": "维度二", "body": "低延迟收敛"}],
            ),
            SlideSpec(
                "pf",
                "prose_figure",
                title="图文对比",
                section_index=0,
                prose="两项核心指标同步改善。",
                takeaways=[{"label": "要点一", "body": "精度提升"}, {"label": "要点二", "body": "开销下降"}],
                chart=ChartSpec("bar", xlabel="方案", ylabel="值", x=["A", "B"], series=[{"label": "得分", "y": [10, 20]}], render_mode="auto"),
            ),
            SlideSpec(
                "tb",
                "top_bottom",
                title="上下结构",
                section_index=0,
                diagram=DiagramSpec("block_flow", config={"blocks": [{"title": "步骤一"}, {"title": "步骤二"}]}),
                takeaways=[{"label": "阶段一", "body": "输入校验"}, {"label": "阶段二", "body": "结果输出"}],
            ),
        ],
    )
    out_pptx = DeckBuilder(allow_origin=False).build(clean_deck, tmp_path / "clean_blue.pptx")
    with ZipFile(out_pptx) as zf:
        for idx in (1, 2, 3):
            sxml = zf.read(f"ppt/slides/slide{idx}.xml").decode("utf-8")
            assert 'val="C00000"' not in sxml, f"Slide {idx} should not auto-paint red without explicit highlight"
        core = ET.fromstring(zf.read("docProps/core.xml"))
        ns = {
            "dc": "http://purl.org/dc/elements/1.1/",
            "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
        }
        assert not (core.findtext("dc:creator", "", ns) or "").strip()
        assert not (core.findtext("cp:lastModifiedBy", "", ns) or "").strip()

    red_struct = DeckSpec(
        DeckMeta("结构染红拦截", theme="seminar"),
        ["综述"],
        [
            SlideSpec(
                "tl",
                "timeline",
                title="方法演进脉络",
                section_index=0,
                timeline_items=[
                    TimelineItem("2020", "阶段一", "基础方法"),
                    TimelineItem("2024", "阶段二", "扩展方法", highlight=True),
                ],
            ),
            SlideSpec(
                "fw",
                "framework",
                title="研究技术路线",
                section_index=0,
                framework_layers=[
                    FrameworkLayer("阶段一", ["A", "B"]),
                    FrameworkLayer("阶段二", ["C", "D"], highlight=True),
                ],
            ),
            SlideSpec(
                "rm",
                "hero_figure",
                title="独立路线图",
                section_index=0,
                diagram=DiagramSpec("roadmap", config={"layers": [{"label": "一", "nodes": ["A"], "highlight": True}]}),
            ),
        ],
    )
    f_struct = [f for f in audit_deck_spec(red_struct) if f.code == "unnecessary_structural_red"]
    assert {f.slide for f in f_struct} == {1, 2, 3}

    many_red_slides = [
        SlideSpec("s" + str(i), "key_claim", title=f"结论 {i}", section_index=0, claim=f"核心指标提升 =={i * 5}%==")
        for i in range(1, 5)
    ] + [
        SlideSpec("s" + str(i), "key_claim", title=f"结论 {i}", section_index=0, claim=f"常规补充结论 {i}")
        for i in range(5, 9)
    ]
    streak_deck = DeckSpec(DeckMeta("连续标红拦截", theme="seminar"), ["结果"], many_red_slides)
    assert any(f.code == "excessive_red_accent_pages" for f in audit_deck_spec(streak_deck))

    ratio_slides = [
        SlideSpec("r" + str(i), "key_claim", title=f"结论 {i}", section_index=0, claim=(f"收益 =={i}%==" if i % 2 == 1 else f"平铺说明 {i}"))
        for i in range(1, 8)
    ]
    ratio_deck = DeckSpec(DeckMeta("占比过高拦截", theme="seminar"), ["结果"], ratio_slides)
    assert any(f.code == "excessive_red_accent_pages" for f in audit_deck_spec(ratio_deck))

    ok_slides = [
        SlideSpec("k" + str(i), "key_claim", title=f"结论 {i}", section_index=0, claim=(f"收益 =={i}%==" if i in {1, 4, 7} else f"常规说明 {i}"))
        for i in range(1, 9)
    ]
    ok_deck = DeckSpec(DeckMeta("克制用红通过", theme="seminar"), ["结果"], ok_slides)
    assert not [f for f in audit_deck_spec(ok_deck) if f.code == "excessive_red_accent_pages"]

    bad_claim = DeckSpec(
        DeckMeta("论断标红超长拦截", theme="seminar"),
        ["结果"],
        [SlideSpec("bc", "key_claim", title="核心论点", section_index=0, claim="研究发现==整句超长标红结论，含逗号违规==")],
    )
    assert any(f.code == "overlong_red_emphasis" and f.slide == 1 for f in audit_deck_spec(bad_claim))


def test_restrained_red_yaml_highlight_and_renderer_aligned_counting(tmp_path):
    """Verify YAML takeaway.highlight persistence, light-ink non-red exclusion, key_claim fallback, and exact 5/6-slide boundaries."""
    import xml.etree.ElementTree as ET
    from pathlib import Path
    from jlu_ppt.schema import AchievementItem, DeckMeta, DeckSpec, GanttItem, MetricBlock, SlideSpec

    ns = {
        "dc": "http://purl.org/dc/elements/1.1/",
        "cp": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    }

    for tpl_name in ("academic_master.pptx", "jlu_defense_master.pptx", "jlu_seminar_master.pptx"):
        with ZipFile(Path("skill/assets/templates") / tpl_name) as zf:
            core = ET.fromstring(zf.read("docProps/core.xml"))
            assert not (core.findtext("dc:creator", "", ns) or "").strip(), tpl_name
            assert not (core.findtext("cp:lastModifiedBy", "", ns) or "").strip(), tpl_name
            assert not (core.findtext("dc:description", "", ns) or "").strip(), tpl_name

    kcm = DeckSpec(
        DeckMeta("纯指标论点", theme="academic"),
        ["分析"],
        [
            SlideSpec(
                "kcm",
                "key_claim",
                title="纯指标核心结论",
                section_index=0,
                claim="多维指标同步改善",
                metrics=[MetricBlock("指标一", ["精度高"]), MetricBlock("指标二", ["耗能低"])],
            )
        ],
    )
    kcm_pptx = DeckBuilder(allow_origin=False).build(kcm, tmp_path / "kcm.pptx")
    with ZipFile(kcm_pptx) as zf:
        assert 'val="C00000"' not in zf.read("ppt/slides/slide1.xml").decode("utf-8")
        core = ET.fromstring(zf.read("docProps/core.xml"))
        assert not (core.findtext("dc:description", "", ns) or "").strip()

    hl_yaml = tmp_path / "takeaway_hl.yaml"
    hl_yaml.write_text(
        "meta:\n  title: YAML 高亮保留\n  theme: academic\nsections: [分析]\nslides:\n"
        "  - id: s1\n    layout: key_claim\n    title: 结论\n    section_index: 0\n    claim: 总体收益\n"
        "    takeaways:\n      - {label: 指标一, body: 正常项}\n      - {label: 指标二, body: 重点项, highlight: true}\n",
        encoding="utf-8",
    )
    loaded_hl = load_deck_spec(hl_yaml)
    assert loaded_hl.slides[0].takeaways[1].get("highlight") is True
    hl_pptx = DeckBuilder(allow_origin=False).build(loaded_hl, tmp_path / "hl.pptx")
    with ZipFile(hl_pptx) as zf:
        assert 'val="C00000"' in zf.read("ppt/slides/slide1.xml").decode("utf-8")

    bad_hl_yaml = tmp_path / "bad_hl.yaml"
    bad_hl_yaml.write_text(
        "meta:\n  title: 非布尔高亮拦截\nsections: [分析]\nslides:\n"
        "  - id: s1\n    layout: key_claim\n    title: 结论\n    claim: 测试\n"
        "    takeaways:\n      - {label: A, body: B, highlight: 'false'}\n",
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="highlight must be a boolean"):
        load_deck_spec(bad_hl_yaml)

    short_5 = DeckSpec(
        DeckMeta("五页短稿豁免", theme="seminar"),
        ["结果"],
        [SlideSpec(f"s{i}", "key_claim", title=f"结论 {i}", section_index=0, claim=f"提升 =={i * 5}%==") for i in range(1, 6)],
    )
    assert not [f for f in audit_deck_spec(short_5) if f.code == "excessive_red_accent_pages"]

    exact_boundary_6 = DeckSpec(
        DeckMeta("六页临界通过", theme="seminar"),
        ["结果"],
        [
            SlideSpec(f"b{i}", "key_claim", title=f"结论 {i}", section_index=0, claim=(f"提升 =={i * 5}%==" if i <= 3 else f"说明 {i}"))
            for i in range(1, 7)
        ],
    )
    assert not [f for f in audit_deck_spec(exact_boundary_6) if f.code == "excessive_red_accent_pages"]

    fallback_red_deck = DeckSpec(
        DeckMeta("可见红字全覆盖", theme="seminar"),
        ["结果"],
        [
            SlideSpec("m1", "key_claim", title="回退论断", section_index=0, message="收益达到 ==1234567890123=="),
            SlideSpec("m2", "key_claim", title="回退二", section_index=0, message="提升 ==10%=="),
            SlideSpec(
                "m3",
                "achievements",
                title="成果状态标红",
                section_index=0,
                achievements=[AchievementItem("论文", "Demo Paper", "Nature", status="==已录用==")],
            ),
            SlideSpec(
                "m4",
                "gantt",
                title="周期表头标红",
                section_index=0,
                gantt_periods=["==Q1==", "Q2"],
                gantt_items=[GanttItem("阶段一", "实验", 1, 2, milestone="交付")],
            ),
            SlideSpec("m5", "key_claim", title="常规五", section_index=0, claim="普通说明五"),
            SlideSpec("m6", "key_claim", title="常规六", section_index=0, claim="普通说明六"),
        ],
    )
    fb_findings = audit_deck_spec(fallback_red_deck)
    assert any(f.code == "overlong_red_emphasis" and f.slide == 1 for f in fb_findings)
    assert any(f.code == "excessive_red_accent_pages" for f in fb_findings)

    white_milestone_deck = DeckSpec(
        DeckMeta("白色里程碑不误算", theme="academic"),
        ["进度"],
        [
            SlideSpec(
                f"g{i}",
                "gantt",
                title=f"进度 {i}",
                section_index=0,
                gantt_periods=["Q1", "Q2"],
                gantt_items=[GanttItem("阶段一", "任务", 1, 2, milestone="==完成==")],
            )
            for i in range(1, 7)
        ],
    )
    assert not [f for f in audit_deck_spec(white_milestone_deck) if f.code == "excessive_red_accent_pages"]
    wm_pptx = DeckBuilder(allow_origin=False).build(white_milestone_deck, tmp_path / "white_ms.pptx")
    with ZipFile(wm_pptx) as zf:
        assert 'val="C00000"' not in zf.read("ppt/slides/slide1.xml").decode("utf-8")
