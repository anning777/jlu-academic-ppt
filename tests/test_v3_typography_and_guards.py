"""Guard tests for v3 Scheme A typography, restrained red emphasis, pure blue-white cards,
unified IEEE+Nature figure rules, PDF staging, and v2 boundary regressions."""

from __future__ import annotations

import pathlib
import subprocess
import textwrap

import matplotlib
import matplotlib.pyplot as plt
from docx import Document
from docx.oxml.ns import qn as docx_qn
from pptx import Presentation
from pptx.enum.shapes import MSO_CONNECTOR
from pptx.util import Inches

from jlu_ppt import cli, renderer
from jlu_ppt.brand import BrandRegistry
from jlu_ppt.builder import DeckBuilder
from jlu_ppt.charts import render_chart
from jlu_ppt.diagrams import render_diagram, render_roadmap
from jlu_ppt.ooxml import A_NS
from jlu_ppt.qa import audit_deck_spec, audit_pptx_file
from jlu_ppt.schema import (
    ChartSpec,
    DeckMeta,
    DeckSpec,
    DiagramSpec,
    FrameworkLayer,
    SlideSpec,
    TableSpec,
    ZoneItem,
    load_deck_spec,
)
from jlu_ppt.script_gen import build_companion_docx
from jlu_ppt.tokens import (
    FONT_BODY_CN,
    FONT_BODY_EN,
    FONT_TITLE_CN,
    FONT_TITLE_EN,
    SLIDE_HEIGHT_IN,
    SLIDE_WIDTH_IN,
    ZONE_HIGH_HEADER,
    ZONE_LOW_HEADER,
    ZONE_MID_HEADER,
)


def test_scheme_a_role_based_typography_in_pptx_and_docx(tmp_path: pathlib.Path) -> None:
    reg = BrandRegistry()
    spec = DeckSpec(
        DeckMeta("分角色学术字体验证", subtitle_en="NSFC Typography Check", theme="seminar"),
        ["研究背景", "核心结果"],
        [
            SlideSpec(
                "t1",
                "prose_table",
                title="训练规模决定形成能预测收敛区间",
                section_index=1,
                prose="当 ==β = 1.0== 时，模型形成能误差降至 ==11.0 meV==。",
                table=TableSpec(["参数", "MAE (meV/atom)"], [["β = 1.0", "11.0"]], highlight_rows=[0]),
            ),
        ],
    )
    pptx_path = tmp_path / "fonts.pptx"
    DeckBuilder(reg).build(spec, pptx_path)

    prs = Presentation(str(pptx_path))
    slide = prs.slides[0]
    title_shape = next(s for s in slide.shapes if s.has_text_frame and "训练规模决定形成能预测收敛区间" in s.text_frame.text)
    title_run = title_shape.text_frame.paragraphs[0].runs[0]
    assert title_run._r.xpath("./a:rPr/a:ea/@typeface") == [FONT_TITLE_CN]
    assert title_run._r.xpath("./a:rPr/a:latin/@typeface") == [FONT_TITLE_EN]

    prose_shape = next(s for s in slide.shapes if s.has_text_frame and "模型形成能误差降至" in s.text_frame.text)
    for run in prose_shape.text_frame.paragraphs[0].runs:
        assert run._r.xpath("./a:rPr/a:ea/@typeface") == [FONT_BODY_CN]
        assert run._r.xpath("./a:rPr/a:latin/@typeface") == [FONT_BODY_EN]

    tbl_shape = next(s for s in slide.shapes if s.has_table)
    for cell in (tbl_shape.table.cell(0, 0), tbl_shape.table.cell(1, 1)):
        run = cell.text_frame.paragraphs[0].runs[0]
        assert run._r.xpath("./a:rPr/a:ea/@typeface") == [FONT_BODY_CN]
        assert run._r.xpath("./a:rPr/a:latin/@typeface") == [FONT_BODY_EN]

    docx_path = build_companion_docx(spec, tmp_path / "script.docx")
    doc = Document(str(docx_path))
    title_rfonts = doc.paragraphs[0].runs[0]._r.find(docx_qn("w:rPr")).find(docx_qn("w:rFonts"))
    assert title_rfonts.get(docx_qn("w:eastAsia")) == FONT_TITLE_CN
    assert title_rfonts.get(docx_qn("w:ascii")) == FONT_TITLE_EN


def test_restrained_keyword_only_red_emphasis_gate() -> None:
    good = DeckSpec(
        DeckMeta("克制标红通过用例"),
        ["分析"],
        [
            SlideSpec(
                "ok1",
                "prose_figure",
                title="克制标红示例",
                prose="在基准情景下，预测误差降幅达 ==60.7%== 且仅需 ==5 轮迭代== 即可收敛至高精度稳态。",
                figure_path="dummy.png",
            )
        ],
    )
    assert not [f for f in audit_deck_spec(good) if f.code == "overlong_red_emphasis"]

    whole_clause = DeckSpec(
        DeckMeta("整句标红拦截"),
        ["分析"],
        [
            SlideSpec(
                "bad1",
                "prose_figure",
                title="整句标红反例",
                prose="分析表明==当迭代轮次与样本规模持续扩增时，模型预测结果稳定收敛至高精度区间==。",
                figure_path="dummy.png",
            )
        ],
    )
    assert any(f.code == "overlong_red_emphasis" and f.severity == "medium" for f in audit_deck_spec(whole_clause))

    high_ratio = DeckSpec(
        DeckMeta("高占比标红拦截"),
        ["分析"],
        [
            SlideSpec(
                "bad2",
                "prose_figure",
                title="串联短词高占比反例",
                prose="本方法在 ==核心指标== 与 ==关键约束== 和 ==收敛速度== 上全面占优。",
                figure_path="dummy.png",
            )
        ],
    )
    assert any(f.code == "overlong_red_emphasis" and f.severity == "medium" for f in audit_deck_spec(high_ratio))


def test_zones_analysis_defaults_to_pure_blue_white_and_guards_pressure_palette(tmp_path: pathlib.Path) -> None:
    reg = BrandRegistry()
    spec_blue = DeckSpec(
        DeckMeta("纯蓝白卡片检验", theme="seminar"),
        ["启示"],
        [
            SlideSpec(
                "z1",
                "zones_analysis",
                title="对材料探索研究的启示",
                section_index=0,
                diagram=DiagramSpec("function_intuition", config={"preset": "logit_sensitivity"}),
                zones=[
                    ZoneItem(header="可借鉴的核心方法", body="等变图网络与 ==GNoME== 兼顾预测精度与探索效率。"),
                    ZoneItem(header="原文假设与局限", body="未计入==有限温度熵==。"),
                    ZoneItem(header="向动力学拓展", body="引入==声子谱校验==。"),
                ],
            )
        ],
    )
    assert audit_deck_spec(spec_blue) == []
    out_blue = tmp_path / "blue_cards.pptx"
    DeckBuilder(reg).build(spec_blue, out_blue)
    rep = audit_pptx_file(out_blue, brand_registry=reg, expected_spec=spec_blue)
    assert rep.findings == []

    # Verify zero traffic-light header fills exist and numbered 01/02/03 badges exist
    prs = Presentation(str(out_blue))
    slide = prs.slides[0]
    all_colors = {c.get("val", "").upper() for c in slide._element.iter(f"{{{A_NS}}}srgbClr")}
    assert ZONE_LOW_HEADER.lstrip("#") not in all_colors
    assert ZONE_MID_HEADER.lstrip("#") not in all_colors
    texts = [s.text_frame.text.strip() for s in slide.shapes if s.has_text_frame]
    assert "01" in texts and "02" in texts and "03" in texts

    # Unmatched pressure palette on a slide without chart pressure bands must be flagged
    bad_pressure = DeckSpec(
        DeckMeta("误用红黄绿套色"),
        ["启示"],
        [
            SlideSpec(
                "z2",
                "zones_analysis",
                zone_palette="pressure",
                title="无压力图却用红黄绿",
                diagram=DiagramSpec("function_intuition", config={"preset": "logit_sensitivity"}),
                zones=[
                    ZoneItem("low", "一", "内容"),
                    ZoneItem("high", "二", "内容"),
                ],
            )
        ],
    )
    assert any(f.code == "unmatched_pressure_palette" for f in audit_deck_spec(bad_pressure))


def test_unified_ieee_nature_figure_rules_in_charts_and_diagrams(tmp_path: pathlib.Path, monkeypatch) -> None:
    observed_axes: list[dict] = []
    orig_savefig = matplotlib.figure.Figure.savefig

    def _spy(self, *args, **kwargs):
        ax = self.axes[0]
        if ax.axison:
            leg = ax.get_legend()
            observed_axes.append(
                {
                    "top_visible": ax.spines["top"].get_visible(),
                    "right_visible": ax.spines["right"].get_visible(),
                    "linestyles": [ln.get_linestyle() for ln in ax.get_lines()],
                    "markers": [ln.get_marker() for ln in ax.get_lines()],
                    "legend_frame": leg.get_frame_on() if leg is not None else None,
                    "xtick_dir": plt.rcParams["xtick.direction"],
                }
            )
        return orig_savefig(self, *args, **kwargs)

    monkeypatch.setattr(matplotlib.figure.Figure, "savefig", _spy)

    # Multi-series line chart omits linestyle & marker -> engine auto-assigns distinct IEEE pairs
    ch = ChartSpec(
        kind="line",
        xlabel="时间 t (h)",
        ylabel="服务功能 F(t)",
        x=[0, 1, 2, 3],
        series=[
            {"label": "本文方法", "y": [1.0, 0.8, 0.9, 1.0]},
            {"label": "基线方法", "y": [1.0, 0.5, 0.6, 0.7]},
        ],
    )
    render_chart(ch, tmp_path / "line.png")
    render_diagram(DiagramSpec("function_intuition", config={"preset": "logit_sensitivity"}), tmp_path / "fn.png")

    assert len(observed_axes) == 2
    for rec in observed_axes:
        assert rec["top_visible"] is False
        assert rec["right_visible"] is False
        assert rec["legend_frame"] is False
        assert rec["xtick_dir"] == "out"
    # Auto-assigned dual channel encoding on line chart
    assert len(set(observed_axes[0]["linestyles"])) == 2
    assert len(set(observed_axes[0]["markers"])) == 2

    # Gate 1 catches missing axis label & explicit identical linestyle+marker
    bad_chart_spec = DeckSpec(
        DeckMeta("图表规范拦截"),
        ["图"],
        [
            SlideSpec(
                "c1",
                "prose_figure",
                title="缺坐标轴与同线型",
                chart=ChartSpec(
                    kind="line",
                    xlabel="",
                    ylabel="能量 (meV/atom)",
                    x=[1, 2],
                    series=[
                        {"label": "A", "y": [1, 2], "linestyle": "-", "marker": "o"},
                        {"label": "B", "y": [2, 3], "linestyle": "-", "marker": "o"},
                    ],
                ),
            )
        ],
    )
    codes = {f.code for f in audit_deck_spec(bad_chart_spec)}
    assert "chart_missing_axis_label" in codes
    assert "chart_missing_dual_encoding" in codes


def test_connector_compact_five_card_and_block_flow_regressions(tmp_path: pathlib.Path, monkeypatch) -> None:
    # 1. Horizontal & vertical straight connector lines (one zero side) must pass Gate 2
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_WIDTH_IN)
    prs.slide_height = Inches(SLIDE_HEIGHT_IN)
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(1), Inches(2), Inches(5), Inches(2))  # h == 0
    sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(3), Inches(1), Inches(3), Inches(4))  # w == 0
    line_pptx = tmp_path / "lines.pptx"
    prs.save(line_pptx)
    assert audit_pptx_file(line_pptx).findings == []

    # 2. Defense prose_figure with 113-char prose and 5 single-line takeaways validates AND compiles with 0 QA errors
    reg = BrandRegistry()
    spec_5 = DeckSpec(
        DeckMeta("五卡片回归验证", theme="defense"),
        ["分析"],
        [
            SlideSpec(
                "p5",
                "prose_figure",
                title="五卡片紧凑排版验证",
                section_index=0,
                prose="在多样本规模与多化学体系情景下系统对比五类关键指标，结果表明主动学习图网络策略在稳态与分布外工况下均保持显著领先，下面逐项列出核心结论。" + "测" * 45,
                takeaways=[{"label": f"要点 {i}", "body": f"简明结论 {i}"} for i in range(1, 6)],
                diagram=DiagramSpec("function_intuition", config={"preset": "logit_sensitivity"}),
            )
        ],
    )
    assert spec_5.validate() == []
    out_5 = tmp_path / "five_cards.pptx"
    DeckBuilder(reg).build(spec_5, out_5)
    rep_5 = audit_pptx_file(out_5, brand_registry=reg, expected_spec=spec_5)
    assert rep_5.counts["high"] == 0 and rep_5.counts["medium"] == 0, rep_5.findings

    # 3. Compact 8x4 roadmap with 15-char method stays strictly inside canvas bounds
    max_overflow_px: list[float] = []
    orig_savefig = matplotlib.figure.Figure.savefig

    def _check_bounds(self, *args, **kwargs):
        self.canvas.draw()
        r = self.canvas.get_renderer()
        w_px = self.get_figwidth() * self.dpi
        h_px = self.get_figheight() * self.dpi
        for txt in self.axes[0].texts:
            if not txt.get_text().strip():
                continue
            bb = txt.get_window_extent(renderer=r)
            max_overflow_px.append(max(0.0, -bb.x0, bb.x1 - w_px, -bb.y0, bb.y1 - h_px))
        return orig_savefig(self, *args, **kwargs)

    monkeypatch.setattr(matplotlib.figure.Figure, "savefig", _check_bounds)
    layers = [
        FrameworkLayer("阶段一", ["A", "B"], methods=["文献研究法"]),
        FrameworkLayer("阶段二", ["C", "D"], parent="耦合建模", methods=["随机混合整数二阶锥规划求解算法"]),
    ]
    render_roadmap(layers, tmp_path / "compact_long_method.png", figsize=(8.0, 4.0))
    assert max_overflow_px and max(max_overflow_px) == 0.0

    # 4. 7-step short block_flow validates and renders cleanly, while 10-step narrow block_flow is rejected
    seven_bf = DiagramSpec(
        "block_flow",
        config={"blocks": [{"title": f"步骤{i}", "items": [f"项{i}"]} for i in range(1, 8)]},
    )
    spec_7 = DeckSpec(
        DeckMeta("七步流程验证"),
        ["流程"],
        [SlideSpec("b7", "hero_figure", title="七步流程图", section_index=0, diagram=seven_bf)],
    )
    assert spec_7.validate() == []
    assert render_diagram(seven_bf, tmp_path / "bf7.png").is_file()

    ten_bf = DiagramSpec(
        "block_flow",
        config={"blocks": [{"title": f"步{i}"} for i in range(1, 11)]},
    )
    spec_10 = DeckSpec(
        DeckMeta("十步超宽拦截"),
        ["流程"],
        [SlideSpec("b10", "hero_figure", title="十步流程", section_index=0, diagram=ten_bf)],
    )
    assert any("too many blocks" in e for e in spec_10.validate())


def test_pdf_export_staging_and_example_decks_pass_medium_gate(tmp_path: pathlib.Path, monkeypatch) -> None:
    # 1. Both shipped example decks pass Gate 1 + Gate 2 with 0 high and 0 medium!
    reg = BrandRegistry()
    root = pathlib.Path(__file__).resolve().parents[1]
    for name in ("defense_demo.yaml", "seminar_demo.yaml"):
        spec = load_deck_spec(root / "examples" / name)
        assert audit_deck_spec(spec) == [], name
        out_pptx = tmp_path / f"{name}.pptx"
        DeckBuilder(reg).build(spec, out_pptx)
        rep = audit_pptx_file(out_pptx, brand_registry=reg, expected_spec=spec)
        assert rep.counts["high"] == 0 and rep.counts["medium"] == 0, (name, rep.findings)

    # 2. Failed COM PDF export preserves pre-existing PDF
    existing_pdf = tmp_path / "deck.pdf"
    existing_pdf.write_bytes(b"%PDF-PRIOR")
    fake_pptx = tmp_path / "deck.pptx"
    fake_pptx.write_bytes(b"pptx")

    monkeypatch.setattr(
        renderer.subprocess,
        "run",
        lambda *_a, **_kw: subprocess.CompletedProcess(args=[], returncode=1, stdout="", stderr="fail"),
    )
    try:
        renderer.export_pptx_to_pdf(fake_pptx, existing_pdf)
        raised = False
    except renderer.RenderError:
        raised = True
    assert raised
    assert existing_pdf.read_bytes() == b"%PDF-PRIOR"

    # 3. Successful --pdf CLI build publishes .pdf atomically
    ok_yaml = tmp_path / "ok.yaml"
    ok_yaml.write_text(
        textwrap.dedent(
            """\
            meta:
              title: "便携导出测试"
              theme: "seminar"
              presenter: "汇报人"
            sections: ["概述"]
            slides:
              - id: "s01"
                layout: "cover"
            """
        ),
        encoding="utf-8",
    )

    def _fake_export_pdf(_src, pdf_out, **_kw):
        pathlib.Path(pdf_out).write_bytes(b"%PDF-1.7-FAKE")
        return pathlib.Path(pdf_out)

    monkeypatch.setattr(cli, "export_pptx_to_pdf", _fake_export_pdf)
    out_dir = tmp_path / "cli_out"
    rc = cli.main(["build", str(ok_yaml), "-o", str(out_dir), "--pdf", "--no-script", "--fail-on", "medium"])
    assert rc == 0
    assert (out_dir / "ok.pdf").read_bytes() == b"%PDF-1.7-FAKE"


def test_pdf_export_rollback_font_fallback_and_qa_edge_guards(tmp_path: pathlib.Path, monkeypatch) -> None:
    import os
    import pytest
    from jlu_ppt import fonts

    # PDF target guard: reject source PPTX path and non-.pdf extension BEFORE launching COM
    src_pptx = tmp_path / "deck.pptx"
    src_pptx.write_bytes(b"ORIGINAL-EDITABLE-PPTX")
    com_called = False

    def _never_com(*_a, **_kw):
        nonlocal com_called
        com_called = True
        raise AssertionError("COM should never launch for invalid PDF target")

    monkeypatch.setattr(renderer.subprocess, "run", _never_com)
    with pytest.raises(renderer.RenderError, match=r"\.pdf"):
        renderer.export_pptx_to_pdf(src_pptx, src_pptx)
    with pytest.raises(renderer.RenderError, match=r"\.pdf"):
        renderer.render_pptx_to_pngs(src_pptx, tmp_path / "ren", pdf_out=src_pptx)
    with pytest.raises(renderer.RenderError, match=r"\.pdf"):
        renderer.export_pptx_to_pdf(src_pptx, tmp_path / "other.pptx")
    assert not com_called
    assert src_pptx.read_bytes() == b"ORIGINAL-EDITABLE-PPTX"

    # Staged PDF guard: reject bogus/non-PDF bytes and wrong page counts
    bad_pdf = tmp_path / "fake.pdf"
    bad_pdf.write_bytes(b"NOT-A-PDF-AT-ALL")
    with pytest.raises(renderer.RenderError, match="PDF 文件头"):
        renderer._verify_staged_pdf(bad_pdf)

    try:
        import pymupdf

        real_pdf = tmp_path / "one_page.pdf"
        doc = pymupdf.open()
        doc.new_page()
        doc.save(real_pdf)
        doc.close()
        renderer._verify_staged_pdf(real_pdf, expected_pages=1)
        with pytest.raises(renderer.RenderError, match="页数"):
            renderer._verify_staged_pdf(real_pdf, expected_pages=2)
    except ImportError:
        pass

    # Locked PDF rollback guard: locked existing PDF during build --pdf rolls back PPTX so no mixed versions remain
    out_dir = tmp_path / "locked_out"
    out_dir.mkdir()
    prior_pptx = out_dir / "locked.pptx"
    prior_pdf = out_dir / "locked.pdf"
    prior_pptx.write_bytes(b"OLD-PPTX-V1")
    prior_pdf.write_bytes(b"%PDF-OLD-V1")
    from jlu_ppt.inspect_diff import record_build_fingerprint
    record_build_fingerprint(prior_pptx)

    yaml_path = tmp_path / "locked.yaml"
    yaml_path.write_text(
        textwrap.dedent(
            """\
            meta:
              title: "回滚事务验证"
              theme: "seminar"
              presenter: "汇报人"
            sections: ["概述"]
            slides:
              - id: "s01"
                layout: "cover"
            """
        ),
        encoding="utf-8",
    )

    def _fake_pdf_stage(_src, pdf_out, **_kw):
        pathlib.Path(pdf_out).write_bytes(b"%PDF-NEW-V2")
        return pathlib.Path(pdf_out)

    monkeypatch.setattr(cli, "export_pptx_to_pdf", _fake_pdf_stage)
    orig_replace = os.replace

    def _fail_on_pdf_replace(src, dst):
        if pathlib.Path(dst).resolve() == prior_pdf.resolve():
            raise PermissionError("PDF is locked by viewer")
        return orig_replace(src, dst)

    monkeypatch.setattr(cli.os, "replace", _fail_on_pdf_replace)
    with pytest.raises(PermissionError):
        cli.main(["build", str(yaml_path), "-o", str(out_dir), "--pdf", "--no-script", "--fail-on", "medium"])

    assert prior_pptx.read_bytes() == b"OLD-PPTX-V1"
    assert prior_pdf.read_bytes() == b"%PDF-OLD-V1"
    assert not [p for p in out_dir.iterdir() if p.name.startswith((".tmp_", ".bak_"))]

    # SimHei fallback guard: keep SimHei when it is the only available CJK font
    class _FakeFont:
        def __init__(self, name: str):
            self.name = name
            self.fname = f"{name}.ttf"

    with monkeypatch.context() as mp:
        mp.setattr(fonts, "ensure_user_fonts_registered", lambda: None)
        mp.setattr(fonts.fm.fontManager, "ttflist", [_FakeFont("SimHei"), _FakeFont("DejaVu Sans")])
        assert fonts.resolve_available_family(fonts.MPL_BODY_FONT_FAMILY) == ["SimHei", "DejaVu Sans"]

    # QA edge checks: bar+zones, single-zone, ylabel_right, effective line collision,
    # blue-wrapped ==literal==, red title, and pure-red short paragraph
    edge_spec = DeckSpec(
        DeckMeta("门禁边界核验"),
        ["分析"],
        [
            SlideSpec(
                "e1",
                "zones_analysis",
                zone_palette="pressure",
                title="柱图不应通过压力套色",
                chart=ChartSpec(
                    kind="bar",
                    xlabel="方案",
                    ylabel="值",
                    x=["A", "B"],
                    zones=[{"x0": 0, "x1": 1, "level": "low"}, {"x0": 1, "x1": 2, "level": "high"}],
                    series=[{"label": "S", "y": [1, 2]}],
                ),
                zones=[ZoneItem("low", "低", "低"), ZoneItem("high", "高", "高")],
            ),
            SlideSpec(
                "e2",
                "prose_figure",
                title="==标红标题超长且含逗号，违规==",
                prose="正常段落含 **==蓝色内字面等号==** 且另有核心词 ==88%==。",
                chart=ChartSpec(
                    kind="line",
                    xlabel="时间 (h)",
                    ylabel="主指标",
                    x=[0, 1],
                    series=[
                        {"label": "A", "y": [1, 2]},  # defaults to ("-", "o")
                        {"label": "B", "y": [2, 3], "axis": "right", "linestyle": "-", "marker": "o"},
                    ],
                ),
            ),
            SlideSpec(
                "e3",
                "prose_figure",
                title="纯红短段",
                prose="==十个字的纯红短段文本==",
                figure_path="dummy.png",
            ),
        ],
    )
    findings = audit_deck_spec(edge_spec)
    assert any(f.slide == 1 and f.code == "unmatched_pressure_palette" for f in findings)
    assert any(f.slide == 2 and f.code == "chart_missing_axis_label" and "ylabel_right" in f.message for f in findings)
    assert any(f.slide == 2 and f.code == "chart_missing_dual_encoding" for f in findings)
    # Slide 2 title triggers overlong_red_emphasis, NOT the blue-wrapped literal ==...== in prose
    s2_red = [f for f in findings if f.slide == 2 and f.code == "overlong_red_emphasis"]
    assert len(s2_red) == 1 and "标红标题" in s2_red[0].message
    assert any(f.slide == 3 and f.code == "overlong_red_emphasis" for f in findings)

    # Compact roadmap label bounds: 16-char stage label on 8x4 roadmap stays strictly inside canvas bounds
    overflows: list[float] = []
    orig_savefig = matplotlib.figure.Figure.savefig

    def _spy_bounds(self, *args, **kwargs):
        self.canvas.draw()
        ren = self.canvas.get_renderer()
        w_px = self.get_figwidth() * self.dpi
        h_px = self.get_figheight() * self.dpi
        for txt in self.axes[0].texts:
            if not txt.get_text().strip():
                continue
            bb = txt.get_window_extent(renderer=ren)
            overflows.append(max(0.0, -bb.x0, bb.x1 - w_px, -bb.y0, bb.y1 - h_px))
        return orig_savefig(self, *args, **kwargs)

    monkeypatch.setattr(matplotlib.figure.Figure, "savefig", _spy_bounds)
    render_roadmap(
        [
            FrameworkLayer("大规模晶体图网络主动学习建模阶段", ["节点一", "节点二"], methods=["对称性感知等变图神经网络求解算法"]),
            FrameworkLayer("双通道候选筛选与相图凸包验证阶段", ["节点三", "节点四"], methods=["控制变量仿真分析法"]),
        ],
        tmp_path / "long_stage_rm.png",
        figsize=(8.0, 4.0),
    )
    assert overflows and max(overflows) == 0.0


def test_v4_deai_captions_and_monochrome_schematic_guards(tmp_path: pathlib.Path, monkeypatch) -> None:
    from matplotlib.colors import to_hex

    # 1. Gate 1 rejects AI self-narrating captions and overly long captions, while passing crisp academic captions
    bad_cap_spec = DeckSpec(
        DeckMeta("图注去 AI 门禁测试"),
        ["分析"],
        [
            SlideSpec(
                "c1",
                "dual_figure",
                title="AI 图注拦截",
                figure_path="a.png",
                figure_caption="图 1  原始相图结构（原文 Fig. 2）",
                figure_path_right="b.png",
                figure_caption_right="图 4(b)  严格凹势面唯一极值点直觉示意（据原文命题 3 自绘）",
            ),
            SlideSpec(
                "c2",
                "prose_table",
                title="长表题与精确值绘制拦截",
                figure_caption="图 8  误差对比（据原文 Fig. 7 精确值绘制）",
                table=TableSpec(
                    headers=["项", "值"],
                    rows=[["A", "1"]],
                    caption="表 1  这是一段非常冗长而且像摘要一样超过二十六字上限的学术表格标题说明",
                ),
            ),
        ],
    )
    findings = audit_deck_spec(bad_cap_spec)
    assert any(f.slide == 1 and f.code == "ai_caption_style" and "原文" in f.message for f in findings)
    assert any(f.slide == 1 and f.code == "ai_caption_style" and "自绘" in f.message for f in findings)
    assert any(f.slide == 1 and f.code == "ai_caption_style" and "直觉示意" in f.message for f in findings)
    assert any(f.slide == 1 and f.code == "caption_too_long" for f in findings)
    assert any(f.slide == 2 and f.code == "ai_caption_style" and "精确值" in f.message for f in findings)
    assert any(f.slide == 2 and f.code == "caption_too_long" for f in findings)

    good_cap_spec = DeckSpec(
        DeckMeta("规范图注通过"),
        ["分析"],
        [
            SlideSpec(
                "ok1",
                "prose_figure",
                title="规范图注",
                figure_path="a.png",
                figure_caption="图 4(b)  严格凹势面与唯一稳态极值",
            ),
            SlideSpec(
                "ok2",
                "prose_figure",
                title="跨词自绘不误判",
                figure_path="b.png",
                figure_caption="图 1  来自绘图任务的晶体能带偏差",
            ),
            SlideSpec(
                "ok3",
                "prose_figure",
                title="数据来自绘图不误判",
                figure_path="c.png",
                figure_caption="图 1  数据来自绘图任务的晶体能带偏差",
            ),
        ],
    )
    assert not [f for f in audit_deck_spec(good_cap_spec) if f.code in ("ai_caption_style", "caption_too_long")]

    # Unparenthesized "，原文 Fig. 2", "（自绘图）", and supplementary "（原文 Fig. S2）" are all caught
    extra_bad_cap_spec = DeckSpec(
        DeckMeta("边界禁用图注拦截"),
        ["分析"],
        [
            SlideSpec(
                "b1",
                "prose_figure",
                title="无括号原文图注",
                figure_path="a.png",
                figure_caption="图 1 晶体能带偏差，原文 Fig. 2",
            ),
            SlideSpec(
                "b2",
                "prose_figure",
                title="自绘图拦截",
                figure_path="b.png",
                figure_caption="图 1 晶体相图拓扑（自绘图）",
            ),
            SlideSpec(
                "b3",
                "prose_figure",
                title="补充图编号拦截",
                figure_path="c.png",
                figure_caption="图 1 晶体相图拓扑（原文 Fig. S2）",
            ),
        ],
    )
    extra_findings = audit_deck_spec(extra_bad_cap_spec)
    assert any(f.slide == 1 and f.code == "ai_caption_style" for f in extra_findings)
    assert any(f.slide == 2 and f.code == "ai_caption_style" for f in extra_findings)
    assert any(f.slide == 3 and f.code == "ai_caption_style" for f in extra_findings)

    # 2. Redesigned potential_peak uses stacked \frac math, zero cartoon boxes, and zero clashing green/pink colors
    #    Also verify compact sizes (5x3 logit_sensitivity, 6x3 potential_peak) have zero clipping or peak text overlap
    captured: dict[str, object] = {}
    orig_savefig = matplotlib.figure.Figure.savefig

    def _inspect_fig(self, fname, *args, **kwargs):
        self.canvas.draw()
        ren = self.canvas.get_renderer()
        w_px = self.get_figwidth() * self.dpi
        h_px = self.get_figheight() * self.dpi
        ax = self.axes[0]
        name = pathlib.Path(fname).stem
        text_strs = [t.get_text() for t in ax.texts]
        text_bboxes = [t.get_bbox_patch() for t in ax.texts if t.get_bbox_patch() is not None]
        text_extents = {t.get_text(): t.get_window_extent(renderer=ren) for t in ax.texts if t.get_text().strip()}
        max_clip = max(
            (max(0.0, -bb.x0, bb.x1 - w_px, -bb.y0, bb.y1 - h_px) for bb in text_extents.values()),
            default=0.0,
        )
        patch_colors = set()
        for p in ax.patches:
            for getter in (getattr(p, "get_facecolor", None), getattr(p, "get_edgecolor", None)):
                if getter is not None:
                    try:
                        c = getter()
                        if c is not None and len(c) >= 3:
                            patch_colors.add(to_hex(c).upper())
                    except Exception:
                        pass
        captured[name] = {
            "texts": text_strs,
            "bboxes": text_bboxes,
            "colors": patch_colors,
            "extents": text_extents,
            "max_clip": max_clip,
        }
        return orig_savefig(self, fname, *args, **kwargs)

    monkeypatch.setattr(matplotlib.figure.Figure, "savefig", _inspect_fig)

    render_diagram(DiagramSpec("function_intuition", config={"preset": "potential_peak"}), tmp_path / "pot.png")
    pot = captured["pot"]
    assert any(r"\frac{\partial \Phi}{\partial x}" in s for s in pot["texts"])
    assert any(r"\frac{\partial \Phi}{\partial y}" in s for s in pot["texts"])
    assert pot["bboxes"] == []  # zero floating rounded callout boxes
    assert "#009E73" not in pot["colors"] and "#FFF9F9" not in pot["colors"]

    # Compact 6x3 potential_peak: peak title and peak formula must not vertically overlap
    render_diagram(
        DiagramSpec("function_intuition", figsize=[6.0, 3.0], config={"preset": "potential_peak"}),
        tmp_path / "pot_compact.png",
    )
    pc = captured["pot_compact"]
    assert pc["max_clip"] == 0.0
    bb_title = pc["extents"]["唯一全局稳态极值点"]
    bb_eq = next(bb for txt, bb in pc["extents"].items() if r"\arg\max" in txt)
    assert bb_title.y0 >= bb_eq.y1

    # Compact 5x3 logit_sensitivity: callout text must not clip right edge
    render_diagram(
        DiagramSpec("function_intuition", figsize=[5.0, 3.0], config={"preset": "logit_sensitivity"}),
        tmp_path / "logit_compact.png",
    )
    assert captured["logit_compact"]["max_clip"] == 0.0

    render_diagram(
        DiagramSpec(
            "dual_loop",
            config={
                "left_title": "结构通道",
                "left_items": ["GNN"],
                "right_title": "成分通道",
                "right_items": ["DFT"],
            },
        ),
        tmp_path / "dl.png",
    )
    dl = captured["dl"]
    assert "#C00000" not in dl["colors"] and "#FDF8F6" not in dl["colors"]


def test_v5_chapter_transition_slides_and_missing_transition_gate(tmp_path: pathlib.Path) -> None:
    from jlu_ppt.script_gen import render_script_markdown

    # 1. Missing transition between chapter 1 and chapter 2 is caught by Gate 1
    no_trans = DeckSpec(
        DeckMeta("缺少章节过渡测试", theme="seminar"),
        ["研究背景", "核心模型"],
        [
            SlideSpec("s1", "prose_figure", title="背景页", section_index=0, figure_path="a.png"),
            SlideSpec("s2", "prose_figure", title="模型页", section_index=1, figure_path="b.png"),
        ],
    )
    findings = audit_deck_spec(no_trans)
    assert any(f.slide == 2 and f.code == "missing_chapter_transition" and f.severity == "medium" for f in findings)

    # 2. Generic full TOC (section_index=None) between chapters still triggers missing_chapter_transition
    generic_mid_toc = DeckSpec(
        DeckMeta("通用目录冒充章过渡", theme="seminar"),
        ["研究背景", "核心模型"],
        [
            SlideSpec("s1", "prose_figure", title="背景页", section_index=0, figure_path="a.png"),
            SlideSpec("t_bad", "toc", section_index=None),
            SlideSpec("s2", "prose_figure", title="模型页", section_index=1, figure_path="b.png"),
        ],
    )
    assert any(f.slide == 3 and f.code == "missing_chapter_transition" for f in audit_deck_spec(generic_mid_toc))

    # 2b. Out-of-range section_index on a TOC does not satisfy transition for valid next chapter
    bad_idx_toc = DeckSpec(
        DeckMeta("越界索引过渡", theme="seminar"),
        ["研究背景", "核心模型"],
        [
            SlideSpec("s1", "prose_figure", title="背景页", section_index=0, figure_path="a.png"),
            SlideSpec("t_oor", "toc", section_index=9),
            SlideSpec("s2", "prose_figure", title="模型页", section_index=1, figure_path="b.png"),
        ],
    )
    assert any(f.slide == 3 and f.code == "missing_chapter_transition" for f in audit_deck_spec(bad_idx_toc))

    # 2c. Overwritten transition (toc ch2 -> toc ch3 -> body ch2) and intervening unindexed slide must both fail
    overwritten_toc = DeckSpec(
        DeckMeta("被覆盖过渡页检测", theme="seminar"),
        ["一", "二", "三"],
        [
            SlideSpec("s1", "prose_table", title="第一章", section_index=0, table=TableSpec(["项"], [["A"]])),
            SlideSpec("t2", "toc", section_index=1),
            SlideSpec("t3", "toc", section_index=2),
            SlideSpec("s2", "prose_table", title="第二章", section_index=1, table=TableSpec(["项"], [["B"]])),
        ],
    )
    assert any(f.slide == 4 and f.code == "missing_chapter_transition" for f in audit_deck_spec(overwritten_toc))

    intervening_unindexed = DeckSpec(
        DeckMeta("插队无索引页检测", theme="seminar"),
        ["一", "二"],
        [
            SlideSpec("s1", "prose_table", title="第一章", section_index=0, table=TableSpec(["项"], [["A"]])),
            SlideSpec("t2", "toc", section_index=1),
            SlideSpec("u1", "prose_table", title="插页", section_index=None, table=TableSpec(["项"], [["U"]])),
            SlideSpec("s2", "prose_table", title="第二章", section_index=1, table=TableSpec(["项"], [["B"]])),
        ],
    )
    assert any(f.slide == 4 and f.code == "missing_chapter_transition" for f in audit_deck_spec(intervening_unindexed))

    # 2d. Overlong TOC lead-in prose is blocked at medium severity (prevents left blue panel overflow)
    long_toc_prose = DeckSpec(
        DeckMeta("过长导语拦截", theme="defense"),
        ["研究背景"],
        [
            SlideSpec("t1", "toc", section_index=0, prose="这是一段非常冗长的章节过渡页导语文本" * 4),
            SlideSpec("s1", "prose_table", title="背景页", section_index=0, table=TableSpec(["项"], [["A"]])),
        ],
    )
    assert any(f.slide == 1 and f.code == "toc_prose_too_long" and f.severity == "medium" for f in audit_deck_spec(long_toc_prose))

    # 3. Dedicated chapter transition preserves _{sub}/^{sup} and overrides red/blue emphasis on dark blue in both themes
    from jlu_ppt.ooxml import A_NS

    reg = BrandRegistry()
    for theme_name in ("seminar", "defense"):
        with_trans = DeckSpec(
            DeckMeta("规范章间过渡测试", theme=theme_name),
            ["研究背景", "**核心模型** E_{i}^{hull}", "极长章节标题用于验证自动缩号边界表现"],
            [
                SlideSpec("t_all", "toc", section_index=None),
                SlideSpec("s1", "prose_table", title="背景对比", section_index=0, table=TableSpec(["项", "值"], [["A", "1"]])),
                SlideSpec("t_ch2", "toc", section_index=1, prose="对比 **E_{i}^{hull}** 与 E_{ihull} 稳定性演化。"),
                SlideSpec("s2", "prose_table", title="模型对比", section_index=1, table=TableSpec(["项", "值"], [["B", "2"]])),
                SlideSpec(
                    "t_ch3",
                    "toc",
                    section_index=2,
                    prose="在五十余字长度边界内系统汇总多轮主动学习结果、误差缩放分析以及面向新晶体发现的探索启示。",
                ),
                SlideSpec("s3", "prose_table", title="仿真对比", section_index=2, table=TableSpec(["项", "值"], [["C", "3"]])),
            ],
        )
        assert audit_deck_spec(with_trans) == [], (theme_name, audit_deck_spec(with_trans))
        out = tmp_path / f"trans_{theme_name}.pptx"
        DeckBuilder(reg).build(with_trans, out)
        rep = audit_pptx_file(out, brand_registry=reg, expected_spec=with_trans)
        assert rep.counts["high"] == 0 and rep.counts["medium"] == 0, (theme_name, rep.findings)

        prs = Presentation(str(out))
        all_toc_text = "\n".join(s.text_frame.text for s in prs.slides[0].shapes if s.has_text_frame)
        assert ("汇报目录" in all_toc_text) or ("目录" in all_toc_text)
        ch2_shapes = [s for s in prs.slides[2].shapes if s.has_text_frame]
        lead_shape = next(s for s in ch2_shapes if "PART 02" in s.text_frame.text)
        lead_xml = lead_shape._element.xml
        assert 'val="C00000"' not in lead_xml and 'val="144399"' not in lead_xml

        # Inspect runs inside the dark-blue left panel: **E_{i}^{hull}** keeps sub/sup baselines distinct from E_{ihull}
        runs_info = []
        for r in lead_shape._element.iter(f"{{{A_NS}}}r"):
            t = r.findtext(f"{{{A_NS}}}t") or ""
            rpr = r.find(f"{{{A_NS}}}rPr")
            bl = rpr.get("baseline") if rpr is not None else None
            clr_el = rpr.find(f"{{{A_NS}}}solidFill/{{{A_NS}}}srgbClr") if rpr is not None else None
            clr = clr_el.get("val") if clr_el is not None else None
            runs_info.append((t, bl, clr))
        assert ("核心模型", None, "FFFFFF") in runs_info, runs_info
        assert ("i", "-25000", "FFFFFF") in runs_info, runs_info
        assert ("hull", "30000", "FFFFFF") in runs_info, runs_info
        assert ("ihull", "-25000", "E2ECF9") in runs_info, runs_info

        md = render_script_markdown(with_trans)
        assert "章节过渡 — 02 核心模型 E_{i}^{hull}" in md
        assert "章节过渡 — 03 极长章节标题用于验证自动缩号边界表现" in md

    # 4. Full 8-chapter decks (max supported by schema) pass strict Gate 1 + Gate 2 (--fail-on medium) in both themes
    eight_sections = [f"第{i}章核心研究" for i in range(1, 9)]
    for theme_name in ("defense", "seminar"):
        slides_8: list[SlideSpec] = [SlideSpec("c0", "cover")]
        for idx in range(8):
            slides_8.append(SlideSpec(f"t{idx}", "toc", section_index=idx, prose=f"进入第 {idx + 1} 章核心内容。"))
            slides_8.append(
                SlideSpec(
                    f"b{idx}",
                    "prose_table",
                    title=f"第{idx + 1}章验证结果",
                    section_index=idx,
                    table=TableSpec(["指标", "数值"], [["测试", str(idx + 1)]]),
                )
            )
        spec_8 = DeckSpec(DeckMeta("八章严格构建测试", theme=theme_name), eight_sections, slides_8)
        assert spec_8.validate() == []
        assert audit_deck_spec(spec_8) == [], (theme_name, audit_deck_spec(spec_8))
        out_8 = tmp_path / f"eight_ch_{theme_name}.pptx"
        DeckBuilder(reg).build(spec_8, out_8)
        rep_8 = audit_pptx_file(out_8, brand_registry=reg, expected_spec=spec_8)
        assert rep_8.counts["high"] == 0 and rep_8.counts["medium"] == 0, (theme_name, rep_8.findings)
