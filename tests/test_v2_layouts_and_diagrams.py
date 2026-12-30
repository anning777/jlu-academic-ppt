"""Guard tests for v2 content-driven layouts, self-drawn diagrams, footer alignment, and aspect QA."""

from __future__ import annotations

import pathlib

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches

from jlu_ppt.brand import BrandRegistry
from jlu_ppt.builder import DeckBuilder
from jlu_ppt.diagrams import render_diagram, render_roadmap
from jlu_ppt.qa import audit_pptx_file
from jlu_ppt.schema import DeckMeta, DeckSpec, DiagramSpec, FrameworkLayer, SlideSpec, TableSpec
from jlu_ppt.tokens import JLU_BLUE, SLIDE_HEIGHT_IN, SLIDE_WIDTH_IN


def _make_wide_banner(path: pathlib.Path) -> pathlib.Path:
    Image.new("RGB", (1700, 500), (20, 67, 153)).save(path)
    return path


def test_all_four_academic_diagram_kinds_render_cleanly(tmp_path: pathlib.Path) -> None:
    layers = [
        FrameworkLayer("问题提出", ["研究背景", "研究意义", "研究内容"], methods=["文献研究法"]),
        FrameworkLayer(
            "模型构建",
            ["对称替换", "图网络预测", "凸包验证"],
            parent="大规模材料发现主动学习模型",
            methods=["图神经网络", "第一性原理"],
            highlight=True,
        ),
    ]
    rm = render_roadmap(layers, tmp_path / "rm.png")
    assert rm.is_file() and rm.stat().st_size > 20_000

    loop = render_diagram(
        DiagramSpec(
            "dual_loop",
            config={
                "left_title": "结构生成通道",
                "left_items": ["对称性元素替换"],
                "right_title": "成分探索通道",
                "right_items": ["随机化学式搜索"],
                "top_arrow_label": "候选晶体结构 x",
                "bottom_arrow_label": "DFT 弛豫能量 E",
                "center_badge": "统一集成初筛器",
                "convergence_label": "收敛判据 ‖ΔE‖ ≤ ε",
            },
        ),
        tmp_path / "loop.png",
    )
    assert loop.is_file() and loop.stat().st_size > 20_000

    for preset in ("logit_sensitivity", "potential_peak"):
        fn = render_diagram(DiagramSpec("function_intuition", config={"preset": preset}), tmp_path / f"{preset}.png")
        assert fn.is_file() and fn.stat().st_size > 20_000

    bf = render_diagram(
        DiagramSpec(
            "block_flow",
            config={
                "blocks": [
                    {"title": "候选生成", "items": ["对称替换", "晶格去重"]},
                    {"title": "主动筛选", "items": ["集成预测", "DFT 弛豫"], "highlight": True},
                ],
                "feedback_label": "状态反馈闭环",
            },
        ),
        tmp_path / "bf.png",
    )
    assert bf.is_file() and bf.stat().st_size > 20_000


def test_seminar_footer_blue_white_nav_and_centered_full_college_wordmark(tmp_path: pathlib.Path) -> None:
    reg = BrandRegistry()
    banner = _make_wide_banner(tmp_path / "wide.png")
    spec = DeckSpec(
        DeckMeta("页脚与新版式校验", theme="seminar", show_college_brand=True),
        ["研究背景", "核心模型", "分布式求解", "仿真启示"],
        [
            SlideSpec(
                "s1",
                "top_bottom",
                title="宽图上下分栏页",
                section_index=1,
                figure_path=str(banner),
                figure_caption="图 1 宽横幅示意图",
                prose="宽图使用上下分栏，避免半栏挤压，==θ = 1== 时趋向最优。",
                equations=[r"P_{rw} = \frac{\exp(-\theta c_{rw})}{\sum_j \exp(-\theta c_{jw})}"],
            ),
            SlideSpec(
                "s2",
                "hero_figure",
                title="整幅大图页",
                section_index=2,
                prose="大拓扑整幅展示，确保节点编号清晰可读。",
                diagram=DiagramSpec("function_intuition", config={"preset": "potential_peak"}),
                figure_caption="图 2 势函数唯一均衡",
            ),
            SlideSpec(
                "s3",
                "dual_figure",
                title="双大图并列页",
                section_index=3,
                prose="双图并列对比，提升信息密度。",
                diagram=DiagramSpec("function_intuition", config={"preset": "logit_sensitivity"}),
                figure_caption="图 3(a) 感知灵敏度",
                diagram_right=DiagramSpec("function_intuition", config={"preset": "potential_peak"}),
                figure_caption_right="图 3(b) 严格凹势面极值",
                equations=[r"\Phi = -F_1 - F_2"],
            ),
            SlideSpec(
                "s4",
                "prose_figure",
                title="自适应对比卡片页",
                section_index=3,
                prose="图密字简时配合对比卡片消除左侧空洞。",
                takeaways=[
                    {"label": "低斜率 (β = 0.05)", "body": "响应分布趋于平缓"},
                    {"label": "高斜率 (β = 1.0)", "body": "响应收敛至阈值两侧"},
                ],
                diagram=DiagramSpec("function_intuition", config={"preset": "logit_sensitivity"}),
                figure_caption="图 4 灵敏度曲线",
            ),
            SlideSpec(
                "s5",
                "top_bottom",
                title="机制图配三线表",
                section_index=2,
                diagram=DiagramSpec(
                    "dual_loop",
                    config={
                        "left_title": "结构通道",
                        "left_items": ["GNN"],
                        "right_title": "成分通道",
                        "right_items": ["DFT"],
                    },
                ),
                table=TableSpec(["方法", "特征"], [["GNoME", "闭环"]], highlight_rows=[0]),
            ),
        ],
    )
    out_pptx = tmp_path / "v2.pptx"
    DeckBuilder(reg).build(spec, out_pptx)

    report = audit_pptx_file(out_pptx, brand_registry=reg, expected_spec=spec)
    assert report.counts["high"] == 0, report.findings
    assert report.counts["medium"] == 0, report.findings

    prs = Presentation(str(out_pptx))
    slide0 = prs.slides[0]
    layout_shapes = list(slide0.slide_layout.shapes)
    # 0. Static chrome MUST live on SlideLayout (not duplicated onto slide0.shapes)
    assert not any(
        shp.has_text_frame and "02 核心模型" in shp.text_frame.text for shp in slide0.shapes
    )
    # 1. Active section ("02 核心模型") on SlideLayout must have official JLU blue fill + bold white text
    active_tabs = [
        shp
        for shp in layout_shapes
        if shp.has_text_frame and "02 核心模型" in shp.text_frame.text
    ]
    assert len(active_tabs) == 1
    assert str(active_tabs[0].fill.fore_color.rgb) == JLU_BLUE.lstrip("#")
    assert str(active_tabs[0].text_frame.paragraphs[0].runs[0].font.color.rgb) == "FFFFFF"

    # 2. Footer on SlideLayout must use transparent image wordmark (not plain text college name),
    #    centered between college_emblem and native slidenum page box
    footer_texts = [
        shp.text_frame.text.strip()
        for shp in layout_shapes
        if shp.has_text_frame and shp.top >= Inches(6.85)
    ]
    assert "XX 学院" not in " ".join(footer_texts)

    footer_pics = sorted(
        [shp for shp in layout_shapes if shp.shape_type == MSO_SHAPE_TYPE.PICTURE and shp.top >= Inches(6.85)],
        key=lambda s: s.left,
    )
    assert len(footer_pics) == 2  # college_emblem + college_wordmark
    emblem, wordmark = footer_pics
    page_box = next(
        shp for shp in layout_shapes if shp.has_text_frame and 'type="slidenum"' in shp._element.xml
    )
    gap_left = wordmark.left - (emblem.left + emblem.width)
    gap_right = page_box.left - (wordmark.left + wordmark.width)
    assert abs(gap_left - gap_right) < Inches(0.06)


def test_qa_flags_wide_banner_squeezed_into_narrow_side_column(tmp_path: pathlib.Path) -> None:
    banner = _make_wide_banner(tmp_path / "wide_banner.png")
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_WIDTH_IN)
    prs.slide_height = Inches(SLIDE_HEIGHT_IN)
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    # Squeeze 3.4:1 wide banner into a narrow 5.5 in right column -> height = 1.62 in (< 2.15 in)
    slide.shapes.add_picture(str(banner), Inches(7.0), Inches(2.5), width=Inches(5.5), height=Inches(1.62))
    out = tmp_path / "squeezed.pptx"
    prs.save(out)

    report = audit_pptx_file(out)
    assert any(f.code == "figure_aspect_layout_mismatch" and f.severity == "medium" for f in report.findings)


def test_v2_review_guardrails_dual_block_flow_notes_limits_and_compact_roadmap(tmp_path: pathlib.Path) -> None:
    import pytest
    from jlu_ppt.schema import ChartSpec

    reg = BrandRegistry()
    # 1. dual_figure with two default block_flow diagrams + top_bottom with table note pass Gate 2 cleanly
    bf = DiagramSpec(
        "block_flow",
        config={"blocks": [{"title": "阶段一", "items": ["步骤 A"]}, {"title": "阶段二", "items": ["步骤 B"]}]},
    )
    ok_spec = DeckSpec(
        DeckMeta("双图与表注门禁检验", theme="seminar"),
        ["一", "二"],
        [
            SlideSpec(
                "d1",
                "dual_figure",
                title="双流程对比",
                section_index=0,
                diagram=bf,
                diagram_right=bf,
            ),
            SlideSpec(
                "t1",
                "top_bottom",
                title="机制图配表注",
                section_index=1,
                diagram=bf,
                table=TableSpec(["项", "值"], [["A", "1"]], note="注：表注字号应满足正文 11pt 下限。"),
            ),
        ],
    )
    assert ok_spec.validate() == []
    out_ok = tmp_path / "ok_v2.pptx"
    DeckBuilder(reg).build(ok_spec, out_ok)
    rep = audit_pptx_file(out_ok, brand_registry=reg, expected_spec=ok_spec)
    assert rep.findings == []

    # 2. Compact roadmap figsize=(8, 4) renders cleanly with methods inside canvas; >6 stages rejected
    layers = [
        FrameworkLayer("阶段一", ["A", "B"], methods=["方法一"]),
        FrameworkLayer("阶段二", ["C", "D"], parent="核心建模", methods=["方法二", "方法三"]),
    ]
    compact_rm = render_roadmap(layers, tmp_path / "compact_rm.png", figsize=(8.0, 4.0), spine_header="技术路线")
    assert compact_rm.is_file() and compact_rm.stat().st_size > 10_000

    with pytest.raises(ValueError, match="最多支持 6 个阶段"):
        render_roadmap([FrameworkLayer(f"阶段{i}", ["A"]) for i in range(7)], tmp_path / "too_many.png")

    # 3. Schema rejects excessive sections, takeaways, incompatible field combos, and bad dpi/blocks
    bad_spec = DeckSpec(
        DeckMeta("非法组合校验", theme="seminar"),
        [f"第{i}章" for i in range(10)],
        [
            SlideSpec(
                "p1",
                "prose_figure",
                title="互斥字段",
                prose="文",
                bullets=["要点"],
                takeaways=[{"label": "卡", "body": "内容"}] * 6,
                diagram=DiagramSpec("block_flow", config={"blocks": ["not-a-dict"]}, dpi=0),
            ),
            SlideSpec(
                "tb1",
                "top_bottom",
                title="底栏冲突",
                diagram=bf,
                table=TableSpec(["A"], [["1"]]),
                equations=["x = 1"],
                takeaways=[{"label": "卡", "body": "内容"}] * 5,
            ),
            SlideSpec(
                "c1",
                "prose_figure",
                title="坏图DPI",
                chart=ChartSpec("bar", x=["A"], series=[{"y": [1]}], dpi=0),
            ),
        ],
    )
    errs = bad_spec.validate()
    joined = "\n".join(errs)
    assert "at most 8 chapters" in joined
    assert "at most 5 takeaways" in joined
    assert "cannot combine 'takeaways'" in joined
    assert "diagram.dpi must be positive" in joined
    assert "block_flow entry must be a mapping" in joined
    assert "at most one bottom mode" in joined
    assert "at most 4 takeaways" in joined
    assert "chart.dpi must be positive" in joined

    # 4. Gate 2 hard-blocks non-positive shape dimensions in PPTX
    neg_prs = Presentation()
    neg_prs.slide_width = Inches(SLIDE_WIDTH_IN)
    neg_prs.slide_height = Inches(SLIDE_HEIGHT_IN)
    nslide = neg_prs.slides.add_slide(neg_prs.slide_layouts[6])
    nslide.shapes.add_textbox(Inches(1), Inches(1), Inches(-0.5), Inches(1))
    neg_path = tmp_path / "neg_shape.pptx"
    neg_prs.save(neg_path)
    neg_rep = audit_pptx_file(neg_path)
    assert any(f.code == "non_positive_shape_size" and f.severity == "high" for f in neg_rep.findings)
