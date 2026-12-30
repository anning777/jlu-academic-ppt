"""Exercise both gates against content and saved PowerPoint packages."""

import pytest
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

from jlu_ppt.brand import BrandRegistry
from jlu_ppt.ooxml import A_NS, A14_NS, add_omml_equation, add_rich_paragraph
from jlu_ppt.qa import audit_deck_spec, audit_pptx_file
from jlu_ppt.schema import DeckMeta, DeckSpec, SlideSpec, TableSpec, ZoneItem
from jlu_ppt.tokens import SLIDE_WIDTH_IN, SLIDE_HEIGHT_IN


def spec(*slides):
    return DeckSpec(DeckMeta("实验结果"), [], list(slides))


def test_content_gate():
    slides = [SlideSpec(str(i), "theory_result") for i in range(4)]
    slides[0].bullets = ["**数据来源**：观测", "模型设置:对照", "参数估计：拟合", "附录"]
    slides[0].title = "**" + "甲"*27 + "**"
    slides[0].prose = "乙"*260
    slides[1].speaker_notes = "值得**注意**的是"
    slides[2].table = TableSpec(["数据"], [["赋能"]])
    slides[3].zones = [ZoneItem("low", "一区", "具有重要意义")]
    result = audit_deck_spec(spec(*slides))
    assert all(f.severity == "medium" for f in result)
    assert sorted((f.slide, f.code) for f in result) == [
        (1, "ai_parallel_bullets"), (1, "text_budget_exceeded"), (1, "title_too_long"),
        (2, "ai_template_phrase"), (3, "ai_template_phrase"), (3, "repeated_layout_streak"),
        (4, "ai_template_phrase")]


def test_content_thresholds():
    deck = spec(SlideSpec("c", "cover", title="甲"*40),
                SlideSpec("a", "framework", title="**"+"甲"*26+"**", prose="乙"*260),
                SlideSpec("b", "framework", bullets=["第一：甲", "第二：乙", "丙"]),
                SlideSpec("t", "toc"), SlideSpec("d", "framework"),
                SlideSpec("e", "closing", title="乙"*40))
    assert not audit_deck_spec(deck)


@pytest.fixture
def deck():
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_WIDTH_IN)
    prs.slide_height = Inches(SLIDE_HEIGHT_IN)
    prs.slides.add_slide(prs.slide_layouts[6])
    return prs


def textbox(deck, x=1, y=2, w=3, h=1):
    return deck.slides[0].shapes.add_textbox(*map(Inches, (x, y, w, h)))


def audit(deck, tmp_path, **kwargs):
    path = tmp_path / "test.pptx"
    deck.save(path)
    return audit_pptx_file(path, **kwargs)


def test_bad_deck(deck, tmp_path):
    run = textbox(deck).text_frame.paragraphs[0].add_run()
    run.text = "中文"
    run.font.color.rgb = RGBColor.from_string("FFFF00")
    add_rich_paragraph(textbox(deck, 2).text_frame, "总的**来说**", font_size_pt=14, first_paragraph=True)
    textbox(deck, -0.1, 4).text = "outside"
    reg = BrandRegistry()
    deck.slides[0].shapes.add_picture(str(reg.get("emblem_blue").path),
                                     Inches(7), Inches(2), Inches(2), Inches(1))
    report = audit(deck, tmp_path, brand_registry=reg,
                   expected_spec=spec(SlideSpec("a", "theory_result", equations=["x"])))
    assert report.counts == {"high": 6, "medium": 1, "low": 0}
    assert {f.code for f in report.findings} == {
        "missing_ea_font", "banned_garish_color", "shape_overlap", "shape_out_of_bounds",
        "brand_aspect_distorted", "missing_omml_equations", "ai_template_phrase"}
    assert not report.passed() and report.passed("none")
    assert report.to_dict()["finding_counts"] == report.counts
    md = report.to_markdown()
    assert all(s in md for s in ("页数", "媒体数", "原生公式数", "高风险", "中风险", "missing_ea_font"))


def test_valid_deck(deck, tmp_path):
    reg = BrandRegistry()
    shapes = deck.slides[0].shapes
    shapes.add_picture(str(reg.get("emblem_blue").path), Inches(0.1), Inches(0.1), Inches(0.6))
    shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1), Inches(2), Inches(6), Inches(4))
    tab = textbox(deck, 1.2, 1.8, 2, 0.4)
    tab.name = "box_tab"
    add_rich_paragraph(tab.text_frame, "理论依据", font_size_pt=14, first_paragraph=True)
    p = textbox(deck, 1.2, 2.5).text_frame.paragraphs[0]
    p.font.size = Pt(11)
    etree.SubElement(p._p.pPr.defRPr, f"{{{A_NS}}}ea", typeface="Noto Sans SC")
    p.add_run().text = "使用段落默认字体"
    add_omml_equation(textbox(deck, 1.2, 4).text_frame, r"\frac{a}{b}", first_paragraph=True)
    report = audit(deck, tmp_path, brand_registry=reg,
                   expected_spec=spec(SlideSpec("a", "theory_result", equations=[r"\frac{a}{b}"])))
    assert report.findings == []
    assert report.passed("low")
    assert (report.slide_count, report.media_count, report.omml_count) == (1, 1, 1)


@pytest.mark.parametrize("size,y,baseline,level", [
    (8, 2, 0, "high"), (9, 2, 0, "medium"), (10.5, 2, 0, "medium"),
    (11, 2, 0, None), (8, 0.5, 0, None), (8, 6.7, 0, None), (8, 3, -20000, None)])
def test_type_thresholds(deck, tmp_path, size, y, baseline, level):
    p = add_rich_paragraph(textbox(deck, y=y, h=0.5).text_frame, "正文", font_size_pt=size)
    p.runs[0]._r.rPr.set("baseline", str(baseline))
    result = audit(deck, tmp_path)
    assert [(f.code, f.severity) for f in result.findings] == ([("font_too_small", level)] if level else [])


def test_empty_math_overflow_and_brand_failure(deck, tmp_path, monkeypatch):
    reg = BrandRegistry()
    monkeypatch.setattr(reg, "verify_all", lambda: ["校徽校验失败"])
    add_rich_paragraph(textbox(deck, w=1, h=0.2).text_frame, "测"*30, font_size_pt=16)
    etree.SubElement(textbox(deck, y=4).text_frame.paragraphs[0]._p, f"{{{A14_NS}}}m")
    report = audit(deck, tmp_path, brand_registry=reg)
    assert report.omml_count == 0
    assert {(f.severity, f.code) for f in report.findings} == {
        ("high", "empty_omml"), ("medium", "likely_text_overflow"), ("high", "brand_tampered")}


def test_geometry_thresholds_and_background(deck, tmp_path):
    reg = BrandRegistry()
    shapes = deck.slides[0].shapes
    bg = shapes.add_picture(str(reg.get("emblem_blue").path), 0, 0, deck.slide_width, deck.slide_height)
    bg.name = "bg_slide_backdrop"
    box = textbox(deck, w=2)
    box.left = -Pt(1)
    box.text = "A"
    other = textbox(deck, w=2)
    other.left = box.left + round(box.width*0.85)
    other.text = "B"
    assert not audit(deck, tmp_path).findings
    box.left -= 1
    other.left -= 2
    assert {f.code for f in audit(deck, tmp_path).findings} == {"shape_overlap", "shape_out_of_bounds"}


def test_group_transform(deck, tmp_path):
    shapes = deck.slides[0].shapes
    group = shapes.add_group_shape()
    group.shapes.add_textbox(0, 0, Inches(2), Inches(1)).text = "inside"
    group.left = Inches(3)
    group.top = Inches(2)
    group.width = Inches(4)
    textbox(deck, x=6).text = "outside"
    assert [f.code for f in audit(deck, tmp_path).findings] == ["shape_overlap"]


def test_brand_tolerance_per_use(deck, tmp_path):
    reg = BrandRegistry()
    logo = str(reg.get("emblem_blue").path)
    for x, width in enumerate((970000, 1030000, 1030001)):
        deck.slides[0].shapes.add_picture(logo, Inches(2*x), 0, width, 1000000)
    report = audit(deck, tmp_path, brand_registry=reg)
    assert report.media_count == 1
    assert [f.code for f in report.findings] == ["brand_aspect_distorted"]


def test_bg_named_backdrop_excluded_from_overlap(deck, tmp_path):
    reg = BrandRegistry()
    bg = deck.slides[0].shapes.add_picture(
        str(reg.get("emblem_blue").path), Inches(0), Inches(0), Inches(5), Inches(5)
    )
    bg.name = "bg_toc_panel"
    add_rich_paragraph(textbox(deck, x=0.5, y=1.0, w=3, h=1).text_frame, "目录", font_size_pt=24, first_paragraph=True)
    assert audit(deck, tmp_path).findings == []

    bg.name = "Picture 1"
    assert [f.code for f in audit(deck, tmp_path).findings] == ["shape_overlap"]


def test_foreground_fullslide_or_top_bg_picture_is_caught(deck, tmp_path):
    reg = BrandRegistry()
    add_rich_paragraph(textbox(deck, x=1.0, y=1.5, w=5, h=1).text_frame, "标题正文", font_size_pt=24, first_paragraph=True)
    cover = deck.slides[0].shapes.add_picture(
        str(reg.get("emblem_blue").path), 0, 0, deck.slide_width, deck.slide_height
    )
    # Full-slide picture placed ON TOP without bg_ prefix must be caught
    assert [f.code for f in audit(deck, tmp_path).findings] == ["shape_overlap"]
    # Even WITH bg_ prefix, sitting ABOVE foreground content in z-order must still be caught
    cover.name = "bg_fake_top"
    assert [f.code for f in audit(deck, tmp_path).findings] == ["shape_overlap"]


def test_unsupported_latex_reports_slide_numbered_high_finding(deck, tmp_path):
    bad_spec = spec(SlideSpec("s1", "theory_result", equations=[r"\cancel{x} + \unknownfoo{y}"]))
    gate1 = audit_deck_spec(bad_spec)
    assert any(f.severity == "high" and f.slide == 1 and f.code == "unsupported_omml_syntax" for f in gate1)

    add_omml_equation(textbox(deck, 1, 2, 5, 1).text_frame, r"\cancel{x}", first_paragraph=True)
    report = audit(deck, tmp_path, expected_spec=bad_spec)
    assert any(f.severity == "high" and f.slide == 1 and f.code == "unsupported_omml_syntax" for f in report.findings)
    assert report.omml_count == 0


def test_backslash_set_difference_passes_gate2(deck, tmp_path):
    good_spec = spec(SlideSpec("s1", "theory_result", equations=[r"A \backslash B"]))
    assert audit_deck_spec(good_spec) == []
    add_omml_equation(textbox(deck, 1, 2, 5, 1).text_frame, r"A \backslash B", first_paragraph=True)
    report = audit(deck, tmp_path, expected_spec=good_spec)
    assert report.findings == []
    assert report.omml_count == 1
