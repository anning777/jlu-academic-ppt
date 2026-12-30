"""Regression checks against saved packages, including deliberately damaged parts."""

from io import BytesIO
from zipfile import ZipFile

import pytest
from lxml import etree
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Inches

from jlu_ppt.brand import BrandRegistry
from jlu_ppt.builder import DeckBuilder
from jlu_ppt.masters import export_master_template
from jlu_ppt.qa import audit_deck_spec, audit_pptx_file
from jlu_ppt.schema import (
    ChartSpec, DeckMeta, DeckSpec, InsetZoomSpec, SlideSpec, TableSpec, load_deck_spec,
)


def spec(*slides):
    return DeckSpec(DeckMeta("结果", theme="academic"), [], list(slides))


def codes(deck):
    return {f.code for f in audit_deck_spec(deck)}


def save(prs, tmp_path, expected=None):
    path = tmp_path / "test.pptx"
    prs.save(path)
    return {(f.code, f.severity, f.slide) for f in audit_pptx_file(path, expected_spec=expected).findings}


def mutate(path, name, edit):
    out = path.with_name("edited.pptx")
    with ZipFile(path) as src, ZipFile(out, "w") as dst:
        assert name in src.namelist()
        for part in src.namelist():
            data = src.read(part)
            if part == name:
                root = etree.fromstring(data)
                edit(root)
                data = etree.tostring(root)
            dst.writestr(part, data)
    return out


def test_content_limits():
    page = SlideSpec("s", "prose_figure", title="题"*34, prose="文"*180)
    deck = spec(page)
    assert codes(deck) == {"title_too_long"}
    deck.meta.title_style = "conclusion"
    assert not codes(deck)
    page.title += "题"*4
    page.bullets = ["**甲**"]
    assert codes(deck) == {"title_too_long", "text_only_wall"}
    page.figure_path_right = "plot.png"
    assert codes(deck) == {"title_too_long"}
    page.figure_path_right = ""
    page.prose = "文"*260
    assert codes(deck) == {"title_too_long", "text_budget_exceeded"}


def test_split_ratio():
    deck = spec(
        SlideSpec("c", "cover"),
        SlideSpec("0", "prose_figure", figure_position="right"),
        SlideSpec("1", "theory_result"),
        SlideSpec("2", "figure_table", figure_position="left"),
        SlideSpec("3", "zones_analysis"),
    )
    assert not codes(deck)
    deck.slides.append(SlideSpec("m", "metrics_grid"))
    assert [(f.code, f.slide, f.severity) for f in audit_deck_spec(deck)] == [
        ("monotonous_split_ratio", None, "medium")]
    deck.slides.append(SlideSpec("h", "hero_figure"))
    assert not codes(deck)


def test_numbering():
    first = SlideSpec("a", "dual_figure", figure_caption="图 1(a)", figure_caption_right="图1(b)",
                      prose="见图 2 和表1", speaker_notes="图9", word_detail="表9")
    second = SlideSpec("b", "figure_table", figure_caption="图2", table=TableSpec(["A"], [["B"]], caption="表1"))
    deck = spec(first, second)
    assert not codes(deck)
    second.figure_caption = "图3"
    second.table.caption = "表 2"
    second.evidence = "图 9、表 9"
    assert [f.slide for f in audit_deck_spec(deck) if f.code == "figure_table_number_sequence"] == [2, 2, 1, 1, 2, 2]
    assert not codes(spec(SlideSpec("s", "key_claim", claim="见图1")))
    assert codes(spec(SlideSpec("s", "key_claim", claim="见图9"))) == {"figure_table_number_sequence"}


@pytest.mark.parametrize("theme", ["defense", "seminar", "academic"])
def test_templates(theme, tmp_path):
    path = export_master_template(theme, tmp_path / "base.pptx", BrandRegistry(), sections=["方法", "结果"])
    prs = Presentation(path)
    assert not prs.slides
    layouts = {layout.name: layout for layout in prs.slide_master.slide_layouts}
    assert {"cover", "toc", "closing", "body_default", "body_sec_0", "body_sec_1"} <= layouts.keys()
    for i in range(2):
        shapes = {shape.name: shape for shape in layouts[f"body_sec_{i}"].shapes}
        assert shapes[f"tab_{i}"].fill.fore_color.rgb == RGBColor.from_string("144399")
        assert ("emblem_blue" in shapes) == (theme != "academic")
    with ZipFile(path) as z:
        assert b"144399" in z.read("ppt/theme/theme1.xml")
        assert any(n.startswith("ppt/media/") for n in z.namelist()) == (theme != "academic")
    assert not audit_pptx_file(path).findings


def chart(kind):
    return ChartSpec(kind, xlabel="时间", ylabel="速度", x=[1, 2], series=[{"label": "实验", "y": [3, 4]}], render_mode="native")


@pytest.mark.parametrize("kind,key", [("line", "val"), ("bar", "val"), ("scatter", "xVal"), ("scatter", "yVal")])
def test_native_cache_and_workbook(kind, key, tmp_path):
    deck = spec(SlideSpec("s", "dual_figure", chart=chart("line"), chart_right=chart(kind)))
    path = DeckBuilder().build(deck, tmp_path / "chart.pptx")
    assert not audit_pptx_file(path, expected_spec=deck).findings
    with ZipFile(path) as z:
        books = [n for n in z.namelist() if n.endswith(".xlsx")]
        assert len(books) == 2
        for book in books:
            with ZipFile(BytesIO(z.read(book))) as workbook:
                assert "xl/worksheets/sheet1.xml" in workbook.namelist()
        root = etree.fromstring(z.read("ppt/charts/chart2.xml"))
        assert root.find(".//" + qn("c:" + ("barChart" if kind == "bar" else kind + "Chart"))) is not None
        assert any(font.get("typeface") for font in root.iter(qn("a:ea")))
        overlay = root.find(".//" + qn("c:legend") + "/" + qn("c:overlay"))
        assert overlay is not None and overlay.get("val") == "0"

    def corrupt(root):
        cache = root.find(".//" + qn("c:" + key) + "//" + qn("c:numCache"))
        next(cache.iter(qn("c:v"))).text = "999"

    broken = mutate(path, "ppt/charts/chart2.xml", corrupt)
    assert [(f.code, f.severity, f.slide) for f in audit_pptx_file(broken, expected_spec=deck).findings] == [
        ("chart_data_mismatch", "high", 1)]


def test_series_length_count_and_tolerance(tmp_path):
    ch = chart("bar")
    deck = spec(SlideSpec("s", "hero_figure", chart=ch))
    path = DeckBuilder().build(deck, tmp_path / "data.pptx")
    ch.series[0]["y"][0] += 1e-7
    assert audit_pptx_file(path, expected_spec=deck).passed()
    ch.series[0]["y"].pop()
    assert not audit_pptx_file(path, expected_spec=deck).passed()
    ch.series[0]["y"].append(4)
    ch.series.append(ch.series[0].copy())
    assert not audit_pptx_file(path, expected_spec=deck).passed()


@pytest.mark.parametrize("part,code,page", [
    ("ppt/charts/chart1.xml", "missing_chart_ea_font", 1),
    ("ppt/slideMasters/slideMaster1.xml", "missing_ea_font", None),
    ("ppt/slideLayouts/slideLayout15.xml", "missing_ea_font", None),
])
def test_ea_locks(tmp_path, part, code, page):
    path = DeckBuilder().build(spec(SlideSpec("s", "hero_figure", chart=chart("bar"))), tmp_path / "font.pptx")

    def unlock(root):
        if "slideMasters" in part:
            next(root.iter(qn("a:t"))).text = "母版"
        for ea in list(root.iter(qn("a:ea"))):
            ea.getparent().remove(ea)

    issues = audit_pptx_file(mutate(path, part, unlock)).findings
    assert issues and all((f.code, f.severity, f.slide) == (code, "high", page) for f in issues)


@pytest.mark.parametrize("part", ["[Content_Types].xml", "ppt/_rels/presentation.xml.rels", "ppt/presentation.xml"])
def test_broken_package(part, tmp_path):
    path = tmp_path / "base.pptx"
    Presentation().save(path)

    def break_part(root):
        if part.endswith(".rels"):
            root[0].set("Target", "../missing.xml")
        elif part.startswith("["):
            next(n for n in root if n.get("PartName")).set("PartName", "/missing.xml")
        else:
            root.tag = "invalid"

    result = audit_pptx_file(mutate(path, part, break_part))
    assert [(f.code, f.severity) for f in result.findings] == [("corrupt_package_structure", "high")]


def test_crop_aspect_resolution_and_raster_font(tmp_path):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    img = tmp_path / "plot.png"
    Image.new("RGB", (1200, 600)).save(img, dpi=(300, 300))
    pic = slide.shapes.add_picture(str(img), Inches(1), Inches(2), Inches(2), Inches(2))
    pic.crop_left = 0.5
    ch = chart("line")
    ch.render_mode = "image"
    ch.dpi = 100
    deck = spec(SlideSpec("s", "hero_figure", chart=ch))
    assert not save(prs, tmp_path, deck)
    pic.width = Inches(2.07)
    assert save(prs, tmp_path) == {("image_aspect_distorted", "high", 1)}
    pic.width = pic.height = Inches(1)
    assert save(prs, tmp_path, deck) == {("raster_text_too_small", "medium", 1)}
    pic.width = pic.height = Inches(4)
    assert not save(prs, tmp_path)
    pic.width = pic.height = Inches(4.1)
    assert save(prs, tmp_path) == {("image_low_resolution", "medium", 1)}
    pic.name = "bg_photo"
    assert not save(prs, tmp_path)


def test_layout_overlap(tmp_path):
    path = DeckBuilder().build(spec(SlideSpec("a", "key_claim", claim="结论")), tmp_path / "layout.pptx")
    prs = Presentation(path)
    slide = prs.slides[0]
    assert not save(prs, tmp_path)
    slide.shapes.add_textbox(Inches(0.6), Inches(0.2), Inches(2), Inches(0.3)).text = "collision"
    assert ("shape_overlap", "high", 1) in save(prs, tmp_path)


@pytest.mark.parametrize("effect", ["gradFill", "outerShdw", "glow"])
def test_visual_effects_and_cards(tmp_path, effect):
    prs = Presentation()
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    for x in (1, 3, 5):
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(2), Inches(1), Inches(1))
        if x == 3:
            assert not save(prs, tmp_path)
    parent = shape._element.spPr
    if effect != "gradFill":
        parent = etree.SubElement(parent, qn("a:effectLst"))
    etree.SubElement(parent, qn("a:" + effect))
    assert save(prs, tmp_path) == {("banned_visual_effect", "medium", 1), ("banned_rounded_card", "medium", 1)}


def test_dark_backgrounds(tmp_path):
    prs = Presentation()
    for i in range(4):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        if i == 0:
            slide.background.fill.solid()
            slide.background.fill.fore_color.rgb = RGBColor(10, 10, 10)
    assert not save(prs, tmp_path)
    rect = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
    rect.fill.solid()
    rect.fill.fore_color.rgb = RGBColor(20, 40, 80)
    assert save(prs, tmp_path) == {("excessive_dark_slides", "medium", None)}
    deck = spec(*(SlideSpec(str(i), "key_claim") for i in range(4)))
    deck.slides[0].layout = "cover"
    assert not save(prs, tmp_path, deck)


def test_editable_diagrams(tmp_path):
    deck = load_deck_spec("examples/layout_catalog.yaml")
    deck.slides = [s for s in deck.slides if s.framework_layers or s.diagram and s.diagram.kind in {"block_flow", "dual_loop"}]
    prs = Presentation(DeckBuilder().build(deck, tmp_path / "diagrams.pptx"))
    assert len(prs.slides) == 3
    for slide, prefix in zip(prs.slides, ("roadmap_node_", "dual_", "flow_title_")):
        assert any(s.name.startswith(prefix) and s.has_text_frame and s.text for s in slide.shapes)
        assert any(s._element.tag == qn("p:cxnSp") for s in slide.shapes)
        assert not any(s._element.tag == qn("p:pic") for s in slide.shapes)


def test_inset_zoom(tmp_path):
    path = tmp_path / "photo.png"
    Image.new("RGB", (2000, 1000)).save(path)
    zoom = InsetZoomSpec([0.1, 0.2, 0.3, 0.4], label="重点")
    deck = spec(SlideSpec("s", "hero_figure", figure_path=str(path), inset_zoom=zoom))
    output = DeckBuilder().build(deck, tmp_path / "zoom.pptx")
    prs = Presentation(output)
    shapes = {s.name: s for s in prs.slides[0].shapes}
    assert shapes["bg_inset_crop_s01"].image.size == (600, 400)
    assert shapes["inset_label_s01"].text == "重点"
    assert "inset_focus_s01" in shapes and "inset_callout_s01" in shapes
    assert not audit_pptx_file(output, expected_spec=deck).findings


def test_visual_polish_regressions_tabs_captions_and_compact_dual_raster(tmp_path):
    from jlu_ppt.schema import DiagramSpec

    deck = DeckSpec(
        DeckMeta("视觉细节回归", theme="defense"),
        ["方法", "结果"],
        [
            SlideSpec(
                "s1",
                "theory_result",
                title="长标签自适应宽度",
                section_index=0,
                left_title="上层协同目标",
                right_title="恢复轨迹（原生可改图表）",
                prose="左栏说明。",
                chart=chart("line"),
            ),
            SlideSpec("t2", "toc", section_index=1),
            SlideSpec(
                "s2",
                "figure_table",
                title="表题呈现校验",
                section_index=1,
                chart=ChartSpec(
                    "bar",
                    xlabel="样本组",
                    ylabel="误差 (meV/atom)",
                    x=["G1", "G2", "G3", "G4", "G5", "G6"],
                    series=[
                        {"label": "基线", "y": [28.0, 24.5, 22.0, 20.5, 19.2, 18.0]},
                        {"label": "新方法", "y": [21.0, 17.5, 14.8, 13.0, 11.8, 11.0]},
                    ],
                    render_mode="native",
                ),
                table=TableSpec(["组", "值"], [["G1", "21.0"]], caption="表 1  样本组汇总"),
            ),
            SlideSpec(
                "s3",
                "dual_figure",
                title="双图紧凑缩放不小字",
                section_index=1,
                prose="上方结论说明行，压低配图高度后仍须保证图内等效字号不低于 8.5 pt。",
                diagram=DiagramSpec("function_intuition", config={"preset": "logit_sensitivity"}),
                diagram_right=DiagramSpec("function_intuition", config={"preset": "potential_peak"}),
                equations=[r"\Phi = -F_{\mathrm{T}} - F_{\mathrm{E}}"],
            ),
        ],
    )
    output = DeckBuilder().build(deck, tmp_path / "polish.pptx")
    report = audit_pptx_file(output, brand_registry=BrandRegistry(), expected_spec=deck)
    assert report.passed("medium"), report.findings

    prs = Presentation(output)
    # 1. Defense right tab width expanded for 11-char CJK title
    tab_r = next(s for s in prs.slides[0].shapes if s.has_text_frame and "恢复轨迹" in s.text)
    assert tab_r.width >= Inches(2.5)
    # 2. figure_table renders table caption visibly & grouped dense bar uses non-touching overlap
    s2_texts = "\n".join(s.text for s in prs.slides[2].shapes if s.has_text_frame)
    assert "表 1  样本组汇总" in s2_texts
    bar_chart = next(s.chart for s in prs.slides[2].shapes if s.has_chart)
    assert bar_chart.plots[0].overlap == -18


def test_workbook_integrity_and_native_chart_capability_guards(tmp_path):
    """Verify embedded workbook consistency (workbook vs numCache) and native chart capability guards."""
    from jlu_ppt.native_charts import add_native_chart
    from jlu_ppt.schema import should_use_native_chart, validate_chart_spec

    # 1. Workbook cell altered while numCache untouched must fail Gate 2 even without expected_spec
    deck = spec(SlideSpec("s", "hero_figure", chart=chart("bar")))
    src = DeckBuilder().build(deck, tmp_path / "wb_check.pptx")
    tampered = tmp_path / "wb_tampered.pptx"
    with ZipFile(src) as zin, ZipFile(tampered, "w") as zout:
        for name in zin.namelist():
            data = zin.read(name)
            if name.startswith("ppt/embeddings/") and name.endswith(".xlsx"):
                buf = BytesIO()
                with ZipFile(BytesIO(data)) as wb_in, ZipFile(buf, "w") as wb_out:
                    for m in wb_in.namelist():
                        mdata = wb_in.read(m)
                        if m == "xl/worksheets/sheet1.xml":
                            mdata = mdata.replace(b"<v>3</v>", b"<v>999</v>", 1)
                        wb_out.writestr(m, mdata)
                data = buf.getvalue()
            zout.writestr(name, data)
    rep_no_spec = audit_pptx_file(tampered)
    assert any(f.code == "chart_data_mismatch" and f.severity == "high" for f in rep_no_spec.findings)

    # 1b. Deleting [Content_Types].xml inside embedded XLSX must fail Gate 2 (even with spec)
    missing_ct = tmp_path / "wb_missing_ct.pptx"
    with ZipFile(src) as zin, ZipFile(missing_ct, "w") as zout:
        for name in zin.namelist():
            data = zin.read(name)
            if name.startswith("ppt/embeddings/") and name.endswith(".xlsx"):
                buf = BytesIO()
                with ZipFile(BytesIO(data)) as wb_in, ZipFile(buf, "w") as wb_out:
                    for m in wb_in.namelist():
                        if m != "[Content_Types].xml":
                            wb_out.writestr(m, wb_in.read(m))
                data = buf.getvalue()
            zout.writestr(name, data)
    rep_ct = audit_pptx_file(missing_ct, expected_spec=deck)
    assert any(f.code == "chart_data_mismatch" and f.severity == "high" for f in rep_ct.findings)

    # 1b-2. Keeping an empty <Types/> root in embedded XLSX [Content_Types].xml must also fail Gate 2
    empty_ct = tmp_path / "wb_empty_ct.pptx"
    with ZipFile(src) as zin, ZipFile(empty_ct, "w") as zout:
        for name in zin.namelist():
            data = zin.read(name)
            if name.startswith("ppt/embeddings/") and name.endswith(".xlsx"):
                buf = BytesIO()
                with ZipFile(BytesIO(data)) as wb_in, ZipFile(buf, "w") as wb_out:
                    for m in wb_in.namelist():
                        mdata = wb_in.read(m)
                        if m == "[Content_Types].xml":
                            mdata = b'<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>'
                        wb_out.writestr(m, mdata)
                data = buf.getvalue()
            zout.writestr(name, data)
    rep_empty_ct = audit_pptx_file(empty_ct, expected_spec=deck)
    assert any(f.code == "chart_data_mismatch" and f.severity == "high" for f in rep_empty_ct.findings)

    # 1c. Deleting <c:f> formula while altering workbook B2 must NOT bypass Gate 2
    missing_f = tmp_path / "wb_missing_formula.pptx"
    with ZipFile(tampered) as zin, ZipFile(missing_f, "w") as zout:
        for name in zin.namelist():
            data = zin.read(name)
            if name == "ppt/charts/chart1.xml":
                root = etree.fromstring(data)
                for f_el in list(root.iter(qn("c:f"))):
                    if f_el.getparent().tag == qn("c:numRef"):
                        f_el.getparent().remove(f_el)
                data = etree.tostring(root, encoding="UTF-8", xml_declaration=True)
            zout.writestr(name, data)
    rep_f = audit_pptx_file(missing_f, expected_spec=deck)
    assert any(f.code == "chart_data_mismatch" and f.severity == "high" for f in rep_f.findings)

    # 2. Dual right-axis, zones, annotations, independent-x, and non-uniform numeric-x on line charts
    #    must be rejected in render_mode='native' and fall back to image in render_mode='auto'
    dual_axis = ChartSpec(
        "line",
        xlabel="时间 (s)",
        ylabel="功率 P (W)",
        ylabel_right="温度 T (K)",
        x=[0, 1, 2],
        series=[
            {"label": "功率", "y": [10, 20, 30]},
            {"label": "温度", "y": [300, 310, 320], "axis": "right"},
        ],
        render_mode="native",
    )
    assert any("双纵轴" in e for e in validate_chart_spec(dual_axis))
    prs = Presentation()
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    with pytest.raises(ValueError, match="双纵轴"):
        add_native_chart(sl, dual_axis, 1, 1, 5, 3)

    dual_axis.render_mode = "auto"
    assert not should_use_native_chart(dual_axis)

    non_uniform = ChartSpec(
        "line",
        xlabel="样本规模 (×10^4)",
        ylabel="MAE (meV/atom)",
        x=[1, 7.68, 50, 120, 350],
        series=[{"label": "G1", "y": [34, 28, 19, 14, 11]}],
        render_mode="native",
    )
    assert any("非等距" in e for e in validate_chart_spec(non_uniform))
    non_uniform.render_mode = "auto"
    assert not should_use_native_chart(non_uniform)

    indep_x = ChartSpec(
        "line",
        xlabel="轮次",
        ylabel="能量 (eV)",
        series=[
            {"label": "A", "x": [0, 1, 2], "y": [1, 2, 3]},
            {"label": "B", "x": [0, 2, 4], "y": [2, 3, 4]},
        ],
        render_mode="native",
    )
    assert any("共享横坐标" in e for e in validate_chart_spec(indep_x))
    indep_x.render_mode = "auto"
    assert not should_use_native_chart(indep_x)
