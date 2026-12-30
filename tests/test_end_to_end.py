"""End-to-end integration tests for JLU Blue-White Academic PPT engine."""

from __future__ import annotations

import pathlib

from jlu_ppt.brand import BrandRegistry
from jlu_ppt.builder import DeckBuilder
from jlu_ppt.charts import render_chart
from jlu_ppt.qa import audit_deck_spec, audit_pptx_file
from jlu_ppt.schema import load_deck_spec
from jlu_ppt.script_gen import render_script_markdown

REPO_ROOT = pathlib.Path(__file__).resolve().parents[1]


def test_demo_yamls_validate_and_pass_gate1() -> None:
    for name in ("defense_demo.yaml", "seminar_demo.yaml"):
        spec = load_deck_spec(REPO_ROOT / "examples" / name)
        findings = audit_deck_spec(spec)
        high_or_med = [f for f in findings if f.severity in ("high", "medium")]
        assert high_or_med == [], f"{name} failed Gate 1: {high_or_med}"


def test_chart_generator_renders_all_demo_charts(tmp_path: pathlib.Path) -> None:
    count = 0
    for name in ("defense_demo.yaml", "seminar_demo.yaml"):
        spec = load_deck_spec(REPO_ROOT / "examples" / name)
        for slide in spec.slides:
            if slide.chart is not None:
                out = render_chart(slide.chart, tmp_path / f"{name}_{slide.id}.png")
                assert out.is_file() and out.stat().st_size > 10_000
                count += 1
    assert count == 5


def test_companion_script_markdown_and_docx_generation(tmp_path: pathlib.Path) -> None:
    from zipfile import ZipFile
    from lxml import etree
    from jlu_ppt.ooxml import A_NS, M_NS, W_NS
    from jlu_ppt.schema import DeckMeta, DeckSpec, SlideSpec, TableSpec
    from jlu_ppt.script_gen import generate_companion_script

    spec = load_deck_spec(REPO_ROOT / "examples" / "defense_demo.yaml")
    md_path, docx_path, status = generate_companion_script(
        spec,
        tmp_path / "script.md",
        tmp_path / "script.docx",
    )
    md = md_path.read_text(encoding="utf-8")
    assert "%% 文档标题 " in md
    assert "$$" in md
    assert "表 1" in md
    assert "形成能 E_f 与凸包能 E_hull" in md
    assert docx_path is not None and docx_path.is_file() and docx_path.stat().st_size > 20_000
    assert "ok" in status

    # Strict WordprocessingML validation: zero a:rPr, valid w:rPr on OMML, canonical tcBorders order
    ns = {"a": A_NS, "m": M_NS, "w": W_NS}
    with ZipFile(docx_path) as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    assert root.findall(".//a:rPr", ns) == []
    math_runs = root.findall(".//m:r", ns)
    assert len(math_runs) > 0
    for node in math_runs + root.findall(".//m:ctrlPr", ns):
        assert node.find("w:rPr", ns) is not None
    borders = root.findall(".//w:tcBorders", ns)
    assert len(borders) > 0
    for tb in borders:
        assert [etree.QName(child).localname for child in tb] == ["top", "left", "bottom", "right"]

    # Word table cells must preserve inline subscripts & superscripts (e.g. x_{i}^{2})
    sub_spec = DeckSpec(
        DeckMeta("上下标表测试"),
        ["一"],
        [
            SlideSpec(
                "s1",
                "prose_table",
                title="表测试",
                section_index=0,
                table=TableSpec(["变量", "定义"], [["x_{i}^{2}", "平方项"]]),
            )
        ],
    )
    _, sub_docx, _ = generate_companion_script(sub_spec, tmp_path / "sub.md", tmp_path / "sub.docx")
    assert sub_docx is not None
    with ZipFile(sub_docx) as zf:
        sub_root = etree.fromstring(zf.read("word/document.xml"))
    vert_aligns = sub_root.xpath(".//w:tbl//w:rPr/w:vertAlign/@w:val", namespaces=ns)
    assert "subscript" in vert_aligns and "superscript" in vert_aligns


def test_full_build_and_gate2_qa_on_both_themes(tmp_path: pathlib.Path) -> None:
    reg = BrandRegistry()
    builder = DeckBuilder(reg)

    for name, expected_slides, expected_omml in (
        ("defense_demo.yaml", 12, 3),
        ("seminar_demo.yaml", 7, 1),
    ):
        spec = load_deck_spec(REPO_ROOT / "examples" / name)
        pptx_out = tmp_path / name.replace(".yaml", ".pptx")
        builder.build(spec, pptx_out)
        assert pptx_out.is_file() and pptx_out.stat().st_size > 50_000

        report = audit_pptx_file(pptx_out, brand_registry=reg, expected_spec=spec)
        assert report.slide_count == expected_slides
        assert report.omml_count >= expected_omml
        assert report.counts["high"] == 0, f"{name} had high QA findings: {report.findings}"
        assert report.counts["medium"] == 0, f"{name} had medium QA findings: {report.findings}"
