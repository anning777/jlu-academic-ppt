"""Regression checks for editable DrawingML and Office Math."""

from lxml import etree
import pytest
from pptx import Presentation
from pptx.util import Inches, Pt

from jlu_ppt.ooxml import (
    A_NS, A14_NS, M_NS, W_NS, add_omml_equation, add_rich_paragraph,
    latex_to_omml_element, latex_to_word_omml_element, remove_shape_shadow, set_run_fonts,
    set_shape_border, style_three_line_table, validate_latex_for_omml,
)
from jlu_ppt.tokens import SLIDE_WIDTH_IN, SLIDE_HEIGHT_IN

NS = {"a": A_NS, "m": M_NS, "a14": A14_NS, "w": W_NS}
FORMULA = r"\min \sum_{t \in \mathcal{T}} \frac{P_t^{\mathrm{shed}}}{\left(\alpha+\rho_i\right)}"


@pytest.fixture
def slide():
    deck = Presentation()
    deck.slide_width = Inches(SLIDE_WIDTH_IN)
    deck.slide_height = Inches(SLIDE_HEIGHT_IN)
    return deck.slides.add_slide(deck.slide_layouts[6])


def test_rich_runs_and_order(slide):
    tf = slide.shapes.add_textbox(0, 0, Inches(6), Inches(1)).text_frame
    p = add_rich_paragraph(tf, "正文==红色==**蓝色**", font_size_pt=16,
                           first_paragraph=True, first_line_indent_in=0.25, align="justify")
    assert len(tf.paragraphs) == 1
    assert p._p.pPr.get("indent") == str(Inches(0.25))
    assert p._p.pPr.get("algn") == "just"
    assert p.line_spacing == 1.35 and p.space_after == Pt(4)
    assert [(r.text, str(r.font.color.rgb), r.font.bold) for r in p.runs] == [
        ("正文", "111827", False), ("红色", "C00000", True), ("蓝色", "144399", True)]
    for run in p.runs:
        assert run._r.xpath("./a:rPr/a:ea/@typeface") == ["Noto Sans SC"]
        assert run._r.xpath("./a:rPr/a:latin/@typeface") == ["IBM Plex Sans"]
    r = p.runs[0]
    etree.SubElement(r._r.rPr, f"{{{A_NS}}}sym", typeface="Symbol")
    set_run_fonts(r, cs="Arial")
    assert [etree.QName(e).localname for e in r._r.rPr][-4:] == ["latin", "ea", "cs", "sym"]
    set_run_fonts(r, latin="Times New Roman")
    assert r._r.xpath("./a:rPr/a:latin/@typeface") == ["Times New Roman"]
    assert not r._r.xpath("./a:rPr/a:cs")
    add_rich_paragraph(tf, "下一段", font_size_pt=12, align="right")
    assert len(tf.paragraphs) == 2

    psub = add_rich_paragraph(tf, "s_{i}^{arr} 与 ==x_{a,t}==", font_size_pt=12)
    assert [(r.text, r._r.rPr.get("baseline")) for r in psub.runs] == [
        ("s", None), ("i", "-25000"), ("arr", "30000"), (" 与 ", None), ("x", None), ("a,t", "-25000"),
    ]
    for run in psub.runs:
        assert run._r.xpath("./a:rPr/a:ea/@typeface") == ["Noto Sans SC"]


def test_engineering_math(slide):
    root = latex_to_omml_element(FORMULA, font_size_pt=17.5, color_hex="#144399")
    assert root.tag == f"{{{A14_NS}}}m"
    assert root.find("m:oMathPara/m:oMath", NS) is not None
    assert "Choice" not in etree.tostring(root, encoding="unicode")
    for tag in ("f", "sSubSup", "sSub", "nary", "d", "ctrlPr"):
        assert root.find(".//m:"+tag, NS) is not None
    assert root.find(".//m:naryPr/m:chr", NS).get(f"{{{M_NS}}}val") == "∑"
    assert root.find(".//m:nary/m:e/m:f", NS) is not None
    texts = [t.text for t in root.findall(".//m:t", NS)]
    assert all(texts)
    assert all(v in "".join(texts) for v in ("min", "∈", "shed", "α", "ρ"))
    for node in root.findall(".//m:r", NS) + root.findall(".//m:ctrlPr", NS):
        props = node.find("a:rPr", NS)
        assert props.get("sz") == "1750" and props.get("lang") == "en-US"
        assert props.find("a:latin", NS).get("typeface") == "Cambria Math"
        assert props.find("a:solidFill/a:srgbClr", NS).get("val") == "144399"
    for run in root.findall(".//m:r", NS):
        if run.findtext("m:t", namespaces=NS) in ("min", "s", "h", "e", "d"):
            assert run.find("m:rPr/m:sty", NS).get(f"{{{M_NS}}}val") == "p"
    tf = slide.shapes.add_textbox(0, 0, Inches(7), Inches(2)).text_frame
    tf.paragraphs[0].add_run()
    p = add_omml_equation(tf, FORMULA, first_paragraph=True)
    assert not p.runs and p.space_after == Pt(6)
    assert p._p.pPr.get("algn") == "ctr"
    assert p._p.find("a14:m/m:oMathPara/m:oMath", NS) is not None


@pytest.mark.parametrize(("tex", "tags"), [
    (r"\sqrt{x^2}+\sqrt[3]{y}", ["rad", "sSup", "deg"]),
    (r"\begin{pmatrix}a&b\\c&d\end{pmatrix}", ["d", "m", "mr"]),
    (r"\int_0^1 x\,dx", ["nary", "sup", "sub"]),
    (r"\overset{a}{x}+\underset{b}{y}", ["limLow", "limUpp"]),
])
def test_other_math(tex, tags):
    tree = latex_to_omml_element(tex)
    for tag in tags:
        assert tree.find(".//m:"+tag, NS) is not None
    assert all(t.text for t in tree.findall(".//m:t", NS))


def test_table_rules(slide):
    table = slide.shapes.add_table(3, 2, 0, 0, Inches(6), Inches(2)).table
    data = dict(headers=["指标名称", "值"], rows=[["==误差==", "1"], ["**结果**", "2"]])
    style_three_line_table(table, **data, total_width_in=6, highlight_rows=[1], left_align_cols=[0])
    assert sum(c.width for c in table.columns) == Inches(6)
    assert table.columns[0].width > table.columns[1].width
    assert not table.horz_banding and not table.vert_banding
    for i in range(3):
        for j in range(2):
            cell = table.cell(i, j)
            props = cell._tc.tcPr
            for side in "LRTB":
                pt = {(0, "T"): 1.5, (0, "B"): 0.75, (2, "B"): 1.5}.get((i, side))
                line = props.find("a:ln"+side, NS)
                if pt:
                    assert line.get("w") == str(Pt(pt))
                    assert line.find("a:solidFill/a:srgbClr", NS).get("val") == "111827"
                else:
                    assert line.find("a:noFill", NS) is not None
            assert str(cell.fill.fore_color.rgb) == ["F8FAFC", "FFFFFF", "EDF3FB"][i]
            for r in cell.text_frame.paragraphs[0].runs:
                assert r._r.xpath("./a:rPr/a:ea/@typeface") == ["Noto Sans SC"]
                assert r.font.name == "IBM Plex Sans"
                if i == 2:
                    assert r.font.bold and str(r.font.color.rgb) == "144399"
    assert str(table.cell(1, 0).text_frame.paragraphs[0].runs[0].font.color.rgb) == "C00000"
    style_three_line_table(table, **data, col_widths_ratio=[1, 2])
    assert [c.width for c in table.columns] == [Inches(2), Inches(4)]


def test_shape_style(slide):
    box = slide.shapes.add_textbox(0, 0, Inches(3), Inches(1))
    remove_shape_shadow(box)
    assert not box.shadow.inherit and len(box._element.spPr.effectLst) == 0
    for pattern in ("dash", "dot", "solid"):
        set_shape_border(box, "#144399", 1.5, pattern)
        assert box.line.width == Pt(1.5)
        assert box._element.xpath("./p:spPr/a:ln/a:prstDash/@val") == [pattern]
    set_shape_border(box, None)
    assert box._element.xpath("./p:spPr/a:ln/a:noFill")


def test_nary_limits_and_fenced_operand():
    root = latex_to_omml_element(r"\sum\limits_{i=1}^n (a_i+b_i)")
    assert root.find(".//m:nary/m:e/m:d", NS) is not None
    assert root.find(".//m:nary/m:sup/m:r/m:t", NS).text == "n"
    assert root.find(".//m:nary/m:sub/m:r/m:t", NS).text == "i"


def test_cases_and_chinese_math_text():
    root = latex_to_omml_element(r"\begin{cases}x&\text{可行}\\0&\text{其他}\end{cases}")
    assert root.find(".//m:d/m:e/m:m", NS) is not None
    assert root.find(".//m:dPr/m:endChr", NS).get(f"{{{M_NS}}}val") == ""
    assert root.find(".//m:r/a:rPr/a:ea", NS).get("typeface") == "Noto Sans SC"


def test_word_omml_uses_word_rpr_only_and_phantom_is_hidden():
    word_math = latex_to_word_omml_element(r"\phantom{A} + \frac{x_i}{2}", font_size_pt=12.0, color_hex="#111827")
    assert word_math.tag == f"{{{M_NS}}}oMathPara"
    assert not word_math.findall(".//a:rPr", NS)
    assert word_math.find(".//m:phant/m:phantPr/m:show", NS).get(f"{{{M_NS}}}val") == "0"
    for node in word_math.findall(".//m:r", NS) + word_math.findall(".//m:ctrlPr", NS):
        rpr = node.find("w:rPr", NS)
        assert rpr is not None
        assert rpr.find("w:rFonts", NS).get(f"{{{W_NS}}}ascii") == "Cambria Math"
        assert rpr.find("w:sz", NS).get(f"{{{W_NS}}}val") == "24"
        assert rpr.find("w:color", NS).get(f"{{{W_NS}}}val") == "111827"

    assert validate_latex_for_omml(r"\phantom{A}+B") is None
    assert validate_latex_for_omml(r"\cancel{x}") is not None
    assert validate_latex_for_omml(r"\unknowncmd{x}") is not None
