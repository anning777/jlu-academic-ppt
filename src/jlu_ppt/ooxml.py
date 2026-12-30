"""Low-level OOXML helpers: EA/Latin font lock, LaTeX->OMML equations, academic three-line tables."""

from __future__ import annotations

import re

from latex2mathml.converter import convert
from lxml import etree
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from .schema import parse_emphasis_runs, strip_emphasis_markup
from .tokens import (
    ACADEMIC_RED,
    BG_WHITE,
    FONT_BODY_CN,
    FONT_BODY_EN,
    FONT_MATH,
    FONT_TABLE_CN,
    FONT_TABLE_EN,
    INK_BLACK,
    JLU_BLUE,
    JLU_TABLE_HIGHLIGHT,
)

A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
A14_NS = "http://schemas.microsoft.com/office/drawing/2010/main"
M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


_M = f"{{{M_NS}}}"
_A = f"{{{A_NS}}}"
_W = f"{{{W_NS}}}"
_ALIGN = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER,
          "right": PP_ALIGN.RIGHT, "justify": PP_ALIGN.JUSTIFY}
_SCRIPTS = {
    "msup": ("sSup", "e", "sup"), "msub": ("sSub", "e", "sub"),
    "msubsup": ("sSubSup", "e", "sub", "sup"),
    "mfrac": ("f", "num", "den"),
    "munder": ("limLow", "e", "lim"), "mover": ("limUpp", "e", "lim"),
}
_LARGE = set("∑∏∐∫∬∭∮∯∰⋃⋂⋀⋁⨀⨁⨂⨄⨆")
_PAIRS = {"(": ")", "[": "]", "{": "}", "⟨": "⟩", "⌊": "⌋", "⌈": "⌉", "|": "|", "‖": "‖"}
_TRANSPARENT_MATHML = {"math", "mrow", "mstyle", "mpadded", "semantics", "mtd", "mtr"}
_LEAF_MATHML = {"mi", "mn", "mo", "mtext"}
_UNPARSED_TEX_RE = re.compile(r"\\[A-Za-z]+")


class UnsupportedMathError(ValueError):
    """Raised when a LaTeX expression compiles to an unsupported MathML structure or raw command."""


def _rgb(value):
    return RGBColor.from_string(value.lstrip("#").upper())


class _MathWriter:
    def __init__(self, size: float, color: str, *, target: str = "pptx"):
        if target not in ("pptx", "docx"):
            raise ValueError(f"Unsupported math target: {target!r}")
        self.target = target
        self.size_pt = float(size)
        self.size = str(int(round(self.size_pt * 100)))
        self.word_sz = str(int(round(self.size_pt * 2)))
        self.color = str(_rgb(color))

    def format(self, node, *, has_cjk: bool = False):
        if self.target == "docx":
            props = etree.SubElement(node, _W + "rPr")
            fonts = etree.SubElement(props, _W + "rFonts")
            fonts.set(_W + "ascii", FONT_MATH)
            fonts.set(_W + "hAnsi", FONT_MATH)
            fonts.set(_W + "cs", FONT_MATH)
            if has_cjk:
                fonts.set(_W + "eastAsia", FONT_BODY_CN)
            etree.SubElement(props, _W + "color", {_W + "val": self.color})
            etree.SubElement(props, _W + "sz", {_W + "val": self.word_sz})
            etree.SubElement(props, _W + "szCs", {_W + "val": self.word_sz})
            return props
        props = etree.SubElement(node, _A + "rPr", lang="en-US", sz=self.size)
        fill = etree.SubElement(props, _A + "solidFill")
        etree.SubElement(fill, _A + "srgbClr", val=self.color)
        etree.SubElement(props, _A + "latin", typeface=FONT_MATH)
        if has_cjk:
            etree.SubElement(props, _A + "ea", typeface=FONT_BODY_CN)
        return props

    def run(self, parent, text, plain=False):
        if not text:
            return
        run = etree.SubElement(parent, _M + "r")
        if plain:
            props = etree.SubElement(run, _M + "rPr")
            etree.SubElement(props, _M + "sty", {_M + "val": "p"})
        has_cjk = any("\u4e00" <= c <= "\u9fff" for c in text)
        self.format(run, has_cjk=has_cjk)
        etree.SubElement(run, _M + "t").text = text

    def structure(self, parent, name, **options):
        node = etree.SubElement(parent, _M+name)
        props = etree.SubElement(node, _M+name+"Pr")
        for key, value in options.items():
            etree.SubElement(props, _M+key, {_M+"val": value})
        self.format(etree.SubElement(props, _M+"ctrlPr"))
        return node

    def sequence(self, parent, children):
        # A scripted sum or integral takes the next atom (including a whole
        # delimiter group) as its editable operand instead of an empty slot.
        target = parent
        i = 0
        while i < len(children):
            child = children[i]
            token = child.text or ""
            if child.get("form") == "prefix" and i == 0 and len(children) > 1:
                closing = children[-1].get("form") == "postfix"
                if closing or etree.QName(children[1]).localname == "mtable":
                    end = (children[-1].text or "") if closing else ""
                    delim = self.structure(target, "d", begChr=token, endChr=end)
                    self.sequence(etree.SubElement(delim, _M+"e"), children[1:-1] if closing else children[1:])
                    return
            if token in _PAIRS and etree.QName(child).localname == "mo":
                depth = 1
                for j in range(i+1, len(children)):
                    other = children[j]
                    if etree.QName(other).localname != "mo":
                        continue
                    if other.text == _PAIRS[token]:
                        depth -= 1
                    elif other.text == token:
                        depth += 1
                    if not depth:
                        delim = self.structure(target, "d", begChr=token, endChr=other.text)
                        self.sequence(etree.SubElement(delim, _M+"e"), children[i+1:j])
                        target = parent
                        i = j + 1
                        break
                if not depth:
                    continue
            operand = self.emit(target, child)
            if operand is not None:
                target = operand
            elif etree.QName(child).localname != "mspace":
                target = parent
            i += 1

    def emit(self, parent, source):
        tag = etree.QName(source).localname
        text = source.text or ""
        if tag == "mspace":
            self.run(parent, "\u2009", True)
        elif tag == "mfenced":
            delim = self.structure(parent, "d", begChr=source.get("open", "("),
                                   sepChr=source.get("separators", ",")[:1],
                                   endChr=source.get("close", ")"))
            for child in source:
                self.emit(etree.SubElement(delim, _M+"e"), child)
        elif tag in ("msqrt", "mroot"):
            rad = self.structure(parent, "rad", degHide="1" if tag == "msqrt" else "0")
            degree = etree.SubElement(rad, _M+"deg")
            if tag == "mroot":
                self.emit(degree, source[1])
            self.sequence(etree.SubElement(rad, _M+"e"), source[:] if tag == "msqrt" else source[:1])
        elif tag == "mtable":
            matrix = self.structure(parent, "m")
            for row in source:
                mr = etree.SubElement(matrix, _M+"mr")
                for cell in row:
                    self.emit(etree.SubElement(mr, _M+"e"), cell)
        elif tag in ("msub", "msup", "msubsup", "munder", "mover", "munderover") and source[0].text in _LARGE:
            low = tag not in ("msup", "mover")
            high = tag not in ("msub", "munder")
            op = self.structure(parent, "nary", chr=source[0].text,
                                limLoc="undOvr" if tag.startswith(("munder", "mover")) else "subSup",
                                subHide=str(int(not low)), supHide=str(int(not high)))
            sub = etree.SubElement(op, _M+"sub")
            sup = etree.SubElement(op, _M+"sup")
            if low:
                self.emit(sub, source[1])
            if high:
                self.emit(sup, source[-1])
            return etree.SubElement(op, _M+"e")
        elif tag == "munderover":
            upper = self.structure(parent, "limUpp")
            lower = self.structure(etree.SubElement(upper, _M+"e"), "limLow")
            for target, name, child in zip((lower, lower, upper), ("e", "lim", "lim"), source):
                self.emit(etree.SubElement(target, _M+name), child)
        elif tag == "mphantom":
            phant = self.structure(parent, "phant", show="0")
            self.sequence(etree.SubElement(phant, _M + "e"), source[:])
        elif tag in _SCRIPTS:
            name, *slots = _SCRIPTS[tag]
            node = self.structure(parent, name)
            for slot, child in zip(slots, source):
                self.emit(etree.SubElement(node, _M+slot), child)
        elif tag in _TRANSPARENT_MATHML:
            self.sequence(parent, source[:])
        elif tag in _LEAF_MATHML and not len(source):
            if text == r"\arg":
                text = "arg"
            if _UNPARSED_TEX_RE.search(text):
                raise UnsupportedMathError(f"未识别的 LaTeX 命令：{text}")
            plain = tag != "mi" or text in ("min", "max", "arg") or source.get("mathvariant") == "normal"
            self.run(parent, text, plain)
        else:
            raise UnsupportedMathError(f"暂不支持的 MathML 公式结构：<{tag}>")


def set_run_fonts(
    run,
    *,
    ea: str = FONT_BODY_CN,
    latin: str = FONT_BODY_EN,
    cs: str | None = None,
) -> None:
    """Explicitly lock <a:latin> and <a:ea> on a python-pptx Run."""
    props = run._r.get_or_add_rPr()
    for child in list(props):
        if child.tag in (_A+"latin", _A+"ea", _A+"cs"):
            props.remove(child)
    for name, font in (("latin", latin), ("ea", ea), ("cs", cs)):
        if font:
            element = etree.Element(_A+name, typeface=font)
            props.insert_element_before(element, "a:sym", "a:hlinkClick", "a:hlinkMouseOver",
                                        "a:rtl", "a:extLst")


def add_rich_paragraph(
    text_frame,
    text: str,
    *,
    font_size_pt: float,
    color_hex: str = INK_BLACK,
    ea_font: str = FONT_BODY_CN,
    latin_font: str = FONT_BODY_EN,
    bold: bool = False,
    align: str = "left",
    line_spacing: float = 1.35,
    space_after_pt: float = 4.0,
    first_line_indent_in: float = 0.0,
    first_paragraph: bool = False,
    red_color_hex: str | None = None,
    blue_color_hex: str | None = None,
):
    """Add a paragraph supporting ==academic red== and **JLU blue** emphasis markup with EA font lock."""
    p = text_frame.paragraphs[0] if first_paragraph else text_frame.add_paragraph()
    p.alignment = _ALIGN[align]
    p.line_spacing = float(line_spacing)
    p.space_after = Pt(space_after_pt)
    if first_line_indent_in > 0:
        p._p.get_or_add_pPr().set("indent", str(Inches(first_line_indent_in)))
    base_rgb = _rgb(color_hex)
    is_light_ink = (0.299 * base_rgb[0] + 0.587 * base_rgb[1] + 0.114 * base_rgb[2]) / 255.0 >= 0.78
    colors = {
        "red": red_color_hex or (BG_WHITE if is_light_ink else ACADEMIC_RED),
        "blue": blue_color_hex or (BG_WHITE if is_light_ink else JLU_BLUE),
        "normal": color_hex,
    }
    baselines = {"sub": "-25000", "sup": "30000"}
    for segment in parse_emphasis_runs(text):
        run = p.add_run()
        run.text = segment.text
        run.font.size = Pt(font_size_pt)
        run.font.bold = bold or segment.emphasis != "normal"
        run.font.color.rgb = _rgb(colors[segment.emphasis])
        set_run_fonts(run, ea=ea_font, latin=latin_font)
        if segment.script in baselines:
            run._r.get_or_add_rPr().set("baseline", baselines[segment.script])
    return p


def validate_latex_for_omml(latex: str) -> str | None:
    """Return None if LaTeX compiles cleanly to supported OMML, else a Chinese diagnostic."""
    if not latex.strip():
        return "公式为空"
    try:
        source = etree.fromstring(convert(latex).encode("utf-8"))
        scratch = etree.Element(_M + "oMath")
        _MathWriter(16.0, INK_BLACK, target="pptx").emit(scratch, source)
        if not any((t.text or "").strip() for t in scratch.iter(_M + "t")):
            return "公式编译后无有效数学文本"
        return None
    except UnsupportedMathError as exc:
        return str(exc)
    except Exception as exc:
        return f"LaTeX 解析失败（{type(exc).__name__}: {exc}）"


def _build_omath_para(
    latex: str,
    *,
    font_size_pt: float,
    color_hex: str,
    target: str,
    strict: bool = False,
) -> etree._Element:
    nsmap = {"m": M_NS, "w": W_NS} if target == "docx" else {"m": M_NS, "a": A_NS}
    omath_para = etree.Element(_M + "oMathPara", nsmap=nsmap)
    math = etree.SubElement(omath_para, _M + "oMath")
    writer = _MathWriter(font_size_pt, color_hex, target=target)
    if latex.strip():
        try:
            source = etree.fromstring(convert(latex).encode("utf-8"))
            writer.emit(math, source)
            if not any(math.itertext()):
                if strict:
                    raise UnsupportedMathError("公式编译后无有效数学文本")
                math.clear()
                writer.run(math, latex, True)
        except Exception:
            if strict:
                raise
            # Preserve the original expression as editable text, never a partial tree.
            math.clear()
            writer.run(math, latex, True)
    return omath_para


def latex_to_omml_element(
    latex: str,
    *,
    font_size_pt: float = 16.0,
    color_hex: str = INK_BLACK,
    strict: bool = False,
) -> etree._Element:
    """Convert LaTeX equation string to a PowerPoint DrawingML <a14:m><m:oMathPara><m:oMath> element."""
    root = etree.Element(f"{{{A14_NS}}}m", nsmap={"a14": A14_NS, "m": M_NS, "a": A_NS})
    root.append(
        _build_omath_para(latex, font_size_pt=font_size_pt, color_hex=color_hex, target="pptx", strict=strict)
    )
    return root


def latex_to_word_omml_element(
    latex: str,
    *,
    font_size_pt: float = 12.0,
    color_hex: str = INK_BLACK,
    strict: bool = False,
) -> etree._Element:
    """Convert LaTeX equation string to a WordprocessingML <m:oMathPara> using valid <w:rPr>."""
    return _build_omath_para(latex, font_size_pt=font_size_pt, color_hex=color_hex, target="docx", strict=strict)


def add_omml_equation(
    text_frame,
    latex: str,
    *,
    font_size_pt: float = 16.0,
    color_hex: str = INK_BLACK,
    align: str = "center",
    first_paragraph: bool = False,
    space_after_pt: float = 6.0,
):
    """Append a native editable OMML equation paragraph to a python-pptx TextFrame."""
    p = text_frame.paragraphs[0] if first_paragraph else text_frame.add_paragraph()
    p.clear()
    p.alignment = _ALIGN[align]
    p.space_after = Pt(space_after_pt)
    element = latex_to_omml_element(latex, font_size_pt=font_size_pt, color_hex=color_hex)
    p._p.insert_element_before(element, "a:endParaRPr")
    return p


def style_three_line_table(
    table,
    *,
    headers: list[str],
    rows: list[list[str]],
    highlight_rows: list[int] | None = None,
    left_align_cols: list[int] | None = None,
    font_size_pt: float = 12.0,
    header_font_size_pt: float = 13.0,
    col_widths_ratio: list[float] | None = None,
    total_width_in: float | None = None,
) -> None:
    """Populate and style a crisp academic three-line table (no vertical borders, EA font locked)."""
    data = [headers, *rows]
    n = len(headers)
    if len(table.columns) != n or len(table.rows) != len(data) or any(len(row) != n for row in rows):
        raise ValueError("表格尺寸与数据不一致")
    if total_width_in is not None or col_widths_ratio is not None:
        total = Inches(total_width_in) if total_width_in is not None else sum(c.width for c in table.columns)
        weights = col_widths_ratio
        if weights is None:
            def units(value):
                return sum(1 if c.isascii() else 2 for c in strip_emphasis_markup(value))

            weights = [max(10 if j == 0 else 6, min(32, max(map(units, col)) + 2))
                       for j, col in enumerate(zip(*data))]
        if len(weights) != n or any(w <= 0 for w in weights):
            raise ValueError("每列必须指定一个正的宽度比例")
        used = 0
        for j, weight in enumerate(weights):
            width = round(total * weight / sum(weights)) if j < n-1 else total-used
            table.columns[j].width = width
            used += width

    table.first_row = table.last_row = table.first_col = table.last_col = False
    table.horz_banding = table.vert_banding = False
    for style in table._tbl.tblPr.findall(_A+"tableStyleId"):
        style.getparent().remove(style)
    for i, row in enumerate(data):
        highlighted = i > 0 and i-1 in (highlight_rows or ())
        for j, value in enumerate(row):
            cell = table.cell(i, j)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_top = cell.margin_bottom = Inches(0.05)
            cell.margin_left = cell.margin_right = Inches(0.06)
            cell.fill.solid()
            cell.fill.fore_color.rgb = _rgb("#F8FAFC" if not i else JLU_TABLE_HIGHLIGHT if highlighted else BG_WHITE)
            props = cell._tc.get_or_add_tcPr()
            for old in list(props):
                if old.tag.startswith(_A+"ln"):
                    props.remove(old)
            bottom = 1.5 if i == len(rows) else 0.75 if not i else 0
            for k, (side, pt) in enumerate(zip("LRTB", (0, 0, 1.5 if not i else 0, bottom))):
                line = etree.Element(_A+"ln"+side, w=str(Pt(pt)))
                props.insert(k, line)
                if pt:
                    fill = etree.SubElement(line, _A+"solidFill")
                    etree.SubElement(fill, _A+"srgbClr", val=INK_BLACK[1:])
                else:
                    etree.SubElement(line, _A+"noFill")
            cell.text_frame.clear()
            add_rich_paragraph(
                cell.text_frame, value, first_paragraph=True,
                ea_font=FONT_TABLE_CN, latin_font=FONT_TABLE_EN,
                font_size_pt=font_size_pt if i else header_font_size_pt,
                color_hex=JLU_BLUE if highlighted else INK_BLACK, bold=not i or highlighted,
                align="left" if j in (left_align_cols or ()) else "center",
                space_after_pt=0, line_spacing=1.0,
            )


def remove_shape_shadow(shape) -> None:
    """Ensure a shape carries no default Office drop shadow."""
    shape.shadow.inherit = False
    props = shape._element.spPr
    for old in list(props):
        if old.tag in (_A+"effectDag", _A+"effectLst"):
            props.remove(old)
    props.insert_element_before(etree.Element(_A+"effectLst"), "a:scene3d", "a:sp3d", "a:extLst")


def set_shape_border(
    shape,
    color_hex: str | None,
    width_pt: float = 1.0,
    dash: str | None = None,
) -> None:
    """Set or clear a shape's outline border cleanly."""
    line = shape.line
    if color_hex is None:
        line.fill.background()
        return
    line.color.rgb = _rgb(color_hex)
    line.width = Pt(width_pt)
    pattern = {"dash": "dash", "dot": "dot", "solid": "solid", None: "solid"}[dash]
    ln = shape._element.spPr.get_or_add_ln()
    for old in list(ln):
        if old.tag in (_A+"prstDash", _A+"custDash"):
            ln.remove(old)
    ln.insert_element_before(etree.Element(_A+"prstDash", val=pattern), "a:round", "a:bevel",
                             "a:miter", "a:headEnd", "a:tailEnd", "a:extLst")
