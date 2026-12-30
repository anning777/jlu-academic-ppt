"""Editable Office charts with embedded workbooks and explicit East Asian typography."""

from lxml import etree
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_MARKER_STYLE, XL_TICK_MARK
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from .schema import ChartSpec, native_chart_incompatibilities, validate_chart_spec
from .tokens import FIGURE_STYLE as STYLE, FONT_BODY_CN, FONT_BODY_EN

_TYPES = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED, "line": XL_CHART_TYPE.LINE_MARKERS,
          "scatter": XL_CHART_TYPE.XY_SCATTER}
_DASH = {"-": "solid", "--": "dash", "-.": "dashDot", ":": "sysDot"}
_MARKER = {"o": "circle", "s": "square", "^": "triangle", "D": "diamond",
           "v": "star", "P": "plus"}


def _data(spec, kind):
    xy = kind == "scatter"
    data = XyChartData() if xy else CategoryChartData()
    if not xy:
        categories = spec.series[0].get("x", spec.x)
        data.categories = categories
    for i, s in enumerate(spec.series):
        label = s.get("label") or f"系列 {i + 1}"
        xs = s.get("x", spec.x)
        if xy:
            series = data.add_series(label)
            for x, y in zip(xs, s["y"]):
                series.add_data_point(float(x), y)
        else:
            if kind == "line" and xs != categories:
                raise ValueError("Native lines need shared x categories. Use scatter for independent x values.")
            data.add_series(label, s["y"])
    return data


def _frameless(parent):
    # CT_PlotArea and CT_Legend do not expose a public chart-format proxy.
    props = etree.Element(qn("c:spPr"))
    etree.SubElement(props, qn("a:noFill"))
    etree.SubElement(etree.SubElement(props, qn("a:ln")), qn("a:noFill"))
    old = parent.find(qn("c:spPr"))
    if old is not None:
        parent.replace(old, props)
    else:
        following = parent.xpath("./c:txPr | ./c:externalData | ./c:extLst")
        parent.insert(parent.index(following[0]) if following else len(parent), props)


def _lock_fonts(root):
    for props in root.xpath(".//a:defRPr | .//a:rPr | .//a:endParaRPr"):
        for tag, face in (("a:latin", FONT_BODY_EN), ("a:ea", FONT_BODY_CN)):
            font = props.find(qn(tag))
            if font is None:
                font = etree.SubElement(props, qn(tag))
            font.set("typeface", face)


def _stroke(line, color, width, dash):
    line.color.rgb = RGBColor.from_string(color.lstrip("#").upper())
    line.width = Pt(width)
    ln = line._get_or_add_ln()
    for old in ln.findall(qn("a:prstDash")):
        ln.remove(old)
    etree.SubElement(ln, qn("a:prstDash"), val=dash)


def _title(title, text, size):
    frame = title.text_frame
    frame.text = text
    for paragraph in frame.paragraphs:
        paragraph.font.size = Pt(size)
        for run in paragraph.runs:
            run.font.size = Pt(size)


def _axes(chart, spec):
    has_neg = any(float(v) < 0 for s in spec.series for v in s.get("y", []))
    kind = spec.kind.lower()
    for axis, label, vertical in ((chart.category_axis, spec.xlabel, False),
                                  (chart.value_axis, spec.ylabel, True)):
        axis.major_tick_mark = XL_TICK_MARK.OUTSIDE
        axis.minor_tick_mark = XL_TICK_MARK.NONE
        axis.tick_labels.font.size = Pt(STYLE["tick_size"])
        axis.has_major_gridlines = vertical
        _stroke(axis.format.line, STYLE["spine_color"], STYLE["spine_linewidth"], "solid")
        cross_val = "autoZero" if (vertical and kind == "bar" and has_neg) else "min"
        for cross in axis._element.xpath("./c:crosses"):
            cross.set("val", cross_val)
        if not vertical and kind == "bar" and has_neg:
            tlp = axis._element.find(qn("c:tickLblPos"))
            if tlp is not None:
                tlp.set("val", "low")
        if vertical:
            _stroke(axis.major_gridlines.format.line, STYLE["grid_color"], STYLE["grid_linewidth"], "dash")
            if spec.ylim is not None:
                axis.minimum_scale, axis.maximum_scale = spec.ylim
        if label:
            _title(axis.axis_title, label, STYLE["label_size"])


def _cycle(key, i):
    values = STYLE[key]
    return values[i % len(values)]


def _series(series, s, i, kind, *, dense_bar: bool = False):
    color = s.get("color") or _cycle("series_palette", i)
    rgb = RGBColor.from_string(color.lstrip("#").upper())
    if kind == "bar":
        series.invert_if_negative = False
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = rgb
        series.format.line.fill.background()
        if s.get("show_values", True):
            series.data_labels.show_value = True
            series.data_labels.font.size = Pt(8.2 if dense_bar else 9.5)
        return

    style = s.get("linestyle", _cycle("series_linestyles", i) if kind == "line" else "none")
    if str(style).lower() == "none":
        series.format.line.fill.background()
    else:
        dash = _DASH.get(style, style if style in _DASH.values() else "solid")
        width = STYLE["hero_linewidth" if i == 0 else "baseline_linewidth"]
        _stroke(series.format.line, color, width, dash)
    symbol = s.get("marker") or _cycle("series_markers", i)
    marker = series.marker
    marker.style = XL_MARKER_STYLE[_MARKER.get(symbol, symbol).upper()]
    marker.size = round(STYLE["marker_size"])
    marker.format.fill.solid()
    marker.format.fill.fore_color.rgb = rgb
    marker.format.line.color.rgb = rgb
    if kind == "line":
        series.smooth = False


def add_native_chart(slide, spec: ChartSpec, left_in: float, top_in: float,
                     width_in: float, height_in: float):
    errors = validate_chart_spec(spec)
    if errors:
        raise ValueError("; ".join(errors))
    incompat = native_chart_incompatibilities(spec)
    if incompat:
        raise ValueError("; ".join(incompat))
    kind = spec.kind.lower()
    chart_type = _TYPES[kind]
    if kind == "scatter" and any(
        "linestyle" in s and str(s.get("linestyle", "none")).lower() != "none" for s in spec.series
    ):
        chart_type = XL_CHART_TYPE.XY_SCATTER_LINES
    shape = slide.shapes.add_chart(chart_type, Inches(left_in), Inches(top_in),
                                   Inches(width_in), Inches(height_in), _data(spec, kind))
    chart = shape.chart
    root = chart._chartSpace
    chart.font.size = Pt(STYLE["tick_size"])
    chart.has_title = bool(spec.title)
    if spec.title:
        _title(chart.chart_title, spec.title, STYLE["title_size"])
    _axes(chart, spec)
    n_cats = len(spec.series[0].get("x", spec.x)) if spec.series else 0
    dense_bar = kind == "bar" and len(spec.series) * n_cats >= 10
    if kind == "bar" and len(spec.series) >= 2 and chart.plots:
        chart.plots[0].overlap = -18
        chart.plots[0].gap_width = 80
    for i, (series, s) in enumerate(zip(chart.series, spec.series)):
        _series(series, s, i, kind, dense_bar=dense_bar)
    chart.has_legend = len(spec.series) > 1 or any(s.get("label") for s in spec.series)
    if chart.has_legend:
        chart.legend.position = XL_LEGEND_POSITION.TOP
        # OOXML <c:overlay val="0"/> reserves dedicated space so legend never covers top curves
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(STYLE["legend_size"])
    _frameless(root)
    for node in root.xpath("./c:chart/c:plotArea | ./c:chart/c:legend"):
        _frameless(node)
    _lock_fonts(root)
    return shape
