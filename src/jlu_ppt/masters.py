"""Build reusable, chapter-aware PowerPoint layouts without slide-level chrome."""

from __future__ import annotations

from copy import deepcopy
from pathlib import Path
from typing import Any
from uuid import NAMESPACE_URL, uuid5

from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.parts.slide import SlideLayoutPart
from pptx.shapes.autoshape import Shape
from pptx.util import Inches

from .brand import BrandRegistry
from .ooxml import add_rich_paragraph, remove_shape_shadow
from .schema import DeckMeta, DeckSpec
from .tokens import (
    ACADEMIC_RED, BG_TAB_INACTIVE, BG_WHITE, BORDER_GRAY, CHROME_LAYOUT,
    FONT_BODY_CN, FONT_BODY_EN, FONT_TITLE_CN, FONT_TITLE_EN, INK_BLACK,
    INK_MUTED, JLU_BLUE, SLIDE_HEIGHT_IN, SLIDE_WIDTH_IN,
)


def _theme(master):
    part = master.part.part_related_by(RT.THEME)
    root = etree.fromstring(part.blob)
    scheme = root.find(".//" + qn("a:clrScheme"))
    for key, color in {
        "accent1": JLU_BLUE, "accent2": ACADEMIC_RED, "dk1": INK_BLACK,
        "dk2": "#0F2D66", "lt1": BG_WHITE, "lt2": "#F8FAFC",
    }.items():
        slot = scheme.find(qn("a:" + key))
        slot.clear()
        etree.SubElement(slot, qn("a:srgbClr"), val=color.lstrip("#"))
    for role, latin, ea in (("majorFont", FONT_TITLE_EN, FONT_TITLE_CN),
                            ("minorFont", FONT_BODY_EN, FONT_BODY_CN)):
        font = root.find(".//" + qn("a:" + role))
        font.find(qn("a:latin")).set("typeface", latin)
        font.find(qn("a:ea")).set("typeface", ea)
        for hans in font.findall(qn("a:font") + "[@script='Hans']"):
            hans.set("typeface", ea)
    part.blob = etree.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True)


def _new_layout(master, name):
    base = master.slide_layouts[6].part
    root = deepcopy(base._element)
    root.cSld.set("name", name)
    # Keep the group transform, discard latent footer/date placeholders and creation IDs.
    tree = root.spTree
    del tree[2:]
    for ext in root.cSld.findall(qn("p:extLst")):
        root.cSld.remove(ext)
    package = base.package
    uri = package.next_partname("/ppt/slideLayouts/slideLayout%d.xml")
    part = SlideLayoutPart(uri, base.content_type, package, root)
    part.relate_to(master.part, RT.SLIDE_MASTER)
    rid = master.part.relate_to(part, RT.SLIDE_LAYOUT)
    ids = master._element.sldLayoutIdLst
    next_id = max(int(node.get("id")) for node in ids) + 1
    etree.SubElement(ids, qn("p:sldLayoutId"), {"id": str(next_id), qn("r:id"): rid})
    return part.slide_layout


def _box(layout, name, x, y, w, h, fill=None, text="", size=11, color=INK_BLACK,
         bold=False, align="center"):
    tree = layout._element.spTree
    node = tree.add_autoshape(layout.shapes._next_shape_id, name, "rect",
                              Inches(x), Inches(y), Inches(w), Inches(h))
    shape = Shape(node, layout.shapes)
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(fill.lstrip("#"))
    else:
        shape.fill.background()
    shape.line.fill.background()
    remove_shape_shadow(shape)
    if not text:
        node.remove(node.txBody)
        return
    tf = shape.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.04 if name.startswith("tab_") else 0)
    tf.margin_top = tf.margin_bottom = 0
    p = add_rich_paragraph(tf, text, font_size_pt=size, color_hex=color, bold=bold,
                           align=align, first_paragraph=True, space_after_pt=0, line_spacing=1)
    if name == "page":
        run = p.runs[0]._r
        run.tag = qn("a:fld")
        run.set("type", "slidenum")
        run.set("id", "{" + str(uuid5(NAMESPACE_URL, str(layout.part.partname))).upper() + "}")


def _chrome(layout, spec, brand, active):
    theme = spec.meta.theme
    defense = theme == "defense"
    college = theme != "academic" and spec.meta.show_college_brand
    chrome = CHROME_LAYOUT[theme]
    mx = chrome["margin_x"]

    def picture(key, x, y, h):
        asset = brand.get(key)
        image, rid = layout.part.get_or_add_image_part(str(asset.path))
        width, height = image.image.size
        w = h * width / height
        layout._element.spTree.add_pic(layout.shapes._next_shape_id, key, key, rid,
                                        Inches(x), Inches(y), Inches(w), Inches(h))
        return w

    if theme == "academic":
        _box(layout, "event", mx, 0.16, 3.0, 0.52, text=spec.meta.event_label,
             size=10, color=INK_MUTED, align="left")
    else:
        x = mx + picture("emblem_blue", mx, 0.16, 0.56 if defense else 0.52) + 0.10
        w = picture("wordmark_black" if defense else "wordmark_blue", x, 0.16,
                    0.36 if defense else 0.34)
        _box(layout, "university", x, 0.54 if defense else 0.52, w, 0.22 if defense else 0.20,
             text="JILIN UNIVERSITY", size=7.5 if defense else 7,
             color=INK_BLACK if defense else JLU_BLUE, bold=True)

    width = SLIDE_WIDTH_IN - 2 * mx
    _box(layout, "header", mx, chrome["header_line_y"], width, 0.032 if defense else 0.022, JLU_BLUE)
    _box(layout, "footer", mx, chrome["footer_line_y"], width, 0.028 if defense else 0.018,
         JLU_BLUE if defense else BORDER_GRAY)
    if spec.sections:
        nav = (8.45 if college else 11.40) if defense else (7.98 if college else 11.10)
        gap = 0.14 if defense else 0.12
        n = len(spec.sections)
        w = (nav - gap * (n - 1)) / n
        for i, section in enumerate(spec.sections):
            on = i == active
            _box(layout, f"tab_{i}", mx + i * (w + gap), 6.90 if defense else 6.95,
                 w, 0.42 if defense else 0.38, JLU_BLUE if on else BG_TAB_INACTIVE,
                 section if defense else f"{i + 1:02d} {section}", 11 if defense else 10.5,
                 BG_WHITE if on else "#475569", on)

    page_x = 12.26 if defense else SLIDE_WIDTH_IN - mx - 0.78
    if college:
        x = 9.22 if defense else 8.94
        start = x + picture("college_emblem", x, 6.89 if defense else 6.935, 0.44 if defense else 0.41)
        h = 0.31 if defense else 0.30
        w = h * brand.get("college_wordmark").aspect_ratio
        picture("college_wordmark", start + max(0.08, (page_x - start - w) / 2),
                6.955 if defense else 6.99, h)
    if defense:
        _box(layout, "page", page_x, 6.79, SLIDE_WIDTH_IN - page_x, 0.71,
             ACADEMIC_RED, "1", 15, BG_WHITE, True)
    else:
        page_color = ACADEMIC_RED if theme == "seminar" else JLU_BLUE
        page_size = 12.0 if theme == "seminar" else 11.5
        _box(layout, "page", page_x, 6.95, 0.78, 0.38, None, "1", page_size, page_color, True, "right")


def build_theme_presentation(spec: DeckSpec, brand: BrandRegistry) -> tuple[Presentation, dict[str, Any]]:
    if spec.meta.theme not in CHROME_LAYOUT or len(spec.sections) > 8:
        raise ValueError("Expected a supported theme and at most 8 sections")
    prs = Presentation()
    prs.core_properties.author = ""
    prs.core_properties.last_modified_by = ""
    prs.core_properties.comments = ""
    prs.slide_width, prs.slide_height = Inches(SLIDE_WIDTH_IN), Inches(SLIDE_HEIGHT_IN)
    master = prs.slide_master
    _theme(master)
    layouts = {name: _new_layout(master, name) for name in ("cover", "toc", "closing")}
    for idx in (None, *range(len(spec.sections))):
        name = "body_default" if idx is None else f"body_sec_{idx}"
        layouts[name] = _new_layout(master, name)
        _chrome(layouts[name], spec, brand, idx)
    return prs, layouts


def export_master_template(theme: str, out_path: str | Path, brand: BrandRegistry, *,
                           sections: list[str] | None = None, event_label: str = "学术汇报",
                           show_college_brand: bool = True) -> Path:
    meta = DeckMeta(title=event_label, theme=theme, event_label=event_label,
                    show_college_brand=show_college_brand)
    prs, _ = build_theme_presentation(DeckSpec(meta, sections or [], []), brand)
    path = Path(out_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(path))
    return path
