"""PowerPoint-native editable academic diagram builders and local inset-zoom callouts.

Draws technical roadmaps, dual-domain closed loops, and block flows directly as editable
PowerPoint shapes, native connectors with arrowheads, and EA-font-locked rich text so
users can double-click any box or arrow in WPS/PowerPoint to revise text or styling.
"""

from __future__ import annotations

import math
import re
from pathlib import Path
from typing import Any

from lxml import etree
from PIL import Image
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Inches, Pt

from .ooxml import A_NS, add_rich_paragraph, remove_shape_shadow, set_shape_border
from .schema import DiagramSpec, FrameworkLayer, InsetZoomSpec, strip_emphasis_markup
from .tokens import (
    ACADEMIC_RED,
    BG_SUBTLE,
    BG_WHITE,
    BORDER_BLUE,
    BORDER_GRAY,
    FONT_BODY_CN,
    FONT_BODY_EN,
    FONT_TITLE_CN,
    FONT_TITLE_EN,
    INK_BLACK,
    INK_BODY,
    INK_MUTED,
    JLU_BLUE,
    JLU_NAVY,
    JLU_SOFT_BLUE,
    hex_to_rgb_tuple,
)

SCHEMATIC_SLATE_HEADER: str = "#243B61"
SCHEMATIC_SLATE_EDGE: str = "#475569"
SCHEMATIC_SLATE_FILL: str = "#F8FAFC"
SCHEMATIC_SLATE_SUB: str = "#334155"

_A = f"{{{A_NS}}}"

_INLINE_LATEX_SYMBOLS: tuple[tuple[str, str], ...] = (
    (r"\lambda", "λ"),
    (r"\theta", "θ"),
    (r"\alpha", "α"),
    (r"\beta", "β"),
    (r"\gamma", "γ"),
    (r"\delta", "δ"),
    (r"\epsilon", "ε"),
    (r"\varepsilon", "ε"),
    (r"\xi", "ξ"),
    (r"\pi", "π"),
    (r"\rho", "ρ"),
    (r"\sigma", "σ"),
    (r"\omega", "ω"),
    (r"\Phi", "Φ"),
    (r"\Delta", "Δ"),
    (r"\nabla", "∇"),
    (r"\leq", "≤"),
    (r"\le", "≤"),
    (r"\geq", "≥"),
    (r"\ge", "≥"),
    (r"\neq", "≠"),
    (r"\approx", "≈"),
    (r"\to", "→"),
    (r"\rightarrow", "→"),
    (r"\infty", "∞"),
    (r"\times", "×"),
    (r"\cdot", "·"),
    (r"\|", "‖"),
    (r"\,", " "),
)

_DOLLAR_MATH_RE = re.compile(r"\$([^$]+)\$")
_SINGLE_SCRIPT_RE = re.compile(r"([_^])([A-Za-z0-9])(?![{])")


def _rgb(hex_color: str) -> RGBColor:
    return RGBColor(*hex_to_rgb_tuple(hex_color))


def _latex_inline_to_rich(text: str) -> str:
    """Convert inline $...$ LaTeX snippets into native PPTX rich-text with _{sub}/^{sup}."""
    if "$" not in text:
        return text

    def _convert_expr(match: re.Match[str]) -> str:
        expr = match.group(1)
        expr = re.sub(r"\\(?:mathrm|text|mathbf)\{([^{}]+)\}", r"\1", expr)
        for src, dst in _INLINE_LATEX_SYMBOLS:
            expr = expr.replace(src, dst)
        expr = _SINGLE_SCRIPT_RE.sub(r"\1{\2}", expr)
        expr = expr.replace(" - ", " − ")
        return expr

    return _DOLLAR_MATH_RE.sub(_convert_expr, text)


def _add_box(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    *,
    fill_hex: str | None = BG_WHITE,
    border_hex: str | None = JLU_BLUE,
    border_pt: float = 1.0,
    dash: str | None = None,
    name: str | None = None,
):
    shp = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    if name:
        shp.name = name
    if fill_hex is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(fill_hex)
    set_shape_border(shp, border_hex, width_pt=border_pt, dash=dash)
    remove_shape_shadow(shp)
    return shp


def _add_text_box(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    text: str,
    *,
    font_size_pt: float = 11.5,
    color_hex: str = INK_BLACK,
    ea_font: str = FONT_BODY_CN,
    latin_font: str = FONT_BODY_EN,
    bold: bool = False,
    align: str = "center",
    line_spacing: float = 1.15,
    fill_hex: str | None = None,
    border_hex: str | None = None,
    border_pt: float = 1.0,
    dash: str | None = None,
    margin_lr: float = 0.05,
    margin_tb: float = 0.03,
    name: str | None = None,
):
    if fill_hex is None and border_hex is None:
        shp = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
        if name:
            shp.name = name
    else:
        shp = _add_box(
            slide,
            left,
            top,
            width,
            height,
            fill_hex=fill_hex,
            border_hex=border_hex,
            border_pt=border_pt,
            dash=dash,
            name=name,
        )
    tf = shp.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(margin_lr)
    tf.margin_right = Inches(margin_lr)
    tf.margin_top = Inches(margin_tb)
    tf.margin_bottom = Inches(margin_tb)
    rich_text = _latex_inline_to_rich(text)
    add_rich_paragraph(
        tf,
        rich_text,
        font_size_pt=font_size_pt,
        color_hex=color_hex,
        ea_font=ea_font,
        latin_font=latin_font,
        bold=bold,
        align=align,
        line_spacing=line_spacing,
        space_after_pt=0.0,
        first_paragraph=True,
    )
    return shp


def _add_connector(
    slide,
    x1: float,
    y1: float,
    x2: float,
    y2: float,
    *,
    color_hex: str = JLU_BLUE,
    width_pt: float = 1.25,
    dash: str | None = None,
    arrow_end: bool = True,
    arrow_start: bool = False,
    name: str | None = None,
):
    """Add a native PowerPoint straight connector with optional triangle arrowheads."""
    conn = slide.shapes.add_connector(
        MSO_CONNECTOR.STRAIGHT,
        Inches(x1),
        Inches(y1),
        Inches(x2),
        Inches(y2),
    )
    if name:
        conn.name = name
    set_shape_border(conn, color_hex, width_pt=width_pt, dash=dash)
    remove_shape_shadow(conn)
    ln = conn._element.spPr.find(_A + "ln")
    if ln is not None:
        if arrow_start:
            etree.SubElement(ln, _A + "headEnd", type="triangle", w="med", len="med")
        if arrow_end:
            etree.SubElement(ln, _A + "tailEnd", type="triangle", w="med", len="med")
    return conn


def _fit_font_size(text: str, width_in: float, height_in: float, base_pt: float, *, min_pt: float = 11.0) -> float:
    """Choose the largest readable font size in [min_pt, base_pt] that fits without overflow."""
    plain = strip_emphasis_markup(_latex_inline_to_rich(text))
    if not plain.strip():
        return base_pt
    usable_w_pt = max(24.0, (width_in - 0.12) * 72.0)
    usable_h_pt = max(14.0, (height_in - 0.06) * 72.0)
    units = sum(0.55 if c.isascii() else 1.0 for c in plain)
    fs = float(base_pt)
    while fs > min_pt + 0.01:
        chars_per_line = max(1.0, usable_w_pt / (fs * 1.04))
        lines = max(1, int((units / chars_per_line) + 0.999))
        if lines * fs * 1.28 <= usable_h_pt * 1.08:
            return round(fs, 1)
        fs = max(min_pt, fs - 0.5)
    return min_pt


def add_native_roadmap(
    slide,
    layers: list[FrameworkLayer],
    left: float,
    top: float,
    width: float,
    height: float,
    *,
    side_label: str = "",
) -> list[Any]:
    """Build the 3-column NSFC academic technical roadmap as 100% editable native PPTX shapes."""
    if not layers:
        raise ValueError("roadmap requires at least 1 layer")
    n = len(layers)
    has_methods = any(fl.methods or fl.side_note for fl in layers)

    created: list[Any] = []
    usable_top = top
    usable_h = height
    if side_label.strip():
        badge_w = min(2.20, max(1.45, len(side_label.strip()) * 0.24 + 0.36))
        created.append(
            _add_text_box(
                slide,
                left + 0.04,
                top,
                badge_w,
                0.32,
                side_label.strip(),
                font_size_pt=11.0,
                color_hex=BG_WHITE,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                fill_hex=JLU_BLUE,
                border_hex=None,
                name="roadmap_side_badge",
            )
        )
        usable_top = top + 0.40
        usable_h = height - 0.40

    # Three-column horizontal proportions matching diagrams.py:render_roadmap
    stage_w = max(1.18, min(1.55, width * 0.125))
    gap_lm = max(0.22, min(0.32, width * 0.026))
    if has_methods:
        gap_mr = max(0.46, min(0.68, width * 0.052))
        meth_w = max(1.70, min(2.25, width * 0.175))
    else:
        gap_mr = 0.0
        meth_w = 0.0

    stage_x0 = left
    mid_x0 = stage_x0 + stage_w + gap_lm
    mid_w = width - stage_w - gap_lm - gap_mr - meth_w
    mid_x1 = mid_x0 + mid_w
    meth_x0 = mid_x1 + gap_mr

    row_gap = max(0.14, min(0.24, usable_h * 0.042))
    row_weights = [1.30 if fl.parent else 0.88 for fl in layers]
    total_avail_h = usable_h - row_gap * max(n - 1, 0)
    weight_sum = sum(row_weights)
    row_heights = [total_avail_h * (w / weight_sum) for w in row_weights]

    stage_centers: list[tuple[float, float, float]] = []  # (y_top, y_bot, y_mid)
    cursor_y = usable_top

    for idx, (fl, rh) in enumerate(zip(layers, row_heights)):
        y_top = cursor_y
        y_bot = y_top + rh
        y_mid = (y_top + y_bot) / 2.0
        cursor_y = y_bot + row_gap

        accent = ACADEMIC_RED if fl.highlight else JLU_BLUE
        label_h = min(0.44, rh * 0.60)
        label_y = y_mid - label_h / 2.0
        stage_centers.append((label_y, label_y + label_h, y_mid))

        # 1. Left stage label (editable text box)
        st_fs = _fit_font_size(fl.label, stage_w, label_h, 13.0 if n <= 4 else 11.5)
        created.append(
            _add_text_box(
                slide,
                stage_x0,
                label_y,
                stage_w,
                label_h,
                fl.label,
                font_size_pt=st_fs,
                color_hex=ACADEMIC_RED if fl.highlight else JLU_NAVY,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="center",
                margin_lr=0.03,
                margin_tb=0.02,
                name=f"roadmap_stage_{idx + 1}",
            )
        )

        # 2. Middle dashed stage container (background frame: non-text rectangle)
        created.append(
            _add_box(
                slide,
                mid_x0,
                y_top,
                mid_w,
                rh,
                fill_hex=None,
                border_hex=ACADEMIC_RED if fl.highlight else "#64748B",
                border_pt=1.05,
                dash="dash",
                name=f"bg_roadmap_group_{idx + 1}",
            )
        )

        nodes = fl.nodes or [fl.label]
        n_nodes = len(nodes)
        inner_pad_x = min(0.24, mid_w * 0.03)
        inner_pad_y = min(0.11, rh * 0.09)
        node_gap = min(0.22, max(0.10, (mid_w - 2 * inner_pad_x) * 0.025))

        if fl.parent:
            parent_h = min(0.40, rh * 0.30)
            child_h = min(0.42, rh * 0.32)
            stem_gap = max(0.16, rh - 2 * inner_pad_y - parent_h - child_h)
            parent_y = y_top + inner_pad_y
            child_y = parent_y + parent_h + stem_gap

            parent_w = min(mid_w * 0.72, max(mid_w * 0.48, len(fl.parent) * 0.20 + 0.65))
            parent_x = mid_x0 + (mid_w - parent_w) / 2.0
            p_fs = _fit_font_size(fl.parent, parent_w, parent_h, 12.0 if n <= 4 else 11.0)
            created.append(
                _add_text_box(
                    slide,
                    parent_x,
                    parent_y,
                    parent_w,
                    parent_h,
                    fl.parent,
                    font_size_pt=p_fs,
                    color_hex=ACADEMIC_RED if fl.highlight else JLU_NAVY,
                    ea_font=FONT_TITLE_CN,
                    latin_font=FONT_TITLE_EN,
                    bold=True,
                    fill_hex="#FDF2F2" if fl.highlight else JLU_SOFT_BLUE,
                    border_hex=accent,
                    border_pt=1.05,
                    name=f"roadmap_parent_{idx + 1}",
                )
            )

            avail_w = mid_w - 2 * inner_pad_x
            cw = (avail_w - node_gap * max(n_nodes - 1, 0)) / max(n_nodes, 1)
            child_centers_x: list[float] = []
            for j, nd in enumerate(nodes):
                cx = mid_x0 + inner_pad_x + j * (cw + node_gap)
                child_centers_x.append(cx + cw / 2.0)
                nd_fs = _fit_font_size(nd, cw, child_h, 11.5 if n <= 4 else 11.0)
                created.append(
                    _add_text_box(
                        slide,
                        cx,
                        child_y,
                        cw,
                        child_h,
                        nd,
                        font_size_pt=nd_fs,
                        color_hex=INK_BLACK,
                        fill_hex=BG_WHITE,
                        border_hex=accent,
                        border_pt=1.0,
                        name=f"roadmap_node_{idx + 1}_{j + 1}",
                    )
                )

            # Orthogonal tree connectors from parent down to children
            p_cx = parent_x + parent_w / 2.0
            bus_y = parent_y + parent_h + stem_gap * 0.45
            created.append(
                _add_connector(
                    slide,
                    p_cx,
                    parent_y + parent_h,
                    p_cx,
                    bus_y,
                    color_hex=accent,
                    width_pt=1.1,
                    arrow_end=False,
                )
            )
            if n_nodes > 1:
                created.append(
                    _add_connector(
                        slide,
                        child_centers_x[0],
                        bus_y,
                        child_centers_x[-1],
                        bus_y,
                        color_hex=accent,
                        width_pt=1.1,
                        arrow_end=False,
                    )
                )
            for cx_mid in child_centers_x:
                created.append(
                    _add_connector(
                        slide,
                        cx_mid,
                        bus_y,
                        cx_mid,
                        child_y,
                        color_hex=accent,
                        width_pt=1.1,
                        arrow_end=True,
                    )
                )
        else:
            box_h = min(0.46, rh - 2 * inner_pad_y)
            box_y = y_mid - box_h / 2.0
            avail_w = mid_w - 2 * inner_pad_x
            cw = (avail_w - node_gap * max(n_nodes - 1, 0)) / max(n_nodes, 1)
            for j, nd in enumerate(nodes):
                cx = mid_x0 + inner_pad_x + j * (cw + node_gap)
                nd_fs = _fit_font_size(nd, cw, box_h, 11.5 if n <= 4 else 11.0)
                created.append(
                    _add_text_box(
                        slide,
                        cx,
                        box_y,
                        cw,
                        box_h,
                        nd,
                        font_size_pt=nd_fs,
                        color_hex=INK_BLACK,
                        fill_hex=BG_WHITE,
                        border_hex=accent,
                        border_pt=1.0,
                        name=f"roadmap_node_{idx + 1}_{j + 1}",
                    )
                )

        # 3. Right supporting methods + collector arrows pointing left
        methods = list(fl.methods) if fl.methods else ([fl.side_note] if fl.side_note else [])
        if has_methods and methods:
            m_count = len(methods)
            if m_count == 1:
                mh = min(0.46, rh * 0.68)
                my = y_mid - mh / 2.0
                m_fs = _fit_font_size(methods[0], meth_w, mh, 11.5 if n <= 4 else 11.0)
                created.append(
                    _add_text_box(
                        slide,
                        meth_x0,
                        my,
                        meth_w,
                        mh,
                        methods[0],
                        font_size_pt=m_fs,
                        color_hex=INK_BODY,
                        fill_hex=BG_SUBTLE,
                        border_hex="#64748B",
                        border_pt=0.95,
                        name=f"roadmap_method_{idx + 1}_1",
                    )
                )
                created.append(
                    _add_connector(
                        slide,
                        meth_x0,
                        y_mid,
                        mid_x1,
                        y_mid,
                        color_hex="#475569",
                        width_pt=1.1,
                        arrow_end=True,
                    )
                )
            else:
                mgap = min(0.10, rh * 0.08)
                mh = min(0.40, (rh - 0.06 - mgap * (m_count - 1)) / m_count)
                total_mh = m_count * mh + (m_count - 1) * mgap
                m_top = y_mid - total_mh / 2.0
                bus_x = mid_x1 + gap_mr * 0.50
                ys_mid: list[float] = []
                for k, m_text in enumerate(methods):
                    my = m_top + k * (mh + mgap)
                    mym = my + mh / 2.0
                    ys_mid.append(mym)
                    m_fs = _fit_font_size(m_text, meth_w, mh, 11.0)
                    created.append(
                        _add_text_box(
                            slide,
                            meth_x0,
                            my,
                            meth_w,
                            mh,
                            m_text,
                            font_size_pt=m_fs,
                            color_hex=INK_BODY,
                            fill_hex=BG_SUBTLE,
                            border_hex="#64748B",
                            border_pt=0.95,
                            name=f"roadmap_method_{idx + 1}_{k + 1}",
                        )
                    )
                    created.append(
                        _add_connector(
                            slide,
                            meth_x0,
                            mym,
                            bus_x,
                            mym,
                            color_hex="#475569",
                            width_pt=1.1,
                            arrow_end=False,
                        )
                    )
                created.append(
                    _add_connector(
                        slide,
                        bus_x,
                        ys_mid[0],
                        bus_x,
                        ys_mid[-1],
                        color_hex="#475569",
                        width_pt=1.1,
                        arrow_end=False,
                    )
                )
                created.append(
                    _add_connector(
                        slide,
                        bus_x,
                        y_mid,
                        mid_x1,
                        y_mid,
                        color_hex="#475569",
                        width_pt=1.1,
                        arrow_end=True,
                    )
                )

    # Vertical downward progression arrows along the left stage spine
    spine_x = stage_x0 + stage_w / 2.0
    for idx in range(len(stage_centers) - 1):
        _, y_bot_curr, _ = stage_centers[idx]
        y_top_next, _, _ = stage_centers[idx + 1]
        if y_top_next - y_bot_curr > 0.06:
            created.append(
                _add_connector(
                    slide,
                    spine_x,
                    y_bot_curr + 0.04,
                    spine_x,
                    y_top_next - 0.04,
                    color_hex=JLU_BLUE,
                    width_pt=1.3,
                    arrow_end=True,
                )
            )
    return created


def add_native_block_flow(
    slide,
    cfg: dict[str, Any],
    left: float,
    top: float,
    width: float,
    height: float,
) -> list[Any]:
    """Build a horizontal multi-step academic block flow using native editable PPTX shapes."""
    blocks = cfg.get("blocks") or []
    if not blocks:
        raise ValueError("block_flow requires a non-empty 'blocks' list")
    feedback = str(cfg.get("feedback") or cfg.get("feedback_label") or "").strip()
    n = len(blocks)

    created: list[Any] = []
    gap = min(0.36, max(0.20, width * 0.032))
    bw = (width - gap * max(n - 1, 0)) / n
    fb_reserve = 0.62 if feedback else 0.0

    # Size card height tightly to actual block content (never stretching 2-line boxes to 4+ inches!)
    chars_per_line = max(8.0, (bw - 0.28) * 5.2)
    max_lines = 0
    prepared: list[tuple[dict[str, Any], str, str, bool]] = []
    for idx, blk in enumerate(blocks):
        title = str(blk.get("title", f"步骤 {idx + 1}"))
        raw_items = blk.get("items")
        is_list = isinstance(raw_items, list) and bool(raw_items)
        if is_list:
            lines = [str(x).strip() for x in raw_items if str(x).strip()]
            body = "\n".join(x if x.startswith(("•", "▪", "-", "—")) else f"•  {x}" for x in lines)
            est = sum(max(1, math.ceil((len(strip_emphasis_markup(x)) + 2) / chars_per_line)) for x in lines)
        else:
            body = str(blk.get("body", "")).strip()
            est = (
                sum(max(1, math.ceil(len(strip_emphasis_markup(ln)) / chars_per_line)) for ln in body.splitlines() if ln.strip())
                if body
                else 0
            )
        max_lines = max(max_lines, est)
        prepared.append((blk, title, body, is_list))

    avail_box_h = max(0.95, height - fb_reserve)
    if max_lines > 0:
        ideal_h = 0.56 + max(2, max_lines) * 0.36 + 0.38
        box_h = min(avail_box_h, max(1.48, min(2.62, ideal_h)))
    else:
        box_h = min(avail_box_h, max(0.95, min(1.32, avail_box_h * 0.45)))

    total_h = box_h + fb_reserve
    box_y = top + max(0.0, (height - total_h) / 2.0)

    centers_x: list[float] = []
    for idx, (blk, title, body, is_list) in enumerate(prepared):
        bx = left + idx * (bw + gap)
        centers_x.append(bx + bw / 2.0)
        hl = bool(blk.get("highlight", False))
        accent = ACADEMIC_RED if hl else JLU_BLUE
        bg = "#FDF2F2" if hl else (JLU_SOFT_BLUE if idx == 0 else BG_WHITE)

        # Outer card (non-text backing frame) + crisp top accent strip + header + body
        created.append(
            _add_box(
                slide,
                bx,
                box_y,
                bw,
                box_h,
                fill_hex=bg,
                border_hex=accent if hl else BORDER_GRAY,
                border_pt=1.15 if hl else 1.0,
                name=f"bg_flow_card_{idx + 1}",
            )
        )
        accent_h = 0.055
        created.append(
            _add_box(
                slide,
                bx,
                box_y,
                bw,
                accent_h,
                fill_hex=accent,
                border_hex=None,
                name=f"bg_flow_accent_{idx + 1}",
            )
        )
        hdr_h = min(0.46, box_h * 0.30) if body else (box_h - accent_h)
        created.append(
            _add_text_box(
                slide,
                bx + 0.08,
                box_y + accent_h + (0.04 if body else 0.0),
                bw - 0.16,
                hdr_h - (0.04 if body else 0.0),
                title,
                font_size_pt=_fit_font_size(title, bw - 0.16, hdr_h, 13.0 if n <= 5 else 11.5),
                color_hex=ACADEMIC_RED if hl else JLU_NAVY,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="center",
                name=f"flow_title_{idx + 1}",
            )
        )
        if body:
            div_y = box_y + accent_h + hdr_h + 0.02
            created.append(
                _add_box(
                    slide,
                    bx + 0.16,
                    div_y,
                    bw - 0.32,
                    0.014,
                    fill_hex="#F5C6C6" if hl else BORDER_BLUE,
                    border_hex=None,
                    name=f"bg_flow_sep_{idx + 1}",
                )
            )
            body_top = div_y + 0.06
            body_h = max(0.36, box_y + box_h - body_top - 0.10)
            created.append(
                _add_text_box(
                    slide,
                    bx + 0.12,
                    body_top,
                    bw - 0.24,
                    body_h,
                    body,
                    font_size_pt=_fit_font_size(body, bw - 0.24, body_h, 12.0 if n <= 4 else 11.0),
                    color_hex=INK_BODY,
                    align="left" if is_list else "center",
                    line_spacing=1.30,
                    name=f"flow_body_{idx + 1}",
                )
            )
        if idx < n - 1:
            created.append(
                _add_connector(
                    slide,
                    bx + bw + 0.03,
                    box_y + box_h / 2.0,
                    bx + bw + gap - 0.03,
                    box_y + box_h / 2.0,
                    color_hex=JLU_BLUE,
                    width_pt=1.4,
                    arrow_end=True,
                )
            )

    if feedback and n >= 2:
        fb_y = box_y + box_h + 0.24
        x_start = centers_x[-1]
        x_end = centers_x[0]
        created.append(
            _add_connector(
                slide,
                x_start,
                box_y + box_h,
                x_start,
                fb_y,
                color_hex=SCHEMATIC_SLATE_EDGE,
                width_pt=1.2,
                dash="dot",
                arrow_end=False,
            )
        )
        created.append(
            _add_connector(
                slide,
                x_start,
                fb_y,
                x_end,
                fb_y,
                color_hex=SCHEMATIC_SLATE_EDGE,
                width_pt=1.2,
                dash="dot",
                arrow_end=False,
            )
        )
        created.append(
            _add_connector(
                slide,
                x_end,
                fb_y,
                x_end,
                box_y + box_h,
                color_hex=SCHEMATIC_SLATE_EDGE,
                width_pt=1.2,
                dash="dot",
                arrow_end=True,
            )
        )
        fb_w = min(width * 0.65, max(2.2, len(feedback) * 0.19 + 0.40))
        created.append(
            _add_text_box(
                slide,
                left + (width - fb_w) / 2.0,
                fb_y + 0.03,
                fb_w,
                0.28,
                feedback,
                font_size_pt=11.0,
                color_hex=SCHEMATIC_SLATE_SUB,
                bold=True,
                align="center",
                name="flow_feedback_label",
            )
        )
    return created


def add_native_dual_loop(
    slide,
    cfg: dict[str, Any],
    left: float,
    top: float,
    width: float,
    height: float,
) -> list[Any]:
    """Build a dual-domain interactive closed loop (JLU Blue + Deep Slate) as native PPTX shapes."""
    created: list[Any] = []
    conv_label = str(cfg.get("convergence_label", "")).strip()
    conv_h = 0.34 if conv_label else 0.0
    body_h = height - conv_h - (0.08 if conv_label else 0.0)

    dom_w = width * 0.345
    mid_w = width - 2 * dom_w
    left_x0 = left
    right_x0 = left + dom_w + mid_w

    def _draw_domain(x0: float, prefix: str, accent: str, fill_bg: str, sub_color: str, tag: str) -> None:
        title = str(cfg.get(f"{prefix}_title", ""))
        subtitle = str(cfg.get(f"{prefix}_subtitle", ""))
        items = [str(it) for it in (cfg.get(f"{prefix}_items") or [])]
        badge = str(cfg.get(f"{prefix}_badge", "")).strip()

        created.append(
            _add_box(
                slide,
                x0,
                top,
                dom_w,
                body_h,
                fill_hex=fill_bg,
                border_hex=accent,
                border_pt=1.25,
                name=f"bg_dual_{tag}_frame",
            )
        )
        hdr_h = min(0.42, body_h * 0.20)
        created.append(
            _add_text_box(
                slide,
                x0,
                top,
                dom_w,
                hdr_h,
                title,
                font_size_pt=_fit_font_size(title, dom_w, hdr_h, 12.5),
                color_hex=BG_WHITE,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                fill_hex=accent,
                border_hex=None,
                name=f"dual_{tag}_header",
            )
        )
        badge_h = 0.28 if badge else 0.0
        inner_top = top + hdr_h + 0.06
        inner_h = body_h - hdr_h - badge_h - (0.14 if badge else 0.10)

        # Single crisp editable text frame inside domain box for subtitle + items (prevents sub-box overlap!)
        tb = slide.shapes.add_textbox(
            Inches(x0 + 0.10),
            Inches(inner_top),
            Inches(dom_w - 0.20),
            Inches(max(0.50, inner_h)),
        )
        tb.name = f"dual_{tag}_content"
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.04)
        tf.margin_right = Inches(0.04)
        tf.margin_top = Inches(0.02)
        tf.margin_bottom = Inches(0.02)
        first = True
        if subtitle:
            add_rich_paragraph(
                tf,
                _latex_inline_to_rich(subtitle),
                font_size_pt=11.0,
                color_hex=sub_color,
                bold=True,
                align="center",
                line_spacing=1.18,
                space_after_pt=4.0 if items else 0.0,
                first_paragraph=True,
            )
            first = False
        for i_idx, item in enumerate(items):
            add_rich_paragraph(
                tf,
                "• " + _latex_inline_to_rich(item),
                font_size_pt=11.0,
                color_hex=INK_BODY,
                align="left",
                line_spacing=1.2,
                space_after_pt=2.0 if i_idx < len(items) - 1 else 0.0,
                first_paragraph=first,
            )
            first = False
        created.append(tb)

        if badge:
            created.append(
                _add_text_box(
                    slide,
                    x0 + 0.12,
                    top + body_h - badge_h - 0.05,
                    dom_w - 0.24,
                    badge_h,
                    badge,
                    font_size_pt=11.0,
                    color_hex=INK_MUTED,
                    bold=True,
                    align="center",
                    name=f"dual_{tag}_badge",
                )
            )

    _draw_domain(left_x0, "left", JLU_BLUE, JLU_SOFT_BLUE, JLU_NAVY, "left")
    _draw_domain(right_x0, "right", SCHEMATIC_SLATE_HEADER, SCHEMATIC_SLATE_FILL, SCHEMATIC_SLATE_SUB, "right")

    # Center bidirectional signal arrows & badge
    ax0 = left_x0 + dom_w + 0.08
    ax1 = right_x0 - 0.08
    top_arrow_y = top + body_h * 0.28
    mid_badge_y = top + body_h * 0.50
    bot_arrow_y = top + body_h * 0.76

    top_lbl = str(cfg.get("top_arrow_label", "")).strip()
    if top_lbl:
        created.append(
            _add_text_box(
                slide,
                ax0,
                top_arrow_y - 0.34,
                ax1 - ax0,
                0.30,
                top_lbl,
                font_size_pt=11.0,
                color_hex=JLU_NAVY,
                bold=True,
                align="center",
                name="dual_top_arrow_label",
            )
        )
    created.append(_add_connector(slide, ax0, top_arrow_y, ax1, top_arrow_y, color_hex=JLU_BLUE, width_pt=1.8, arrow_end=True))

    center_badge = str(cfg.get("center_badge", "")).strip()
    if center_badge:
        cb_w = min(ax1 - ax0 - 0.12, max(1.80, len(center_badge) * 0.19 + 0.30))
        created.append(
            _add_text_box(
                slide,
                (ax0 + ax1 - cb_w) / 2.0,
                mid_badge_y - 0.18,
                cb_w,
                0.36,
                center_badge,
                font_size_pt=11.0,
                color_hex=INK_BLACK,
                bold=True,
                fill_hex=BG_SUBTLE,
                border_hex=BORDER_BLUE,
                border_pt=0.95,
                name="dual_center_badge",
            )
        )

    created.append(
        _add_connector(
            slide,
            ax1,
            bot_arrow_y,
            ax0,
            bot_arrow_y,
            color_hex=SCHEMATIC_SLATE_HEADER,
            width_pt=1.8,
            arrow_end=True,
        )
    )
    bot_lbl = str(cfg.get("bottom_arrow_label", "")).strip()
    if bot_lbl:
        created.append(
            _add_text_box(
                slide,
                ax0,
                bot_arrow_y + 0.04,
                ax1 - ax0,
                0.30,
                bot_lbl,
                font_size_pt=11.0,
                color_hex=SCHEMATIC_SLATE_SUB,
                bold=True,
                align="center",
                name="dual_bottom_arrow_label",
            )
        )

    if conv_label:
        created.append(
            _add_text_box(
                slide,
                left,
                top + body_h + 0.08,
                width,
                conv_h,
                conv_label,
                font_size_pt=11.0,
                color_hex=INK_BODY,
                bold=True,
                fill_hex=BG_SUBTLE,
                border_hex="#CBD5E1",
                border_pt=0.9,
                name="dual_convergence_bar",
            )
        )
    return created


def add_native_diagram(
    slide,
    spec: DiagramSpec,
    left: float,
    top: float,
    width: float,
    height: float,
) -> list[Any]:
    """Dispatch DiagramSpec to the corresponding PowerPoint-native editable shape builder."""
    kind = spec.kind.lower()
    cfg = spec.config or {}
    if kind == "roadmap":
        raw_layers = cfg.get("layers") or []
        layers = [
            FrameworkLayer(
                label=str(it.get("label", "")),
                nodes=[str(nd) for nd in it.get("nodes", [])],
                parent=str(it.get("parent", "")),
                side_note=str(it.get("side_note", "")),
                methods=[str(m) for m in it.get("methods", [])],
                highlight=bool(it.get("highlight", False)),
            )
            for it in raw_layers
        ]
        return add_native_roadmap(
            slide,
            layers,
            left,
            top,
            width,
            height,
            side_label=str(cfg.get("side_label", "")),
        )
    if kind == "block_flow":
        return add_native_block_flow(slide, cfg, left, top, width, height)
    if kind == "dual_loop":
        return add_native_dual_loop(slide, cfg, left, top, width, height)
    raise ValueError(f"Diagram kind {spec.kind!r} does not support native PowerPoint shape rendering")


def add_inset_zoom_overlay(
    slide,
    img_path: Path,
    img_box_in: tuple[float, float, float, float],
    inset: InsetZoomSpec,
    work_dir: Path,
    *,
    tag: str = "zoom",
) -> list[Any]:
    """Crop a high-resolution local region and overlay editable focus frame + zoomed inset + callout lines."""
    img_l, img_t, img_w, img_h = img_box_in
    bx, by, bw, bh = inset.box
    border_hex = inset.border_color or ACADEMIC_RED

    created: list[Any] = []
    # 1. Focus rectangle over the exact region on the primary image
    fx = img_l + bx * img_w
    fy = img_t + by * img_h
    fw = bw * img_w
    fh = bh * img_h
    created.append(
        _add_box(
            slide,
            fx,
            fy,
            fw,
            fh,
            fill_hex=None,
            border_hex=border_hex,
            border_pt=1.75,
            name=f"inset_focus_{tag}",
        )
    )

    # 2. High-resolution pixel crop directly from source image
    with Image.open(img_path) as im:
        pw, ph = im.size
        x0 = max(0, min(pw - 1, int(round(bx * pw))))
        y0 = max(0, min(ph - 1, int(round(by * ph))))
        x1 = max(x0 + 1, min(pw, int(round((bx + bw) * pw))))
        y1 = max(y0 + 1, min(ph, int(round((by + bh) * ph))))
        crop = im.crop((x0, y0, x1, y1))
        crop_ar = crop.width / max(crop.height, 1)
        crop_path = work_dir / f"inset_crop_{tag}.png"
        crop.save(crop_path, format="PNG")

    # 3. Place zoomed inset in chosen corner inside the image bounds (zero out-of-bounds risk)
    pad = 0.08
    max_zw = img_w * inset.scale
    max_zh = img_h * inset.scale
    if max_zw / max(max_zh, 1e-6) > crop_ar:
        zh = max_zh
        zw = zh * crop_ar
    else:
        zw = max_zw
        zh = zw / max(crop_ar, 1e-6)

    if inset.target == "top_right":
        zx, zy = img_l + img_w - zw - pad, img_t + pad
    elif inset.target == "bottom_right":
        zx, zy = img_l + img_w - zw - pad, img_t + img_h - zh - pad
    elif inset.target == "top_left":
        zx, zy = img_l + pad, img_t + pad
    else:  # bottom_left
        zx, zy = img_l + pad, img_t + img_h - zh - pad

    # Clean white border frame + cropped picture (kept strictly proportional to crop aspect ratio!)
    frame_pad = 0.03
    created.append(
        _add_box(
            slide,
            zx - frame_pad,
            zy - frame_pad,
            zw + 2 * frame_pad,
            zh + 2 * frame_pad,
            fill_hex=BG_WHITE,
            border_hex=border_hex,
            border_pt=1.5,
            name=f"bg_inset_frame_{tag}",
        )
    )
    pic = slide.shapes.add_picture(str(crop_path), Inches(zx), Inches(zy), width=Inches(zw), height=Inches(zh))
    pic.name = f"bg_inset_crop_{tag}"
    created.append(pic)

    # 4. Connector line linking focus box center-edge to inset frame nearest corner
    src_x = fx + fw if (zx >= fx) else fx
    src_y = fy + fh / 2.0
    dst_x = zx - frame_pad if (zx >= fx) else (zx + zw + frame_pad)
    dst_y = zy + zh / 2.0
    created.append(
        _add_connector(
            slide,
            src_x,
            src_y,
            dst_x,
            dst_y,
            color_hex=border_hex,
            width_pt=1.25,
            dash="dash",
            arrow_end=True,
            name=f"inset_callout_{tag}",
        )
    )

    if inset.label.strip():
        lbl_h = 0.26
        lbl_y = (zy + zh + frame_pad + 0.02) if (zy + zh + frame_pad + lbl_h + 0.04 <= img_t + img_h) else (zy - frame_pad - lbl_h - 0.02)
        created.append(
            _add_text_box(
                slide,
                zx - frame_pad,
                lbl_y,
                zw + 2 * frame_pad,
                lbl_h,
                inset.label.strip(),
                font_size_pt=11.0,
                color_hex=border_hex,
                bold=True,
                fill_hex=BG_WHITE,
                border_hex=border_hex,
                border_pt=0.75,
                name=f"inset_label_{tag}",
            )
        )
    return created
