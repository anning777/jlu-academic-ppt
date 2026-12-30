"""Declarative JLU Blue-White academic schematic & technical roadmap renderer (300 DPI)."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from matplotlib.patches import FancyArrowPatch, FancyBboxPatch, Rectangle

from .fonts import apply_jlu_axes_style, configure_jlu_matplotlib_fonts
from .schema import DiagramSpec, FrameworkLayer
from .tokens import (
    ACADEMIC_RED,
    BG_SUBTLE,
    BG_WHITE,
    BORDER_BLUE,
    FIGURE_STYLE,
    INK_BLACK,
    INK_BODY,
    INK_MUTED,
    JLU_BLUE,
    JLU_DEEP_BLUE,
    JLU_MUTED_BLUE,
    JLU_NAVY,
    JLU_SOFT_BLUE,
)

# Restrained secondary slate tone for dual-domain engineering schematics (strictly JLU Blue-White + Slate)
SCHEMATIC_SLATE_HEADER: str = "#243B61"
SCHEMATIC_SLATE_EDGE: str = "#475569"
SCHEMATIC_SLATE_FILL: str = "#F8FAFC"
SCHEMATIC_SLATE_SUB: str = "#334155"


def _init_canvas(figsize: tuple[float, float], dpi: int = 300):
    _, title_family = configure_jlu_matplotlib_fonts()
    plt.rcParams.update(
        {
            "figure.facecolor": BG_WHITE,
            "savefig.facecolor": BG_WHITE,
        }
    )
    fig, ax = plt.subplots(figsize=figsize, dpi=dpi)
    ax.set_xlim(0.0, figsize[0])
    ax.set_ylim(0.0, figsize[1])
    ax.axis("off")
    return fig, ax, title_family


def _char_units(ch: str) -> float:
    return 0.56 if ch.isascii() else 1.0


def _wrap_text_units(text: str, max_units: float) -> list[str]:
    if not text:
        return []
    lines: list[str] = []
    for raw_line in text.splitlines():
        cur: list[str] = []
        used = 0.0
        for ch in raw_line:
            u = _char_units(ch)
            if cur and used + u > max_units:
                lines.append("".join(cur).strip())
                cur = [ch]
                used = u
            else:
                cur.append(ch)
                used += u
        if cur:
            lines.append("".join(cur).strip())
    return [ln for ln in lines if ln]


def _fit_box_text(
    text: str,
    box_w_in: float,
    box_h_in: float,
    base_fs: float,
    *,
    min_fs: float = 6.2,
    linespacing: float = 1.22,
) -> tuple[str, float]:
    """Wrap and size text so its rendered ink fits comfortably inside (box_w_in, box_h_in)."""
    if not text or not text.strip():
        return "", base_fs
    clean = text.strip()
    usable_w_pt = max(18.0, box_w_in * 0.88 * 72.0)
    usable_h_pt = max(12.0, box_h_in * 0.88 * 72.0)

    fs = float(base_fs)
    while fs >= min_fs:
        max_units = max(2.0, usable_w_pt / (fs * 1.04))
        lines = _wrap_text_units(clean, max_units)
        req_h_pt = len(lines) * fs * linespacing
        if req_h_pt <= usable_h_pt or fs <= min_fs + 0.05:
            return "\n".join(lines), fs
        fs = max(min_fs, fs - 0.5)
    return clean, min_fs


def _clamp_texts_inside_canvas(fig, ax, W: float, H: float) -> None:
    """Verify rendered text artists stay inside the [0, W] x [0, H] canvas, shrinking if needed."""
    fig.canvas.draw()
    renderer = fig.canvas.get_renderer()
    inv = ax.transData.inverted()
    for txt in list(ax.texts):
        if not txt.get_text().strip():
            continue
        for _ in range(8):
            bbox_disp = txt.get_window_extent(renderer=renderer)
            bbox_data = bbox_disp.transformed(inv)
            if bbox_data.x0 >= 0.02 and bbox_data.x1 <= W - 0.02 and bbox_data.y0 >= 0.02 and bbox_data.y1 <= H - 0.02:
                break
            cur_fs = txt.get_fontsize()
            if cur_fs <= 5.5:
                break
            txt.set_fontsize(max(5.5, cur_fs * 0.88))
            fig.canvas.draw()


def _draw_box(
    ax,
    x: float,
    y: float,
    w: float,
    h: float,
    text: str,
    *,
    facecolor: str = BG_WHITE,
    edgecolor: str = INK_BODY,
    linewidth: float = 1.05,
    linestyle: str = "-",
    textcolor: str = INK_BLACK,
    fontsize: float = 12.0,
    fontweight: str = "normal",
    rounding: float = 0.04,
    zorder: int = 3,
) -> None:
    if rounding > 0:
        patch = FancyBboxPatch(
            (x, y),
            w,
            h,
            boxstyle=f"round,pad=0,rounding_size={rounding}",
            facecolor=facecolor,
            edgecolor=edgecolor,
            linewidth=linewidth,
            linestyle=linestyle,
            zorder=zorder,
        )
    else:
        patch = Rectangle(
            (x, y),
            w,
            h,
            facecolor=facecolor,
            edgecolor=edgecolor,
            linewidth=linewidth,
            linestyle=linestyle,
            zorder=zorder,
        )
    ax.add_patch(patch)
    if text:
        ax.text(
            x + w / 2.0,
            y + h / 2.0,
            text,
            ha="center",
            va="center",
            fontsize=fontsize,
            fontweight=fontweight,
            color=textcolor,
            linespacing=1.28,
            zorder=zorder + 1,
        )


def _draw_arrow(
    ax,
    p0: tuple[float, float],
    p1: tuple[float, float],
    *,
    color: str = JLU_DEEP_BLUE,
    linewidth: float = 1.25,
    linestyle: str = "-",
    mutation_scale: float = 11.0,
    zorder: int = 4,
) -> None:
    arr = FancyArrowPatch(
        p0,
        p1,
        arrowstyle="-|>",
        mutation_scale=mutation_scale,
        color=color,
        linewidth=linewidth,
        linestyle=linestyle,
        shrinkA=0.0,
        shrinkB=0.0,
        zorder=zorder,
    )
    ax.add_patch(arr)


def render_roadmap(
    layers: list[FrameworkLayer],
    out_path: Path,
    *,
    figsize: tuple[float, float] = (12.2, 5.45),
    dpi: int = 300,
    spine_header: str = "",
) -> Path:
    """Render an NSFC / doctoral standard 3-column hierarchical academic technical roadmap.

    - Left column: Stage spine with crisp vertical progression arrows (strictly downward).
    - Middle column: Dashed stage grouping containers holding either a flat node row or a
      2-tier parent -> children orthogonal bus tree.
    - Right column: Supporting research methods connected via orthogonal left-pointing arrows
      (merging multiple methods cleanly with a collector bracket).
    """
    if not layers:
        raise ValueError("技术路线图至少需要包含 1 个阶段")
    if len(layers) > 6:
        raise ValueError(f"单页技术路线图最多支持 6 个阶段（当前 {len(layers)} 个），请合并或分页展示")
    if dpi <= 0:
        raise ValueError(f"dpi 必须为正整数，当前为 {dpi}")

    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    W, H = float(figsize[0]), float(figsize[1])
    if W <= 0 or H <= 0:
        raise ValueError(f"figsize 必须为正尺寸，当前为 {figsize!r}")

    fig, ax, title_family = _init_canvas((W, H), dpi=dpi)
    try:
        has_methods = any(fl.methods or fl.side_note for fl in layers)

        # Proportional horizontal column coordinates (never clips on compact figsize)
        spine_x = W * 0.062
        mid_x0 = W * 0.132
        mid_x1 = W * 0.785 if has_methods else (W - W * 0.015)
        mid_w = mid_x1 - mid_x0
        meth_x0 = W * 0.838
        meth_x1 = W - W * 0.012
        meth_w = meth_x1 - meth_x0
        scale = min(1.0, W / 11.5)

        header_band = 0.34 if spine_header.strip() else 0.0
        pad_top = 0.12 + header_band
        pad_bot = 0.12
        row_gap = min(0.24, H * 0.042) if len(layers) <= 4 else min(0.16, H * 0.030)
        weights = [1.48 if fl.parent else 0.78 for fl in layers]
        avail_h = H - pad_top - pad_bot - row_gap * (len(layers) - 1)
        if avail_h <= 0.6:
            raise ValueError("技术路线图画布高度不足以容纳全部阶段")
        row_heights = [avail_h * w / sum(weights) for w in weights]

        if spine_header.strip():
            hdr_w = min(W * 0.115, 1.35)
            _draw_box(
                ax,
                max(0.04, spine_x - hdr_w / 2.0),
                H - 0.36,
                hdr_w,
                0.28,
                spine_header.strip(),
                facecolor=JLU_BLUE,
                edgecolor=JLU_BLUE,
                textcolor=BG_WHITE,
                fontsize=max(8.5, 10.2 * scale),
                fontweight="bold",
                rounding=0.04,
                zorder=4,
            )

        y_cursor = H - pad_top
        stage_centers: list[tuple[float, float, float]] = []  # (y_top, y_bot, y_mid)

        for idx, fl in enumerate(layers):
            rh = row_heights[idx]
            y_top = y_cursor
            y_bot = y_top - rh
            y_mid = (y_top + y_bot) / 2.0
            stage_centers.append((y_top, y_bot, y_mid))
            y_cursor = y_bot - row_gap

            # 1. Left spine stage label (clean academic serif typography, wrapped inside left column)
            stage_color = ACADEMIC_RED if fl.highlight else JLU_NAVY
            spine_w = max(0.55, (mid_x0 - 0.10))
            st_label, st_fs = _fit_box_text(
                fl.label, spine_w, min(rh * 0.78, 0.95), max(9.0, 13.5 * scale), min_fs=6.5, linespacing=1.18
            )
            ax.text(
                spine_x,
                y_mid,
                st_label,
                ha="center",
                va="center",
                fontfamily=title_family,
                fontsize=st_fs,
                fontweight="bold",
                color=stage_color,
                linespacing=1.18,
                zorder=4,
            )

            # 2. Middle dashed stage grouping container
            dash_edge = ACADEMIC_RED if fl.highlight else "#64748B"
            dash_fill = "#FFF9F9" if fl.highlight else "#FAFCFF"
            _draw_box(
                ax,
                mid_x0,
                y_bot,
                mid_w,
                rh,
                "",
                facecolor=dash_fill,
                edgecolor=dash_edge,
                linewidth=1.05,
                linestyle=(0, (6, 4)),
                rounding=0.0,
                zorder=1,
            )

            inner_pad_x = max(0.10, mid_w * 0.028)
            inner_pad_y = min(0.12, rh * 0.11)
            nodes = fl.nodes or []
            n_nodes = max(1, len(nodes))
            node_gap = max(0.10, mid_w * 0.026)

            if fl.parent:
                # 2-tier hierarchical tree: Parent box on top + orthogonal bus arrows -> Child row below
                inner_h = rh - 2 * inner_pad_y
                parent_h = min(0.46, inner_h * 0.34)
                child_h = min(0.46, inner_h * 0.34)
                conn_h = inner_h - parent_h - child_h
                parent_y = y_top - inner_pad_y - parent_h
                child_y = y_bot + inner_pad_y

                parent_w = min(mid_w * 0.80, max(mid_w * 0.56, mid_w * 0.62))
                parent_x = mid_x0 + (mid_w - parent_w) / 2.0
                p_fill = "#FDECEA" if fl.highlight else JLU_SOFT_BLUE
                p_edge = ACADEMIC_RED if fl.highlight else JLU_BLUE
                p_txt = ACADEMIC_RED if fl.highlight else JLU_NAVY
                p_label, p_fs = _fit_box_text(fl.parent, parent_w, parent_h, max(8.5, 12.0 * scale))
                _draw_box(
                    ax,
                    parent_x,
                    parent_y,
                    parent_w,
                    parent_h,
                    p_label,
                    facecolor=p_fill,
                    edgecolor=p_edge,
                    linewidth=1.25,
                    textcolor=p_txt,
                    fontsize=p_fs,
                    fontweight="bold",
                    rounding=0.03,
                    zorder=3,
                )

                avail_w = mid_w - 2 * inner_pad_x
                cw = (avail_w - node_gap * (n_nodes - 1)) / n_nodes
                child_centers_x: list[float] = []
                for j, nd in enumerate(nodes):
                    cx = mid_x0 + inner_pad_x + j * (cw + node_gap)
                    child_centers_x.append(cx + cw / 2.0)
                    nd_label, nd_fs = _fit_box_text(
                        nd, cw, child_h, max(8.0, (11.2 if len(nd) <= 12 else 10.2) * scale)
                    )
                    _draw_box(
                        ax,
                        cx,
                        child_y,
                        cw,
                        child_h,
                        nd_label,
                        facecolor=BG_WHITE,
                        edgecolor=JLU_MUTED_BLUE if not fl.highlight else "#B91C1C",
                        linewidth=1.0,
                        textcolor=INK_BLACK,
                        fontsize=nd_fs,
                        rounding=0.02,
                        zorder=3,
                    )

                # Crisp orthogonal tree bus connector (parent bottom -> horizontal bus -> downward arrows)
                bus_y = child_y + child_h + conn_h * 0.52
                p_cx = parent_x + parent_w / 2.0
                line_col = ACADEMIC_RED if fl.highlight else JLU_BLUE
                ax.plot([p_cx, p_cx], [parent_y, bus_y], color=line_col, lw=1.15, zorder=2)
                if len(child_centers_x) > 1:
                    ax.plot(
                        [child_centers_x[0], child_centers_x[-1]],
                        [bus_y, bus_y],
                        color=line_col,
                        lw=1.15,
                        zorder=2,
                    )
                for cx_mid in child_centers_x:
                    _draw_arrow(
                        ax,
                        (cx_mid, bus_y),
                        (cx_mid, child_y + child_h),
                        color=line_col,
                        linewidth=1.15,
                        mutation_scale=9.5,
                        zorder=4,
                    )
            else:
                # Flat 1-tier node row (e.g. 问题提出)
                box_h = min(0.50, rh - 2 * inner_pad_y)
                box_y = y_mid - box_h / 2.0
                avail_w = mid_w - 2 * inner_pad_x
                cw = (avail_w - node_gap * (n_nodes - 1)) / n_nodes
                for j, nd in enumerate(nodes):
                    cx = mid_x0 + inner_pad_x + j * (cw + node_gap)
                    nd_label, nd_fs = _fit_box_text(
                        nd, cw, box_h, max(8.0, (11.5 if len(nd) <= 11 else 10.5) * scale)
                    )
                    _draw_box(
                        ax,
                        cx,
                        box_y,
                        cw,
                        box_h,
                        nd_label,
                        facecolor=BG_WHITE,
                        edgecolor=JLU_BLUE if not fl.highlight else ACADEMIC_RED,
                        linewidth=1.05,
                        textcolor=INK_BLACK,
                        fontsize=nd_fs,
                        rounding=0.02,
                        zorder=3,
                    )

            # 3. Right supporting research method box(es) + orthogonal collector arrow pointing left
            methods = list(fl.methods) if fl.methods else ([fl.side_note] if fl.side_note else [])
            if has_methods and methods:
                m_count = len(methods)
                if m_count == 1:
                    mh = min(0.56, rh * 0.72)
                    my = y_mid - mh / 2.0
                    m_label, m_fs = _fit_box_text(
                        methods[0], meth_w, mh, max(8.0, (11.0 if len(methods[0]) <= 10 else 10.0) * scale)
                    )
                    _draw_box(
                        ax,
                        meth_x0,
                        my,
                        meth_w,
                        mh,
                        m_label,
                        facecolor=BG_SUBTLE,
                        edgecolor="#64748B",
                        linewidth=1.0,
                        textcolor=INK_BODY,
                        fontsize=m_fs,
                        rounding=0.03,
                        zorder=3,
                    )
                    _draw_arrow(
                        ax,
                        (meth_x0, y_mid),
                        (mid_x1, y_mid),
                        color="#475569",
                        linewidth=1.15,
                        mutation_scale=10.0,
                        zorder=4,
                    )
                else:
                    mgap = min(0.12, rh * 0.10)
                    mh = min(0.46, (rh - 0.08 - mgap * (m_count - 1)) / m_count)
                    total_mh = m_count * mh + (m_count - 1) * mgap
                    m_top = y_mid + total_mh / 2.0
                    bus_x = mid_x1 + (meth_x0 - mid_x1) * 0.50
                    ys_mid: list[float] = []
                    for k, m_text in enumerate(methods):
                        my = m_top - (k + 1) * mh - k * mgap
                        mym = my + mh / 2.0
                        ys_mid.append(mym)
                        m_label, m_fs = _fit_box_text(
                            m_text, meth_w, mh, max(7.6, (10.8 if len(m_text) <= 10 else 9.8) * scale)
                        )
                        _draw_box(
                            ax,
                            meth_x0,
                            my,
                            meth_w,
                            mh,
                            m_label,
                            facecolor=BG_SUBTLE,
                            edgecolor="#64748B",
                            linewidth=1.0,
                            textcolor=INK_BODY,
                            fontsize=m_fs,
                            rounding=0.03,
                            zorder=3,
                        )
                        ax.plot([bus_x, meth_x0], [mym, mym], color="#475569", lw=1.15, zorder=2)
                    ax.plot([bus_x, bus_x], [ys_mid[-1], ys_mid[0]], color="#475569", lw=1.15, zorder=2)
                    _draw_arrow(
                        ax,
                        (bus_x, y_mid),
                        (mid_x1, y_mid),
                        color="#475569",
                        linewidth=1.15,
                        mutation_scale=10.0,
                        zorder=4,
                    )

        # Vertical progression arrows down the left stage spine (guaranteed strictly downward)
        for idx in range(len(stage_centers) - 1):
            _, _, y_mid_curr = stage_centers[idx]
            _, _, y_mid_next = stage_centers[idx + 1]
            span = y_mid_curr - y_mid_next
            inset = min(0.24, span * 0.28)
            y_start = y_mid_curr - inset
            y_end = y_mid_next + inset
            if y_start > y_end:
                _draw_arrow(
                    ax,
                    (spine_x, y_start),
                    (spine_x, y_end),
                    color=JLU_BLUE,
                    linewidth=1.35,
                    mutation_scale=11.0,
                    zorder=4,
                )

        fig.subplots_adjust(left=0, right=1, top=1, bottom=0)
        _clamp_texts_inside_canvas(fig, ax, W, H)
        fig.savefig(out_path, dpi=dpi)
    finally:
        plt.close(fig)
    return out_path


def _render_dual_loop(cfg: dict[str, Any], out_path: Path, figsize: tuple[float, float], dpi: int) -> Path:
    """Render a dual-operator privacy-preserving alternating iteration / interaction diagram."""
    W, H = float(figsize[0]), float(figsize[1])
    fig, ax, _ = _init_canvas((W, H), dpi=dpi)
    try:
        return _draw_dual_loop_body(fig, ax, cfg, out_path, W, H, dpi)
    finally:
        plt.close(fig)


def _draw_dual_loop_body(fig, ax, cfg: dict[str, Any], out_path: Path, W: float, H: float, dpi: int) -> Path:
    """Restrained JLU Blue + Deep Slate dual-operator privacy-preserving alternating loop."""
    pad_x = 0.20
    domain_w = W * 0.34
    gap_w = W - 2 * pad_x - 2 * domain_w
    left_x = pad_x
    right_x = W - pad_x - domain_w
    dom_y = 0.62
    dom_h = H - 0.92

    # Left private domain (Official JLU Blue)
    _draw_box(
        ax,
        left_x,
        dom_y,
        domain_w,
        dom_h,
        "",
        facecolor="#F5F8FD",
        edgecolor=JLU_BLUE,
        linewidth=1.2,
        linestyle=(0, (6, 4)),
        rounding=0.03,
        zorder=1,
    )
    _draw_box(
        ax,
        left_x + 0.16,
        dom_y + dom_h - 0.54,
        domain_w - 0.32,
        0.40,
        str(cfg.get("left_title", "主体 A")),
        facecolor=JLU_BLUE,
        edgecolor=JLU_BLUE,
        textcolor=BG_WHITE,
        fontsize=12.0,
        fontweight="bold",
        rounding=0.02,
        zorder=3,
    )
    left_sub = str(cfg.get("left_subtitle", ""))
    if left_sub:
        ax.text(
            left_x + domain_w / 2.0,
            dom_y + dom_h - 0.78,
            left_sub,
            ha="center",
            va="center",
            fontsize=11.0,
            fontweight="bold",
            color=JLU_NAVY,
            zorder=3,
        )
    left_items = list(cfg.get("left_items", []))
    if left_items:
        item_top = dom_y + dom_h - 1.02
        item_bot = dom_y + 0.46
        ih = min(0.40, (item_top - item_bot - 0.12 * max(len(left_items) - 1, 0)) / max(len(left_items), 1))
        for i, it in enumerate(left_items):
            iy = item_top - (i + 1) * ih - i * 0.12
            _draw_box(
                ax,
                left_x + 0.22,
                iy,
                domain_w - 0.44,
                ih,
                str(it),
                facecolor=BG_WHITE,
                edgecolor=BORDER_BLUE,
                linewidth=0.95,
                textcolor=INK_BLACK,
                fontsize=10.8,
                rounding=0.02,
                zorder=3,
            )
    left_badge = str(cfg.get("left_badge", ""))
    if left_badge:
        ax.text(
            left_x + domain_w / 2.0,
            dom_y + 0.21,
            left_badge,
            ha="center",
            va="center",
            fontsize=9.8,
            color=INK_MUTED,
            zorder=3,
        )

    # Right private domain (Restrained Deep Slate Navy — no loud red/pink slab)
    _draw_box(
        ax,
        right_x,
        dom_y,
        domain_w,
        dom_h,
        "",
        facecolor=SCHEMATIC_SLATE_FILL,
        edgecolor=SCHEMATIC_SLATE_EDGE,
        linewidth=1.2,
        linestyle=(0, (6, 4)),
        rounding=0.03,
        zorder=1,
    )
    _draw_box(
        ax,
        right_x + 0.16,
        dom_y + dom_h - 0.54,
        domain_w - 0.32,
        0.40,
        str(cfg.get("right_title", "主体 B")),
        facecolor=SCHEMATIC_SLATE_HEADER,
        edgecolor=SCHEMATIC_SLATE_HEADER,
        textcolor=BG_WHITE,
        fontsize=12.0,
        fontweight="bold",
        rounding=0.02,
        zorder=3,
    )
    right_sub = str(cfg.get("right_subtitle", ""))
    if right_sub:
        ax.text(
            right_x + domain_w / 2.0,
            dom_y + dom_h - 0.78,
            right_sub,
            ha="center",
            va="center",
            fontsize=11.0,
            fontweight="bold",
            color=SCHEMATIC_SLATE_SUB,
            zorder=3,
        )
    right_items = list(cfg.get("right_items", []))
    if right_items:
        item_top = dom_y + dom_h - 1.02
        item_bot = dom_y + 0.46
        ih = min(0.40, (item_top - item_bot - 0.12 * max(len(right_items) - 1, 0)) / max(len(right_items), 1))
        for i, it in enumerate(right_items):
            iy = item_top - (i + 1) * ih - i * 0.12
            _draw_box(
                ax,
                right_x + 0.22,
                iy,
                domain_w - 0.44,
                ih,
                str(it),
                facecolor=BG_WHITE,
                edgecolor="#CBD5E1",
                linewidth=0.95,
                textcolor=INK_BLACK,
                fontsize=10.8,
                rounding=0.02,
                zorder=3,
            )
    right_badge = str(cfg.get("right_badge", ""))
    if right_badge:
        ax.text(
            right_x + domain_w / 2.0,
            dom_y + 0.21,
            right_badge,
            ha="center",
            va="center",
            fontsize=9.8,
            color=INK_MUTED,
            zorder=3,
        )

    # Center bidirectional boundary exchange arrows (Blue forward + Slate return)
    cx_l = left_x + domain_w + 0.08
    cx_r = right_x - 0.08
    cx_mid = (cx_l + cx_r) / 2.0
    y_top_arr = dom_y + dom_h * 0.68
    y_bot_arr = dom_y + dom_h * 0.34

    _draw_arrow(
        ax,
        (cx_l, y_top_arr),
        (cx_r, y_top_arr),
        color=JLU_BLUE,
        linewidth=2.0,
        mutation_scale=14.0,
        zorder=4,
    )
    top_lbl = str(cfg.get("top_arrow_label", "")).strip()
    if top_lbl:
        ax.text(
            cx_mid,
            y_top_arr + 0.25,
            top_lbl,
            ha="center",
            va="center",
            fontsize=11.0,
            fontweight="bold",
            color=JLU_BLUE,
            linespacing=1.25,
            zorder=5,
        )

    _draw_arrow(
        ax,
        (cx_r, y_bot_arr),
        (cx_l, y_bot_arr),
        color=SCHEMATIC_SLATE_HEADER,
        linewidth=2.0,
        mutation_scale=14.0,
        zorder=4,
    )
    bot_lbl = str(cfg.get("bottom_arrow_label", "")).strip()
    if bot_lbl:
        ax.text(
            cx_mid,
            y_bot_arr - 0.27,
            bot_lbl,
            ha="center",
            va="center",
            fontsize=11.0,
            fontweight="bold",
            color=SCHEMATIC_SLATE_SUB,
            linespacing=1.25,
            zorder=5,
        )

    # Center badge (subtle rectangular academic tag)
    center_note = str(cfg.get("center_badge", ""))
    if center_note:
        bw = min(gap_w - 0.30, 2.75)
        _draw_box(
            ax,
            cx_mid - bw / 2.0,
            (y_top_arr + y_bot_arr) / 2.0 - 0.17,
            bw,
            0.34,
            center_note,
            facecolor=BG_WHITE,
            edgecolor="#CBD5E1",
            linewidth=0.9,
            textcolor=JLU_NAVY,
            fontsize=10.2,
            fontweight="bold",
            rounding=0.02,
            zorder=4,
        )

    # Bottom convergence bar
    conv_text = str(cfg.get("convergence_label", ""))
    if conv_text:
        cw = min(W - 1.2, 8.8)
        _draw_box(
            ax,
            (W - cw) / 2.0,
            0.08,
            cw,
            0.38,
            conv_text,
            facecolor=JLU_SOFT_BLUE,
            edgecolor=BORDER_BLUE,
            linewidth=0.95,
            textcolor=JLU_NAVY,
            fontsize=10.8,
            fontweight="bold",
            rounding=0.02,
            zorder=3,
        )

    fig.subplots_adjust(left=0, right=1, top=1, bottom=0)
    fig.savefig(out_path, dpi=dpi)
    return out_path


def _render_function_intuition(cfg: dict[str, Any], out_path: Path, figsize: tuple[float, float], dpi: int) -> Path:
    """Render mathematically exact conceptual curves using the exact same FIGURE_STYLE axes as charts.py."""
    preset = str(cfg.get("preset", "logit_sensitivity")).lower()
    configure_jlu_matplotlib_fonts()

    fig, ax = plt.subplots(figsize=figsize, dpi=dpi)
    try:
        return _draw_function_intuition_body(fig, ax, preset, cfg, out_path, dpi)
    finally:
        plt.close(fig)


def _draw_function_intuition_body(fig, ax, preset: str, cfg: dict[str, Any], out_path: Path, dpi: int) -> Path:
    apply_jlu_axes_style(ax, right_axis=False, grid_axis=str(FIGURE_STYLE["grid_axis"]))

    if preset == "logit_sensitivity":
        dc = np.linspace(-6.0, 6.0, 400)
        thetas = [
            (0.05, "#64748B", "--", 1.8, "β = 0.05（弱敏感度）"),
            (0.30, JLU_MUTED_BLUE, "-.", 2.1, "β = 0.30（中等斜率）"),
            (1.00, JLU_BLUE, "-", 2.6, "β = 1.00（基准斜率）"),
            (10.0, ACADEMIC_RED, ":", 2.3, "β = 10（趋近阶跃）"),
        ]
        for theta, col, ls, lw, lbl in thetas:
            prob = 1.0 / (1.0 + np.exp(-theta * dc))
            ax.plot(dc, prob * 100.0, color=col, linestyle=ls, linewidth=lw, label=lbl, zorder=3)
        ax.axvline(0.0, color="#94A3B8", linestyle=":", linewidth=1.0, zorder=1)
        ax.axhline(50.0, color="#CBD5E1", linestyle=":", linewidth=0.9, zorder=1)
        p_low = 100.0 / (1.0 + np.exp(-0.05 * 2.0))
        p_base = 100.0 / (1.0 + np.exp(-1.0 * 2.0))
        ax.plot([2.0, 2.0], [0.0, p_base], color="#94A3B8", linestyle=":", linewidth=1.0, zorder=1)
        ax.scatter([2.0, 2.0], [p_low, p_base], color=[INK_MUTED, JLU_BLUE], s=44, zorder=5)
        ann_fs = max(8.5, min(10.2, fig.get_figwidth() * 1.55))
        ax.annotate(
            f"Δx = +2.0\nβ = 1 响应率 {p_base:.1f}%",
            xy=(2.0, p_base),
            xytext=(2.30, 32.0),
            fontsize=ann_fs,
            fontweight="bold",
            color=JLU_NAVY,
            linespacing=1.28,
            arrowprops={"arrowstyle": "->", "color": JLU_BLUE, "lw": 1.2, "shrinkB": 5, "connectionstyle": "arc3,rad=-0.12"},
        )
        ax.set_xlim(-6.0, 6.0)
        ax.set_ylim(-3.0, 108.0)
        ax.set_xlabel(str(cfg.get("xlabel", r"无量纲裕度差 $\Delta x$")))
        ax.set_ylabel(str(cfg.get("ylabel", r"正向响应概率 $P$（%）")))
        ax.legend(loc="upper left", frameon=False, handlelength=2.2)

    elif preset == "potential_peak":
        # Monochrome textbook concave objective diagram: JLU Blue + Slate + single Crimson optimum dot
        ax.grid(False)
        x = np.linspace(-2.65, 2.65, 320)
        phi = 1.0 - 0.105 * (x ** 2)
        ax.plot(x, phi, color=JLU_BLUE, linewidth=2.5, zorder=3)
        ax.fill_between(x, 0.0, phi, color="#F2F6FC", alpha=0.80, zorder=1)

        ax.plot([-0.75, 0.75], [1.0, 1.0], color="#94A3B8", linestyle="--", linewidth=1.05, zorder=2)
        ax.plot([0.0, 0.0], [0.0, 1.0], color="#94A3B8", linestyle="--", linewidth=1.05, zorder=2)
        ax.text(
            0.84,
            1.02,
            r"$\nabla\Phi = 0$",
            ha="left",
            va="bottom",
            fontsize=11.0,
            color="#475569",
            math_fontfamily="stix",
            zorder=4,
        )

        h_scale = max(0.76, min(1.0, fig.get_figheight() / 4.2))
        ax.scatter([0.0], [1.0], color=ACADEMIC_RED, edgecolors=BG_WHITE, linewidths=1.5, s=86, zorder=6)
        ax.annotate(
            "",
            xy=(0.0, 1.04),
            xytext=(0.0, 1.17),
            arrowprops={"arrowstyle": "-|>", "color": ACADEMIC_RED, "lw": 1.35, "shrinkA": 0, "shrinkB": 2},
            zorder=5,
        )
        ax.text(
            0.0,
            1.38,
            str(cfg.get("peak_title", "唯一全局稳态极值点")),
            ha="center",
            va="center",
            fontsize=11.5 * h_scale,
            fontweight="bold",
            color=JLU_NAVY,
            zorder=5,
        )
        ax.text(
            0.0,
            1.24,
            r"$(x^*,\; y^*) = \arg\max\,\Phi(x,\; y)$",
            ha="center",
            va="center",
            fontsize=11.5 * h_scale,
            color=ACADEMIC_RED,
            math_fontfamily="stix",
            zorder=5,
        )

        ax.annotate(
            "",
            xy=(-0.82, 1.0 - 0.105 * 0.82 ** 2 + 0.055),
            xytext=(-2.25, 1.0 - 0.105 * 2.25 ** 2 + 0.055),
            arrowprops={
                "arrowstyle": "-|>",
                "color": JLU_BLUE,
                "lw": 1.65,
                "connectionstyle": "arc3,rad=-0.15",
            },
            zorder=4,
        )
        ax.annotate(
            "",
            xy=(0.82, 1.0 - 0.105 * 0.82 ** 2 + 0.055),
            xytext=(2.25, 1.0 - 0.105 * 2.25 ** 2 + 0.055),
            arrowprops={
                "arrowstyle": "-|>",
                "color": SCHEMATIC_SLATE_EDGE,
                "lw": 1.65,
                "connectionstyle": "arc3,rad=0.15",
            },
            zorder=4,
        )

        ax.text(
            -1.42,
            0.41,
            str(cfg.get("left_label", "结构变量分支（梯度上升）")),
            ha="center",
            va="center",
            fontsize=10.5 * h_scale,
            fontweight="bold",
            color=JLU_NAVY,
            zorder=5,
        )
        ax.text(
            -1.42,
            0.22,
            r"$\frac{\partial \Phi}{\partial x} = \frac{\partial U_1}{\partial x}$",
            ha="center",
            va="center",
            fontsize=14.5 * h_scale,
            color=INK_BLACK,
            math_fontfamily="stix",
            zorder=5,
        )

        ax.text(
            1.42,
            0.41,
            str(cfg.get("right_label", "成分变量分支（梯度上升）")),
            ha="center",
            va="center",
            fontsize=10.5 * h_scale,
            fontweight="bold",
            color=SCHEMATIC_SLATE_SUB,
            zorder=5,
        )
        ax.text(
            1.42,
            0.22,
            r"$\frac{\partial \Phi}{\partial y} = \frac{\partial U_2}{\partial y}$",
            ha="center",
            va="center",
            fontsize=14.5 * h_scale,
            color=INK_BLACK,
            math_fontfamily="stix",
            zorder=5,
        )

        ax.set_xlim(-3.0, 3.0)
        ax.set_ylim(0.0, 1.48)
        ax.set_xticks([0.0])
        ax.set_xticklabels([r"$(x^*,\; y^*)$"], fontsize=11.5, math_fontfamily="stix")
        ax.set_yticks([1.0])
        ax.set_yticklabels([r"$\Phi^*$"], fontsize=11.5, math_fontfamily="stix")
        ax.set_xlabel(str(cfg.get("xlabel", r"联合状态空间（决策变量 $x$ 与 $y$）")), labelpad=6)
        ax.set_ylabel(str(cfg.get("ylabel", r"严格凹势函数 $\Phi$")), labelpad=6)
    else:
        raise ValueError(f"Unsupported function_intuition preset: {preset!r}")

    fig.tight_layout(pad=0.6)
    fig.savefig(out_path, dpi=dpi)
    return out_path


def _render_block_flow(cfg: dict[str, Any], out_path: Path, figsize: tuple[float, float], dpi: int) -> Path:
    """Render a clean horizontal multi-stage academic block flow with optional feedback arrow."""
    blocks = list(cfg.get("blocks", []))
    if not blocks or any(not isinstance(b, dict) for b in blocks):
        raise ValueError("block_flow diagram requires a non-empty list of block dicts")

    W, H = float(figsize[0]), float(figsize[1])
    fig, ax, _ = _init_canvas((W, H), dpi=dpi)
    try:
        return _draw_block_flow_body(fig, ax, blocks, cfg, out_path, W, H, dpi)
    finally:
        plt.close(fig)


def _draw_block_flow_body(fig, ax, blocks: list[dict[str, Any]], cfg: dict[str, Any], out_path: Path, W: float, H: float, dpi: int) -> Path:
    n = len(blocks)
    pad_x = 0.20
    gap = 0.28 if n >= 6 else 0.42
    bw = (W - 2 * pad_x - gap * (n - 1)) / n
    if bw < 0.85:
        raise ValueError(f"block_flow 块数过多（{n} 块），可用块宽仅 {bw:.2f} in")
    feedback = str(cfg.get("feedback_label", ""))
    y_bot = 0.72 if feedback else 0.20
    bh = H - y_bot - 0.22

    centers_x: list[float] = []
    for idx, blk in enumerate(blocks):
        bx = pad_x + idx * (bw + gap)
        centers_x.append(bx + bw / 2.0)
        hl = bool(blk.get("highlight", False))
        edge = ACADEMIC_RED if hl else JLU_BLUE
        hdr_fill = ACADEMIC_RED if hl else JLU_BLUE
        _draw_box(
            ax,
            bx,
            y_bot,
            bw,
            bh,
            "",
            facecolor="#FFF9F9" if hl else BG_SUBTLE,
            edgecolor=edge,
            linewidth=1.15,
            rounding=0.06,
            zorder=1,
        )
        hdr_h = 0.48
        t_label, t_fs = _fit_box_text(str(blk.get("title", f"阶段 {idx + 1}")), bw, hdr_h, 12.0 if n <= 5 else 10.5)
        _draw_box(
            ax,
            bx,
            y_bot + bh - hdr_h,
            bw,
            hdr_h,
            t_label,
            facecolor=hdr_fill,
            edgecolor=hdr_fill,
            textcolor=BG_WHITE,
            fontsize=t_fs,
            fontweight="bold",
            rounding=0.05,
            zorder=3,
        )
        items = list(blk.get("items", []))
        if items:
            top_area = y_bot + bh - hdr_h - 0.14
            bot_area = y_bot + 0.14
            ih = min(0.46, (top_area - bot_area - 0.12 * max(len(items) - 1, 0)) / max(len(items), 1))
            for k, it in enumerate(items):
                iy = top_area - (k + 1) * ih - k * 0.12
                it_label, it_fs = _fit_box_text(str(it), bw - 0.20, ih, 10.6 if n <= 5 else 9.5)
                _draw_box(
                    ax,
                    bx + 0.10,
                    iy,
                    bw - 0.20,
                    ih,
                    it_label,
                    facecolor=BG_WHITE,
                    edgecolor=BORDER_BLUE if not hl else "#F5C2C2",
                    linewidth=0.95,
                    textcolor=INK_BLACK,
                    fontsize=it_fs,
                    rounding=0.03,
                    zorder=3,
                )
        if idx < n - 1:
            ym = y_bot + bh / 2.0
            _draw_arrow(
                ax,
                (bx + bw + 0.04, ym),
                (bx + bw + gap - 0.04, ym),
                color=JLU_BLUE,
                linewidth=1.8,
                mutation_scale=13.0,
                zorder=4,
            )

    if feedback and len(centers_x) >= 2:
        fy = 0.30
        x_start = centers_x[-1]
        x_end = centers_x[0]
        fb_ls = str(FIGURE_STYLE["schematic_feedback_dash"])
        ax.plot([x_start, x_start], [y_bot, fy], color=SCHEMATIC_SLATE_EDGE, lw=1.4, ls=fb_ls, zorder=2)
        ax.plot([x_start, x_end], [fy, fy], color=SCHEMATIC_SLATE_EDGE, lw=1.4, ls=fb_ls, zorder=2)
        _draw_arrow(
            ax,
            (x_end, fy),
            (x_end, y_bot),
            color=SCHEMATIC_SLATE_EDGE,
            linewidth=1.4,
            linestyle=fb_ls,
            mutation_scale=11.0,
            zorder=4,
        )
        ax.text(
            (x_start + x_end) / 2.0,
            fy + 0.14,
            feedback,
            ha="center",
            va="center",
            fontsize=10.5,
            fontweight="bold",
            color=SCHEMATIC_SLATE_SUB,
            bbox={"boxstyle": "square,pad=0.14", "facecolor": BG_WHITE, "edgecolor": "none"},
            zorder=5,
        )

    fig.subplots_adjust(left=0, right=1, top=1, bottom=0)
    fig.savefig(out_path, dpi=dpi)
    return out_path


def render_diagram(spec: DiagramSpec, out_path: Path) -> Path:
    """Dispatch declarative DiagramSpec to the corresponding academic schematic renderer."""
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    if spec.dpi <= 0:
        raise ValueError(f"diagram dpi must be positive, got {spec.dpi}")
    if spec.figsize is not None and (len(spec.figsize) != 2 or any(v <= 0 for v in spec.figsize)):
        raise ValueError(f"diagram figsize must be two positive numbers, got {spec.figsize!r}")
    kind = spec.kind.lower()

    if kind == "roadmap":
        raw_layers = spec.config.get("layers", [])
        if not isinstance(raw_layers, list) or any(not isinstance(fl, dict) for fl in raw_layers):
            raise ValueError("roadmap diagram 'layers' must be a list of stage dicts")
        layers = [
            FrameworkLayer(
                label=str(fl["label"]),
                nodes=[str(n) for n in fl.get("nodes", [])],
                parent=str(fl.get("parent", "")),
                side_note=str(fl.get("side_note", "")),
                methods=[str(m) for m in fl.get("methods", [])],
                highlight=bool(fl.get("highlight", False)),
            )
            for fl in raw_layers
        ]
        figsize = tuple(spec.figsize) if spec.figsize and len(spec.figsize) == 2 else (12.2, 5.45)
        return render_roadmap(
            layers,
            out_path,
            figsize=figsize,
            dpi=spec.dpi,
            spine_header=str(spec.config.get("spine_header", "")),
        )

    if kind == "dual_loop":
        figsize = tuple(spec.figsize) if spec.figsize and len(spec.figsize) == 2 else (11.6, 3.55)
        return _render_dual_loop(spec.config, out_path, figsize=figsize, dpi=spec.dpi)

    if kind == "function_intuition":
        figsize = tuple(spec.figsize) if spec.figsize and len(spec.figsize) == 2 else (6.8, 4.4)
        return _render_function_intuition(spec.config, out_path, figsize=figsize, dpi=spec.dpi)

    if kind == "block_flow":
        figsize = tuple(spec.figsize) if spec.figsize and len(spec.figsize) == 2 else (11.8, 3.6)
        return _render_block_flow(spec.config, out_path, figsize=figsize, dpi=spec.dpi)

    raise ValueError(f"Unsupported diagram kind: {spec.kind!r}")
