"""Unified JLU Blue-White Matplotlib chart generator (projection-grade readability)."""

from __future__ import annotations

from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

from .fonts import apply_jlu_axes_style, configure_jlu_matplotlib_fonts
from .schema import ChartSpec, validate_chart_spec
from .tokens import (
    ACADEMIC_RED,
    FIGURE_STYLE,
    INK_BLACK,
    INK_MUTED,
    JLU_BLUE,
    JLU_MUTED_BLUE,
    OKABE_GREEN,
    OKABE_VERMILION,
    ZONE_HIGH_BG,
    ZONE_LOW_BG,
    ZONE_MID_BG,
)

# Color, linestyle & marker cycles strictly locked to FIGURE_STYLE (IEEE dual-channel + JLU Blue-White)
SERIES_PALETTE = list(FIGURE_STYLE["series_palette"])
SERIES_LINESTYLES = list(FIGURE_STYLE["series_linestyles"])
SERIES_MARKERS = list(FIGURE_STYLE["series_markers"])


def _apply_jlu_rcparams() -> list[str]:
    _, title_family = configure_jlu_matplotlib_fonts()
    return title_family


def _clean_spines(ax, *, right_axis: bool = False) -> None:
    apply_jlu_axes_style(ax, right_axis=right_axis, grid_axis=str(FIGURE_STYLE["grid_axis"]))


def _make_right_axis(ax, spec: ChartSpec):
    """Create and style a secondary right Y-axis when any series targets axis='right'."""
    if not any(s.get("axis") == "right" for s in spec.series):
        return None
    ax2 = ax.twinx()
    ax2.spines["top"].set_visible(False)
    ax2.spines["left"].set_visible(False)
    ax2.spines["bottom"].set_visible(False)
    ax2.spines["right"].set_color(str(FIGURE_STYLE["spine_color"]))
    ax2.spines["right"].set_linewidth(float(FIGURE_STYLE["spine_linewidth"]))
    ax2.tick_params(
        axis="y",
        which="major",
        direction=str(FIGURE_STYLE["tick_direction"]),
        length=float(FIGURE_STYLE["tick_length"]),
        width=float(FIGURE_STYLE["tick_width"]),
        pad=float(FIGURE_STYLE["tick_pad"]),
        colors=str(FIGURE_STYLE["spine_color"]),
    )
    return ax2


def _finalize_right_axis(ax2, spec: ChartSpec) -> None:
    if ax2 is None:
        return
    if spec.ylabel_right:
        ax2.set_ylabel(spec.ylabel_right, color=INK_BLACK)
    if spec.ylim_right:
        ax2.set_ylim(spec.ylim_right[0], spec.ylim_right[1])


def _zone_fill(level: str) -> str:
    return {"low": ZONE_LOW_BG, "mid": ZONE_MID_BG, "high": ZONE_HIGH_BG}.get(level, "#F1F5F9")


def _apply_annotations(ax, annotations: list[dict[str, Any]]) -> None:
    for ann in annotations:
        text = str(ann.get("text", ""))
        xy = ann.get("xy")
        xytext = ann.get("xytext", xy)
        color = str(ann.get("color", JLU_BLUE))
        if xy is None:
            continue
        arrow = ann.get("arrow", False)
        kw: dict[str, Any] = {
            "fontsize": float(ann.get("fontsize", 11.5)),
            "fontweight": "bold",
            "color": color,
            "ha": str(ann.get("ha", "left")),
            "va": str(ann.get("va", "center")),
        }
        if arrow:
            kw["arrowprops"] = {
                "arrowstyle": "->",
                "color": color,
                "lw": 1.6,
                "shrinkA": 4,
                "shrinkB": 6,
            }
        if ann.get("box", True):
            kw["bbox"] = {
                "boxstyle": "round,pad=0.20",
                "facecolor": "#FFFFFF",
                "edgecolor": "none",
                "alpha": 0.88,
            }
        ax.annotate(text, xy=tuple(xy), xytext=tuple(xytext), **kw)


def _validate_series(spec: ChartSpec) -> None:
    errors = validate_chart_spec(spec)
    if errors:
        raise ValueError("图表数据校验失败：" + "；".join(errors))


def render_chart(spec: ChartSpec, out_path: Path) -> Path:
    """Render a declarative ChartSpec to a crisp 300-DPI PNG styled in JLU Blue-White."""
    _validate_series(spec)
    title_family = _apply_jlu_rcparams()
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)

    figsize = tuple(spec.figsize) if spec.figsize and len(spec.figsize) == 2 else (6.8, 4.4)
    fig, ax = plt.subplots(figsize=figsize, dpi=spec.dpi)

    kind = spec.kind.lower()
    if kind in {"line", "multi_zone"}:
        ax2 = _make_right_axis(ax, spec)
        has_right = ax2 is not None

        # Optional background pressure zones (soft pastel bands, never garish)
        for z in spec.zones:
            x0, x1 = float(z["x0"]), float(z["x1"])
            ax.axvspan(x0, x1, color=_zone_fill(str(z.get("level", "mid"))), alpha=float(z.get("alpha", 0.55)), zorder=0)
            if z.get("label"):
                y_top = spec.ylim[1] if spec.ylim else None
                if y_top is not None:
                    ax.text(
                        (x0 + x1) / 2.0,
                        y_top - (y_top - spec.ylim[0]) * 0.06,
                        str(z["label"]),
                        ha="center",
                        va="top",
                        fontsize=10.5,
                        fontweight="bold",
                        color=str(z.get("label_color", INK_MUTED)),
                    )

        handles, labels = [], []
        for idx, s in enumerate(spec.series):
            target_ax = ax2 if (ax2 is not None and s.get("axis") == "right") else ax
            xs = s.get("x", spec.x)
            ys = s["y"]
            color = str(s.get("color", SERIES_PALETTE[idx % len(SERIES_PALETTE)]))
            lw = float(
                s.get(
                    "linewidth",
                    FIGURE_STYLE["hero_linewidth"] if idx == 0 else FIGURE_STYLE["baseline_linewidth"],
                )
            )
            # IEEE dual-channel redundancy: automatically assign distinct linestyle + marker when omitted
            ls = str(s.get("linestyle", SERIES_LINESTYLES[idx % len(SERIES_LINESTYLES)]))
            marker = s.get("marker", SERIES_MARKERS[idx % len(SERIES_MARKERS)])
            ms = float(s.get("markersize", FIGURE_STYLE["marker_size"]))
            line = target_ax.plot(
                xs,
                ys,
                label=str(s.get("label", f"Series {idx+1}")),
                color=color,
                linewidth=lw,
                linestyle=ls,
                marker=marker if marker else None,
                markersize=ms,
                zorder=3 + idx,
            )[0]
            handles.append(line)
            labels.append(str(s.get("label", f"Series {idx+1}")))

        _clean_spines(ax, right_axis=has_right)
        if spec.ylim:
            ax.set_ylim(spec.ylim[0], spec.ylim[1])
        _finalize_right_axis(ax2, spec)
        if labels:
            ax.legend(handles, labels, loc="best", frameon=False, handlelength=2.2)

    elif kind == "hist_fit":
        ax2 = _make_right_axis(ax, spec)
        _clean_spines(ax, right_axis=(ax2 is not None))
        handles, labels = [], []
        for idx, s in enumerate(spec.series):
            target_ax = ax2 if (ax2 is not None and s.get("axis") == "right") else ax
            stype = str(s.get("type", "bar"))
            xs = s.get("x", spec.x)
            ys = s["y"]
            color = str(s.get("color", JLU_MUTED_BLUE if stype == "bar" else ACADEMIC_RED))
            lbl = str(s.get("label", ""))
            if stype == "bar":
                width = float(s.get("width", 0.075))
                colors = s.get("colors", color)
                art = target_ax.bar(
                    xs,
                    ys,
                    width=width,
                    color=colors,
                    edgecolor="#FFFFFF",
                    linewidth=0.6,
                    alpha=float(s.get("alpha", 0.88)),
                    label=lbl,
                    zorder=2,
                )
            elif stype == "scatter":
                art = target_ax.scatter(
                    xs,
                    ys,
                    color=color,
                    s=float(s.get("size", 55)),
                    label=lbl,
                    zorder=5,
                )
            else:
                art = target_ax.plot(
                    xs,
                    ys,
                    color=color,
                    linewidth=float(s.get("linewidth", 2.4)),
                    linestyle=str(s.get("linestyle", "-")),
                    label=lbl,
                    zorder=4,
                )[0]
            if lbl:
                handles.append(art)
                labels.append(lbl)
        if spec.ylim:
            ax.set_ylim(spec.ylim[0], spec.ylim[1])
        _finalize_right_axis(ax2, spec)
        if labels:
            ax.legend(handles, labels, loc="best", frameon=False, handlelength=2.2)

    elif kind == "scatter":
        ax2 = _make_right_axis(ax, spec)
        _clean_spines(ax, right_axis=(ax2 is not None))
        handles, labels = [], []
        for idx, s in enumerate(spec.series):
            target_ax = ax2 if (ax2 is not None and s.get("axis") == "right") else ax
            xs = s.get("x", spec.x)
            ys = s["y"]
            color = str(s.get("color", SERIES_PALETTE[idx % len(SERIES_PALETTE)]))
            marker = str(s.get("marker", SERIES_MARKERS[idx % len(SERIES_MARKERS)]))
            raw_size = s.get("size", 58)
            if isinstance(raw_size, list):
                if len(raw_size) != len(xs):
                    plt.close(fig)
                    raise ValueError(f"scatter series[{idx}] size length mismatch ({len(raw_size)} != {len(xs)})")
                size: float | list[float] = [float(v) for v in raw_size]
            else:
                size = float(raw_size)
            lbl = str(s.get("label", ""))
            if s.get("linestyle"):
                target_ax.plot(
                    xs,
                    ys,
                    color=color,
                    linestyle=str(s["linestyle"]),
                    linewidth=float(s.get("linewidth", FIGURE_STYLE["baseline_linewidth"])),
                    zorder=3 + idx,
                )
            pts = target_ax.scatter(
                xs,
                ys,
                color=color,
                marker=marker,
                s=size,
                label=lbl,
                zorder=4 + idx,
            )
            if lbl:
                handles.append(pts)
                labels.append(lbl)
        if spec.ylim:
            ax.set_ylim(spec.ylim[0], spec.ylim[1])
        _finalize_right_axis(ax2, spec)
        if labels:
            ax.legend(handles, labels, loc="best", frameon=False, handlelength=1.8)

    elif kind == "bar":
        ax2 = _make_right_axis(ax, spec)
        _clean_spines(ax, right_axis=(ax2 is not None))
        x_labels = [str(v) for v in spec.x]
        x_pos = np.arange(len(x_labels))
        n_series = max(1, len(spec.series))
        bar_w = min(0.72 / n_series, 0.36)
        left_vals = [float(v) for s in spec.series if s.get("axis") != "right" for v in s["y"]]
        right_vals = [float(v) for s in spec.series if s.get("axis") == "right" for v in s["y"]]
        if left_vals and min(left_vals) < 0:
            ax.axhline(0.0, color=INK_BLACK, linewidth=0.9, zorder=2)
        if ax2 is not None and right_vals and min(right_vals) < 0:
            ax2.axhline(0.0, color=INK_BLACK, linewidth=0.9, zorder=2)
        handles, labels = [], []
        for idx, s in enumerate(spec.series):
            target_ax = ax2 if (ax2 is not None and s.get("axis") == "right") else ax
            offset = (idx - (n_series - 1) / 2.0) * bar_w
            color = str(s.get("color", SERIES_PALETTE[idx % len(SERIES_PALETTE)]))
            lbl = str(s.get("label", ""))
            bars = target_ax.bar(
                x_pos + offset,
                s["y"],
                width=bar_w * 0.92,
                color=color,
                label=lbl,
                zorder=3,
            )
            if lbl:
                handles.append(bars)
                labels.append(lbl)
            if s.get("show_values", True):
                for b in bars:
                    val = b.get_height()
                    is_neg = val < 0
                    target_ax.annotate(
                        f"{val:g}",
                        xy=(b.get_x() + b.get_width() / 2.0, val),
                        xytext=(0, -3 if is_neg else 3),
                        textcoords="offset points",
                        ha="center",
                        va="top" if is_neg else "bottom",
                        fontsize=9.5,
                        fontweight="bold",
                        color=color,
                    )
        ax.set_xticks(x_pos)
        ax.set_xticklabels(x_labels)

        def _auto_bar_ylim(vals: list[float]) -> tuple[float, float]:
            min_y, max_y = min(vals), max(vals)
            span = max(max_y - min(0.0, min_y), abs(max_y), abs(min_y), 1.0)
            y_bot = (min_y - span * 0.20) if min_y < 0 else 0.0
            y_top = (max_y + span * 0.22) if max_y > 0 else span * 0.08
            if y_top <= y_bot:
                y_top = y_bot + 1.0
            return y_bot, y_top

        if spec.ylim:
            ax.set_ylim(spec.ylim[0], spec.ylim[1])
        elif left_vals:
            ax.set_ylim(*_auto_bar_ylim(left_vals))
        if ax2 is not None:
            if spec.ylabel_right:
                ax2.set_ylabel(spec.ylabel_right, color=INK_BLACK)
            if spec.ylim_right:
                ax2.set_ylim(spec.ylim_right[0], spec.ylim_right[1])
            elif right_vals:
                ax2.set_ylim(*_auto_bar_ylim(right_vals))
        if n_series > 1 and labels:
            ax.legend(handles, labels, loc="best", frameon=False, handlelength=1.8)

    else:
        plt.close(fig)
        raise ValueError(f"Unsupported chart kind: {spec.kind!r}")

    if spec.title:
        ax.set_title(spec.title, color=INK_BLACK, pad=10, fontfamily=title_family, fontweight="bold")
    if spec.xlabel:
        ax.set_xlabel(spec.xlabel, color=INK_BLACK)
    if spec.ylabel:
        ax.set_ylabel(spec.ylabel, color=INK_BLACK)

    _apply_annotations(ax, spec.annotations)
    fig.tight_layout(pad=0.8)
    fig.savefig(out_path, dpi=spec.dpi)
    plt.close(fig)
    return out_path
