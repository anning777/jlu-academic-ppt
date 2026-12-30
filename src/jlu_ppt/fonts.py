"""Unified Matplotlib font discovery & registration for JLU Academic Typography Stack."""

from __future__ import annotations

import os
from pathlib import Path

from matplotlib import font_manager as fm
import matplotlib.pyplot as plt

from .tokens import FIGURE_STYLE, FONT_BODY_CN, FONT_BODY_EN, FONT_TITLE_CN, FONT_TITLE_EN

_USER_FONT_PATTERNS: tuple[str, ...] = (
    "IBMPlexSans-*.ttf",
    "NotoSerifSC-*.otf",
    "NotoSerifSC-*.ttf",
    "NotoSansSC-*.otf",
    "NotoSansSC-*.ttf",
)

_REGISTERED: bool = False

# Concrete font family lists: prefer Noto + IBM Plex; retain Microsoft YaHei / SimHei as ordered CJK fallback
MPL_BODY_FONT_FAMILY: list[str] = [FONT_BODY_CN, FONT_BODY_EN, "Microsoft YaHei", "SimHei", "DejaVu Sans"]
MPL_TITLE_FONT_FAMILY: list[str] = [FONT_TITLE_CN, FONT_TITLE_EN, "Microsoft YaHei", "SimHei", "DejaVu Serif"]


def ensure_user_fonts_registered() -> None:
    """Register installed Windows per-user open-source fonts once with Matplotlib's fontManager."""
    global _REGISTERED
    if _REGISTERED:
        return
    _REGISTERED = True

    local_app_data = os.environ.get("LOCALAPPDATA")
    if not local_app_data:
        return
    user_fonts = Path(local_app_data) / "Microsoft" / "Windows" / "Fonts"
    if not user_fonts.is_dir():
        return

    existing = {Path(f.fname).resolve() for f in fm.fontManager.ttflist if getattr(f, "fname", None)}
    for pattern in _USER_FONT_PATTERNS:
        for fp in sorted(user_fonts.glob(pattern)):
            try:
                resolved = fp.resolve()
                if resolved not in existing:
                    fm.fontManager.addfont(str(resolved))
                    existing.add(resolved)
            except Exception:
                continue


def resolve_available_family(candidates: list[str]) -> list[str]:
    """Keep installed families while omitting weightless SimHei whenever Noto or YaHei is present."""
    ensure_user_fonts_registered()
    installed = {f.name for f in fm.fontManager.ttflist}
    picked = [name for name in candidates if name in installed]
    if not picked:
        return ["DejaVu Sans"]
    has_bold_cjk = any(name in picked for name in (FONT_BODY_CN, FONT_TITLE_CN, "Microsoft YaHei"))
    if has_bold_cjk:
        picked = [n for n in picked if n != "SimHei"]
    if picked[0] in (FONT_BODY_CN, FONT_TITLE_CN):
        picked = [n for n in picked if n != "Microsoft YaHei"]
    return picked or ["DejaVu Sans"]


def configure_jlu_matplotlib_fonts() -> tuple[list[str], list[str]]:
    """Configure Matplotlib rcParams for JLU Blue-White charts & diagrams with unified IEEE+Nature rules."""
    body_family = resolve_available_family(MPL_BODY_FONT_FAMILY)
    title_family = resolve_available_family(MPL_TITLE_FONT_FAMILY)
    plt.rcParams.update(
        {
            "font.family": body_family,
            "font.sans-serif": body_family,
            "mathtext.fontset": "stixsans",
            "axes.unicode_minus": False,
            "axes.edgecolor": FIGURE_STYLE["spine_color"],
            "axes.linewidth": FIGURE_STYLE["spine_linewidth"],
            "axes.labelsize": FIGURE_STYLE["label_size"],
            "axes.titlesize": FIGURE_STYLE["title_size"],
            "axes.titleweight": "bold",
            "xtick.labelsize": FIGURE_STYLE["tick_size"],
            "ytick.labelsize": FIGURE_STYLE["tick_size"],
            "xtick.direction": FIGURE_STYLE["tick_direction"],
            "ytick.direction": FIGURE_STYLE["tick_direction"],
            "xtick.major.size": FIGURE_STYLE["tick_length"],
            "ytick.major.size": FIGURE_STYLE["tick_length"],
            "xtick.major.width": FIGURE_STYLE["tick_width"],
            "ytick.major.width": FIGURE_STYLE["tick_width"],
            "xtick.major.pad": FIGURE_STYLE["tick_pad"],
            "ytick.major.pad": FIGURE_STYLE["tick_pad"],
            "legend.fontsize": FIGURE_STYLE["legend_size"],
            "legend.frameon": FIGURE_STYLE["legend_frameon"],
            "grid.color": FIGURE_STYLE["grid_color"],
            "grid.linewidth": FIGURE_STYLE["grid_linewidth"],
            "grid.linestyle": FIGURE_STYLE["grid_linestyle"],
            "figure.facecolor": "#FFFFFF",
            "axes.facecolor": "#FFFFFF",
            "savefig.facecolor": "#FFFFFF",
            "pdf.fonttype": 42,
            "ps.fonttype": 42,
            "svg.fonttype": "none",
        }
    )
    return body_family, title_family


def apply_jlu_axes_style(ax, *, right_axis: bool = False, grid_axis: str = "y") -> None:
    """Apply the single locked L-spine, outward-tick, subtle dashed-grid rule to any Matplotlib Axes."""
    ax.spines["top"].set_visible(False)
    if not right_axis:
        ax.spines["right"].set_visible(False)
    else:
        ax.spines["right"].set_visible(True)
        ax.spines["right"].set_color(str(FIGURE_STYLE["spine_color"]))
        ax.spines["right"].set_linewidth(float(FIGURE_STYLE["spine_linewidth"]))
    for side in ("left", "bottom"):
        ax.spines[side].set_color(str(FIGURE_STYLE["spine_color"]))
        ax.spines[side].set_linewidth(float(FIGURE_STYLE["spine_linewidth"]))
    ax.tick_params(
        axis="both",
        which="major",
        direction=str(FIGURE_STYLE["tick_direction"]),
        length=float(FIGURE_STYLE["tick_length"]),
        width=float(FIGURE_STYLE["tick_width"]),
        pad=float(FIGURE_STYLE["tick_pad"]),
        colors=str(FIGURE_STYLE["spine_color"]),
    )
    if grid_axis in ("x", "y", "both"):
        ax.grid(
            axis=grid_axis,
            linestyle=str(FIGURE_STYLE["grid_linestyle"]),
            color=str(FIGURE_STYLE["grid_color"]),
            linewidth=float(FIGURE_STYLE["grid_linewidth"]),
            alpha=float(FIGURE_STYLE["grid_alpha"]),
            zorder=0,
        )
        ax.set_axisbelow(True)
