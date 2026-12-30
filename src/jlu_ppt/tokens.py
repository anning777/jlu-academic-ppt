"""Locked visual design tokens for JLU Blue-White Academic PPT Paradigm."""

from __future__ import annotations

import re

# 16:9 Widescreen Canvas (inches)
SLIDE_WIDTH_IN: float = 13.333
SLIDE_HEIGHT_IN: float = 7.500

# Official Jilin University Publicity Dept Blue & Academic Palette
JLU_BLUE: str = "#144399"          # Exact color from xcb.jlu.edu.cn official .ai
JLU_DEEP_BLUE: str = "#0B2D6B"     # Darker accent border / rule
JLU_NAVY: str = "#0B2545"          # Deep ink navy for seminar headings
JLU_MUTED_BLUE: str = "#4A72B8"    # Secondary chart series / histogram base
JLU_SOFT_BLUE: str = "#EAF1FA"     # Subtle sub-header bar fill
JLU_TABLE_HIGHLIGHT: str = "#EDF3FB"  # Best/proposed row tint

ACADEMIC_RED: str = "#C00000"      # Classic Chinese academic emphasis red & page badge
INK_BLACK: str = "#111827"         # Primary heading & body ink
INK_BODY: str = "#1F2937"          # Secondary body ink
INK_CAPTION: str = "#374151"       # Crisp figure/table caption ink
INK_MUTED: str = "#5B6770"         # Footnotes, secondary metadata, inactive nav
BORDER_BLUE: str = "#C5D3E6"       # Refined structural frame line
BORDER_GRAY: str = "#D4DEE9"       # Subtle divider / panel border
BG_WHITE: str = "#FFFFFF"
BG_SUBTLE: str = "#F7F9FC"         # Soft prose pane background
BG_TAB_INACTIVE: str = "#F1F5F9"   # Inactive bottom chapter tab

# Colorblind-safe semantic accents (Okabe-Ito) for scientific charts only
OKABE_VERMILION: str = "#D55E00"
OKABE_VERMILION_DARK: str = "#A84300"
OKABE_GREEN: str = "#009E73"
OKABE_GREEN_DARK: str = "#006B4F"

# Refined 3-zone pressure analysis tones (strictly for matching multi-zone pressure charts)
ZONE_LOW_BG: str = "#E8F5E9"
ZONE_LOW_HEADER: str = "#2E7D32"
ZONE_MID_BG: str = "#FEF7E0"
ZONE_MID_HEADER: str = "#B7791F"
ZONE_HIGH_BG: str = "#FDECEA"
ZONE_HIGH_HEADER: str = "#C00000"

# Pure JLU Blue-White insight card hierarchy (default for zones_analysis without pressure bands)
BLUE_CARD_ACCENTS: tuple[str, ...] = (JLU_BLUE, "#2B5BB0", JLU_DEEP_BLUE, "#4A72B8")
BLUE_CARD_BADGE_BG: str = "#E8F0FC"
BLUE_CARD_ALT_BG: str = "#FAFCFF"
ALLOWED_ZONE_PALETTES: frozenset[str] = frozenset({"blue", "pressure"})

# Academic Role-Based Open-Source Typography Stack (NSFC Serif-Sans Benchmark)
# Titles: Source Han Serif SC (Noto Serif SC) Bold + IBM Plex Sans
# Body / Diagrams / Tables: Source Han Sans SC (Noto Sans SC) + IBM Plex Sans
# Citations: Times New Roman | Native Equations: Cambria Math
FONT_TITLE_CN: str = "Noto Serif SC"
FONT_TITLE_EN: str = "IBM Plex Sans"
FONT_BODY_CN: str = "Noto Sans SC"
FONT_BODY_EN: str = "IBM Plex Sans"
FONT_TABLE_CN: str = "Noto Sans SC"
FONT_TABLE_EN: str = "IBM Plex Sans"
FONT_CITATION_EN: str = "Times New Roman"
FONT_MATH: str = "Cambria Math"

# Backward-compatible aliases pointing to body & citation roles
FONT_CN: str = FONT_BODY_CN
FONT_EN: str = FONT_BODY_EN
FONT_SERIF_EN: str = FONT_CITATION_EN

# Restrained keyword-only red emphasis thresholds (enforced by Gate 1 overlong_red_emphasis & excessive_red_accent_pages)
RED_EMPHASIS_MAX_SPAN_CHARS: int = 12
RED_EMPHASIS_MAX_RATIO: float = 0.28
MAX_RED_ACCENT_SLIDE_RATIO: float = 0.50
MAX_CONSECUTIVE_RED_SLIDES: int = 3

# Academic figure/table caption de-AI guardrails (enforced by Gate 1 ai_caption_style & caption_too_long)
CAPTION_MAX_CHARS: int = 26
TOC_PROSE_MAX_CHARS: int = 60
TITLE_MAX_CHARS_TOPIC: int = 26
TITLE_MAX_CHARS_CONCLUSION: int = 36
MIN_IMAGE_DPI: float = 150.0
MIN_RASTER_FONT_PT: float = 8.5
MAX_DARK_SLIDE_RATIO: float = 0.35
MAX_SPLIT_LAYOUT_RATIO: float = 0.72
AI_CAPTION_BLACKLIST: tuple[tuple[str, re.Pattern[str]], ...] = (
    ("自绘", re.compile(r"(?<![来各出])自绘")),
    ("据原文……绘制", re.compile(r"(?:^|[\s（(，,；;])据原文.{0,16}(?:绘制|重绘|制作)")),
    (
        "原文 Fig./图",
        re.compile(r"(?:[（(]\s*|(?:^|[\s，,；;]))原文\s*(?:Fig(?:ure)?\.?\s*[A-Za-z]?\d|图\s*[A-Za-z]?\d)", re.IGNORECASE),
    ),
    ("精确值绘制", re.compile(r"精确值.{0,4}绘制")),
    ("直觉示意", re.compile(r"直觉示意")),
)

# Unified Academic Figure Standard (IEEE Transactions rigor + Nature minimalist projection clarity)
# Enforced identically across charts.py and diagrams.py (function_intuition / schematics)
FIGURE_STYLE: dict[str, object] = {
    "dpi": 300,
    # Coordinate system: L-shaped spines (left + bottom only, plus right when twin y-axis), outward ticks
    "spine_linewidth": 1.1,
    "spine_color": INK_BLACK,
    "tick_direction": "out",
    "tick_length": 4.5,
    "tick_width": 1.0,
    "tick_pad": 4.0,
    # Subtle horizontal dashed grid strictly behind data
    "grid_axis": "y",
    "grid_linestyle": "--",
    "grid_color": "#E2E8F0",
    "grid_linewidth": 0.65,
    "grid_alpha": 0.85,
    # Projection-grade typography aligned with Scheme A slide fonts
    "title_size": 13.5,
    "label_size": 12.5,
    "tick_size": 11.0,
    "legend_size": 10.8,
    "annotation_size": 10.8,
    # Frameless legend (Nature standard — never puts a heavy grey box over data)
    "legend_frameon": False,
    # IEEE dual-channel redundancy (color + linestyle + marker) for grayscale & colorblind safety
    "hero_linewidth": 2.4,
    "baseline_linewidth": 1.9,
    "marker_size": 5.5,
    "series_palette": (
        JLU_BLUE,
        ACADEMIC_RED,
        "#5B6770",
        OKABE_GREEN,
        OKABE_VERMILION,
        JLU_MUTED_BLUE,
    ),
    "series_linestyles": ("-", "--", "-.", ":", "-", "--"),
    "series_markers": ("o", "s", "^", "D", "v", "P"),
    # Schematic strokes: solid main flow, dashed container borders, dotted feedback (never overload dash)
    "schematic_primary_lw": 1.25,
    "schematic_container_dash": (0, (6, 4)),
    "schematic_feedback_dash": ":",
}

# Layout Chrome Geometry (inches)
CHROME_LAYOUT: dict[str, dict[str, float]] = {
    "defense": {
        "margin_x": 0.48,
        "header_line_y": 0.92,
        "content_top": 1.06,
        "content_bottom": 6.66,
        "footer_line_y": 6.76,
        "footer_height": 0.74,
    },
    "seminar": {
        "margin_x": 0.52,
        "header_line_y": 0.88,
        "content_top": 1.02,
        "content_bottom": 6.76,
        "footer_line_y": 6.84,
        "footer_height": 0.66,
    },
    "academic": {
        "margin_x": 0.52,
        "header_line_y": 0.88,
        "content_top": 1.02,
        "content_bottom": 6.76,
        "footer_line_y": 6.84,
        "footer_height": 0.66,
    },
}

# Mechanical Anti-AI Guardrails
BANNED_HEX_COLORS: frozenset[str] = frozenset({"FFFF00", "00FF00", "FF00FF", "00FFFF"})

AI_PHRASE_BLACKLIST: tuple[tuple[str, re.Pattern[str]], ...] = (
    ("一句话总结", re.compile(r"一句话总结")),
    ("最有价值的后续方向", re.compile(r"最有价值的后续方向")),
    ("不是……而是……", re.compile(r"不是.{0,18}而是")),
    ("不只是……更是……", re.compile(r"不只是.{0,18}更是")),
    ("值得注意的是", re.compile(r"值得注意的是")),
    ("总的来说", re.compile(r"总的来说")),
    ("从某种意义上", re.compile(r"从某种意义上")),
    ("提供了新的视角", re.compile(r"提供.{0,8}新的视角")),
    ("具有重要意义", re.compile(r"具有重要意义")),
    ("未来可以进一步探索", re.compile(r"未来可以进一步探索")),
    ("赋能", re.compile(r"赋能")),
    ("抓手", re.compile(r"抓手")),
    ("降维打击", re.compile(r"降维打击")),
    ("范式跃迁", re.compile(r"范式跃迁")),
    ("闭环生态", re.compile(r"闭环生态")),
)

ALLOWED_THEMES: frozenset[str] = frozenset({"defense", "seminar", "academic"})

ALLOWED_TITLE_STYLES: frozenset[str] = frozenset({"topic", "conclusion"})

ALLOWED_PAPER_TYPES: frozenset[str] = frozenset(
    {
        "methods",
        "engineering",
        "discovery",
        "resource",
        "empirical",
        "review",
    }
)

PAPER_TYPE_LABELS: dict[str, str] = {
    "methods": "方法与算法类（问题痛点 → 建模求解 → 对比消融 → 适用边界）",
    "engineering": "工程与系统设计类（工况瓶颈 → 设计方案 → 多工况实证 → 工程落地）",
    "discovery": "机理发现与基础研究类（科学问题 → 直接证据 → 机理验证 → 理论边界）",
    "resource": "数据集与基准平台类（领域缺口 → 构建与质控 → 基准评测 → 共享维护）",
    "empirical": "实证与干预评估类（研究设计 → 样本与统计 → 主效应与稳健性 → 外推边界）",
    "review": "综述与开题文献类（分类维度 → 演进脉络与矩阵 → 核心共识与缺口 → 研究切入点）",
}

ALLOWED_RENDER_MODES: frozenset[str] = frozenset({"auto", "origin", "native", "image"})
ALLOWED_DIAGRAM_RENDER_MODES: frozenset[str] = frozenset({"auto", "native", "image"})
ORIGIN_EXPORT_DPI: int = 600
CHART_CHANNEL_TAG_PREFIX: str = "jlu-ppt:chart_channel="

ALLOWED_INSET_TARGETS: frozenset[str] = frozenset({"top_right", "bottom_right", "top_left", "bottom_left"})

ALLOWED_LAYOUTS: frozenset[str] = frozenset(
    {
        "cover",
        "toc",
        "framework",
        "theory_result",
        "prose_table",
        "prose_figure",
        "figure_table",
        "top_bottom",
        "hero_figure",
        "dual_figure",
        "metrics_grid",
        "zones_analysis",
        "key_claim",
        "lit_matrix",
        "timeline",
        "gantt",
        "achievements",
        "closing",
    }
)

ALLOWED_DIAGRAM_KINDS: frozenset[str] = frozenset(
    {
        "roadmap",
        "dual_loop",
        "function_intuition",
        "block_flow",
    }
)


def hex_to_rgb_tuple(hex_color: str) -> tuple[int, int, int]:
    """Convert '#RRGGBB' or 'RRGGBB' to (r, g, b) ints."""
    clean = hex_color.strip().lstrip("#")
    if len(clean) != 6:
        raise ValueError(f"Invalid hex color: {hex_color!r}")
    return int(clean[0:2], 16), int(clean[2:4], 16), int(clean[4:6], 16)
