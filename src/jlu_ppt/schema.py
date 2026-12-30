"""Declarative DeckSpec / SlideSpec schema and YAML loader."""

from __future__ import annotations

import csv
import hashlib
import json
import math
import posixpath
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any
from zipfile import ZipFile

import yaml
from lxml import etree

from .tokens import (
    ALLOWED_DIAGRAM_KINDS,
    ALLOWED_DIAGRAM_RENDER_MODES,
    ALLOWED_INSET_TARGETS,
    ALLOWED_LAYOUTS,
    ALLOWED_PAPER_TYPES,
    ALLOWED_RENDER_MODES,
    ALLOWED_THEMES,
    ALLOWED_TITLE_STYLES,
    ALLOWED_ZONE_PALETTES,
    CHROME_LAYOUT,
)

_EMPHASIS_TOKEN_RE = re.compile(r"(==(?:(?!==).)+==|\*\*(?:(?!\*\*).)+\*\*)", re.DOTALL)
_SCRIPT_TOKEN_RE = re.compile(r"(_\{[^{}]+\}|\^\{[^{}]+\})")


@dataclass(frozen=True)
class TextSegment:
    """Inline rich-text segment parsed from ==red== / **blue** and _{sub} / ^{sup} markup."""

    text: str
    emphasis: str = "normal"  # "normal" | "red" | "blue"
    script: str = "normal"  # "normal" | "sub" | "sup"


def _split_scripts(text: str, emphasis: str) -> list[TextSegment]:
    segments: list[TextSegment] = []
    pos = 0
    for match in _SCRIPT_TOKEN_RE.finditer(text):
        if match.start() > pos:
            segments.append(TextSegment(text[pos : match.start()], emphasis, "normal"))
        token = match.group(0)
        kind = "sub" if token.startswith("_") else "sup"
        segments.append(TextSegment(token[2:-1], emphasis, kind))
        pos = match.end()
    if pos < len(text):
        segments.append(TextSegment(text[pos:], emphasis, "normal"))
    return [seg for seg in segments if seg.text]


def parse_emphasis_runs(text: str) -> list[TextSegment]:
    """Split text into normal, ==academic red==, **JLU blue**, and _{sub}/^{sup} segments."""
    if not text:
        return []
    segments: list[TextSegment] = []
    pos = 0
    for match in _EMPHASIS_TOKEN_RE.finditer(text):
        if match.start() > pos:
            segments.extend(_split_scripts(text[pos : match.start()], "normal"))
        token = match.group(0)
        emphasis = "red" if token.startswith("==") else "blue"
        segments.extend(_split_scripts(token[2:-2], emphasis))
        pos = match.end()
    if pos < len(text):
        segments.extend(_split_scripts(text[pos:], "normal"))
    return [seg for seg in segments if seg.text]


def strip_emphasis_markup(text: str) -> str:
    """Return plain text with == and ** markers stripped."""
    return "".join(seg.text for seg in parse_emphasis_runs(text))


def strip_emphasis_keep_scripts(text: str) -> str:
    """Strip == and ** emphasis markers while preserving _{sub}/^{sup} notation."""
    if not text:
        return ""
    out: list[str] = []
    pos = 0
    for match in _EMPHASIS_TOKEN_RE.finditer(text):
        if match.start() > pos:
            out.append(text[pos : match.start()])
        out.append(match.group(0)[2:-2])
        pos = match.end()
    if pos < len(text):
        out.append(text[pos:])
    return "".join(out)


@dataclass
class TermEntry:
    """Single canonical terminology record enforced across slides, captions, and speaker notes."""

    canonical: str
    definition: str = ""
    banned_variants: list[str] = field(default_factory=list)


@dataclass
class StorylineSpec:
    """Deck-level narrative planning: paper type, core thesis, chapter logic, audience, and terminology ledger."""

    core_thesis: str = ""
    chapter_logic: list[str] = field(default_factory=list)
    audience: str = ""
    paper_type: str = ""  # "" | "methods" | "engineering" | "discovery" | "resource" | "empirical" | "review"
    terminology: list[TermEntry] = field(default_factory=list)


@dataclass
class InsetZoomSpec:
    """Normalized [x, y, w, h] crop region & callout placement for local zoom magnification."""

    box: list[float]
    target: str = "top_right"  # "top_right" | "bottom_right" | "top_left" | "bottom_left"
    label: str = ""
    border_color: str = "#C00000"
    scale: float = 0.36


@dataclass
class TimelineItem:
    """Single chronological stage in a research-evolution timeline slide."""

    year: str
    title: str
    detail: str = ""
    highlight: bool = False


@dataclass
class GanttItem:
    """Single task bar in a thesis/proposal schedule Gantt slide (1-based inclusive periods)."""

    phase: str
    task: str
    start: int
    end: int
    milestone: str = ""
    highlight: bool = False


@dataclass
class AchievementItem:
    """Single publication, patent, or award entry in an achievements slide."""

    category: str
    citation: str
    venue: str = ""
    status: str = ""
    highlight: bool = False


@dataclass
class DeckMeta:
    title: str
    subtitle_en: str = ""
    presenter: str = "汇报人"
    advisor: str = ""
    date: str = ""
    theme: str = "defense"  # "defense" | "seminar" | "academic"
    college: str = "吉林大学 XX 学院"
    event_label: str = "课题组学术汇报"
    show_college_brand: bool = True
    show_campus_bg: bool = True
    title_style: str = "topic"  # "topic" | "conclusion"
    storyline: StorylineSpec | None = None


@dataclass
class TableSpec:
    headers: list[str]
    rows: list[list[str]]
    highlight_rows: list[int] = field(default_factory=list)
    left_align_cols: list[int] = field(default_factory=lambda: [0])
    caption: str = ""
    note: str = ""
    col_widths_ratio: list[float] | None = None


@dataclass
class ChartSpec:
    """Declarative specification for unified JLU Blue-White charts (Origin 2027 default)."""

    kind: str  # "line" | "bar" | "scatter" | "hist_fit" | "multi_zone"
    title: str = ""
    xlabel: str = ""
    ylabel: str = ""
    ylabel_right: str = ""
    x: list[Any] = field(default_factory=list)
    series: list[dict[str, Any]] = field(default_factory=list)
    zones: list[dict[str, Any]] = field(default_factory=list)
    annotations: list[dict[str, Any]] = field(default_factory=list)
    ylim: list[float] | None = None
    ylim_right: list[float] | None = None
    figsize: list[float] | None = None
    dpi: int = 300
    render_mode: str = "auto"  # "auto" (Origin) | "origin" | "native" | "image"
    source_note: str = ""
    data_file: str = ""  # optional external raw data source (.csv / .tsv / .xlsx)
    sheet: str = ""  # optional Excel sheet name when data_file is .xlsx
    x_col: str = ""  # optional shared X column name when data_file is set
    source_sha256: str = ""  # SHA-256 of raw data_file bytes when bound
    resolved_data_file: str = ""  # absolute resolved path of data_file when bound


@dataclass
class DiagramSpec:
    """Declarative specification for JLU Blue-White academic diagrams (native PPTX shapes or 300 DPI image)."""

    kind: str  # "roadmap" | "dual_loop" | "function_intuition" | "block_flow"
    config: dict[str, Any] = field(default_factory=dict)
    figsize: list[float] | None = None
    dpi: int = 300
    render_mode: str = "auto"  # "auto" | "native" | "image"


NATIVE_CHART_KINDS: frozenset[str] = frozenset({"bar", "line", "scatter"})
NATIVE_DIAGRAM_KINDS: frozenset[str] = frozenset({"roadmap", "block_flow", "dual_loop"})


def _is_non_uniform_numeric_x(xs: list[Any]) -> bool:
    """Detect numeric x axes with unequal intervals that a category line chart would distort."""
    if len(xs) < 3:
        return False
    nums: list[float] = []
    for v in xs:
        if isinstance(v, bool) or not isinstance(v, (int, float)):
            return False
        nums.append(float(v))
    diffs = [nums[i + 1] - nums[i] for i in range(len(nums) - 1)]
    first = diffs[0]
    if first == 0:
        return any(d != 0 for d in diffs)
    return any(abs(d - first) > 1e-2 * max(abs(first), 1e-9) for d in diffs[1:])


def native_chart_incompatibilities(ch: ChartSpec) -> list[str]:
    """Single source of truth for features unsupported by PowerPoint native chart generation."""
    reasons: list[str] = []
    kind = ch.kind.lower()
    if kind not in NATIVE_CHART_KINDS:
        reasons.append(f"chart.kind {ch.kind!r} 不支持原生图表渲染")
    has_right_axis = (
        any(s.get("axis") == "right" for s in ch.series)
        or bool(ch.ylabel_right.strip())
        or ch.ylim_right is not None
    )
    if has_right_axis:
        reasons.append("原生图表暂不支持双纵轴（axis='right' / ylabel_right / ylim_right），请改用 render_mode='auto' 或 'image'")
    if ch.zones:
        reasons.append("原生图表暂不支持背景分区色带（zones），请改用 render_mode='auto' 或 'image'")
    if ch.annotations:
        reasons.append("原生图表暂不支持箭头标注（annotations），请改用 render_mode='auto' 或 'image'")
    if kind == "line" and ch.series:
        first_x = ch.series[0].get("x", ch.x)
        if any(s.get("x", ch.x) != first_x for s in ch.series[1:]):
            reasons.append("原生折线图要求各系列共享横坐标，独立横坐标请改用 scatter 或 render_mode='image'")
        elif _is_non_uniform_numeric_x(first_x):
            reasons.append("非等距数值横坐标在分类折线图中会被等距拉伸，请改用 scatter 或 render_mode='image'")
    return reasons


def should_use_origin_chart(ch: ChartSpec, *, origin_available: bool = True) -> bool:
    """Single source of truth deciding whether ChartSpec routes to Origin 2027."""
    mode = ch.render_mode.lower()
    if mode == "origin":
        return True
    if mode == "auto":
        return bool(origin_available)
    return False


def should_use_native_chart(ch: ChartSpec, *, origin_available: bool = True) -> bool:
    """Single source of truth deciding whether ChartSpec renders as a native editable PPTX chart."""
    mode = ch.render_mode.lower()
    if mode == "native":
        return not native_chart_incompatibilities(ch)
    if mode == "auto" and not origin_available:
        return not native_chart_incompatibilities(ch)
    return False


def chart_data_fingerprint(ch: ChartSpec) -> str:
    """Compute a deterministic SHA-256 provenance digest of chart numerical/category data."""
    payload = {
        "kind": ch.kind.lower(),
        "x": ch.x,
        "series": [
            {
                "label": str(s.get("label", "")),
                "type": str(s.get("type", "")),
                "axis": str(s.get("axis", "left")),
                "x": s.get("x"),
                "y": s.get("y"),
            }
            for s in ch.series
        ],
        "zones": ch.zones,
        "ylim": ch.ylim,
        "ylim_right": ch.ylim_right,
        "source_sha256": ch.source_sha256,
    }
    raw = json.dumps(payload, ensure_ascii=False, sort_keys=True, separators=(",", ":")).encode("utf-8")
    return hashlib.sha256(raw).hexdigest()


def should_use_native_diagram(diag: DiagramSpec) -> bool:
    """Single source of truth deciding whether DiagramSpec renders as native editable PPTX shapes."""
    mode = diag.render_mode.lower()
    if mode == "image":
        return False
    kind = diag.kind.lower()
    if mode == "native":
        return kind in NATIVE_DIAGRAM_KINDS
    return kind in NATIVE_DIAGRAM_KINDS


@dataclass
class MetricBlock:
    title: str
    items: list[str]


@dataclass
class ZoneItem:
    level: str = "blue"  # "blue" (default) | "low" | "mid" | "high" (only for zone_palette="pressure")
    header: str = ""
    body: str = ""


@dataclass
class FrameworkLayer:
    label: str
    nodes: list[str]
    parent: str = ""
    side_note: str = ""
    methods: list[str] = field(default_factory=list)
    highlight: bool = False


@dataclass
class SlideSpec:
    id: str
    layout: str
    title: str = ""
    section_index: int | None = None  # 0-based index into DeckSpec.sections
    # Common content fields
    prose: str = ""
    bullets: list[str] = field(default_factory=list)
    takeaways: list[dict[str, Any]] = field(default_factory=list)
    equations: list[str] = field(default_factory=list)
    equation_notes: list[str] = field(default_factory=list)
    left_title: str = "理论依据"
    right_title: str = "结果展示"
    figure_path: str = ""
    figure_caption: str = ""
    chart: ChartSpec | None = None
    diagram: DiagramSpec | None = None
    # Secondary visual slot (for dual_figure)
    figure_path_right: str = ""
    figure_caption_right: str = ""
    chart_right: ChartSpec | None = None
    diagram_right: DiagramSpec | None = None
    table: TableSpec | None = None
    metrics: list[MetricBlock] = field(default_factory=list)
    zones: list[ZoneItem] = field(default_factory=list)
    zone_palette: str = "blue"  # "blue" (pure JLU blue-white insight cards) | "pressure" (traffic-light bands)
    framework_layers: list[FrameworkLayer] = field(default_factory=list)
    framework_side_label: str = ""
    framework_render_mode: str = "auto"  # "auto" | "native" | "image"
    figure_position: str = "right"  # for prose_figure / figure_table ("left" | "right")
    figure_ratio: float | None = None  # optional visual width ratio override (0.35..0.78)
    # v6 narrative & expanded academic layout fields
    message: str = ""  # one-line core claim for script outline & key_claim fallback (not a body top banner)
    evidence: str = ""  # provenance / paper / experiment reference
    claim: str = ""  # hero statement for key_claim layout
    inset_zoom: InsetZoomSpec | None = None
    timeline_items: list[TimelineItem] = field(default_factory=list)
    gantt_periods: list[str] = field(default_factory=list)
    gantt_items: list[GanttItem] = field(default_factory=list)
    achievements: list[AchievementItem] = field(default_factory=list)
    closing_zh: str = "恳请各位老师批评指正"
    closing_en: str = "Thank you for listening"
    # Companion Word script & PPT speaker notes
    speaker_notes: str = ""
    word_detail: str = ""
    qa_prep: list[dict[str, str]] = field(default_factory=list)


def prose_figure_takeaway_layout(
    theme: str,
    prose_text: str,
    n_takeaways: int,
    avail_h: float | None = None,
    *,
    takeaways: list[dict[str, str]] | None = None,
    prose_w: float | None = None,
) -> tuple[float, float, float]:
    """Compute (prose_h, tk_gap, tk_h) in inches identically for DeckSpec validation and DeckBuilder."""
    chrome = CHROME_LAYOUT.get(theme, CHROME_LAYOUT["defense"])
    h = float(avail_h) if avail_h is not None else (chrome["content_bottom"] - chrome["content_top"])
    prose_cap = h * (0.35 if n_takeaways >= 4 else 0.42)
    prose_min = 1.18 if n_takeaways >= 4 else 1.05
    prose_h = min(prose_cap, max(prose_min, 0.48 + (len(strip_emphasis_markup(prose_text)) / 22.0) * 0.28))
    tk_gap = 0.12 if n_takeaways >= 4 else 0.16
    tk_avail = h - 0.10 - prose_h - 0.16 - 0.10
    raw_tk_h = (tk_avail - tk_gap * max(n_takeaways - 1, 0)) / max(n_takeaways, 1)
    # Cap short takeaway cards so 1-3 brief items stay crisp, while letting long takeaways expand as needed
    base_cap = 1.48 if n_takeaways <= 2 else (1.30 if n_takeaways == 3 else 1.12)
    needed_tk_h = 0.0
    if takeaways:
        box_w_pt = max(1.8, (float(prose_w) if prose_w is not None else 4.6) - 0.24) * 72.0
        lbl_pt = 12.0 if n_takeaways >= 4 else 13.0
        body_pt = 11.8 if n_takeaways >= 4 else 13.0
        pad_in = 0.22 if n_takeaways >= 4 else 0.30
        for tk in takeaways:
            h_pt = 0.0
            lbl = strip_emphasis_markup(str(tk.get("label", ""))).strip()
            body = strip_emphasis_markup(str(tk.get("body", ""))).strip()
            for txt, sz in ((lbl, lbl_pt), (body, body_pt)):
                if not txt:
                    continue
                for line in txt.splitlines():
                    w_pt = sum(sz if ("\u4e00" <= ch <= "\u9fff") else sz * 0.55 for ch in line)
                    n_ln = max(1, math.ceil(w_pt / box_w_pt))
                    h_pt += n_ln * sz * 1.40
            if lbl and body:
                h_pt += 4.0
            needed_tk_h = max(needed_tk_h, h_pt / 72.0 + pad_in)
    tk_cap = max(base_cap, needed_tk_h)
    tk_h = min(raw_tk_h, tk_cap)
    return prose_h, tk_gap, tk_h


def _validate_diagram_spec(diag: DiagramSpec, prefix: str) -> list[str]:
    errors: list[str] = []
    if diag.kind not in ALLOWED_DIAGRAM_KINDS:
        return [f"{prefix}: unsupported diagram kind {diag.kind!r}; expected one of {sorted(ALLOWED_DIAGRAM_KINDS)}"]
    if diag.render_mode not in ALLOWED_DIAGRAM_RENDER_MODES:
        errors.append(f"{prefix}: unsupported diagram render_mode {diag.render_mode!r}")
    elif diag.render_mode == "native" and diag.kind.lower() not in NATIVE_DIAGRAM_KINDS:
        errors.append(f"{prefix}: diagram kind {diag.kind!r} does not support native shape rendering")
    if diag.dpi <= 0:
        errors.append(f"{prefix}: diagram.dpi must be positive, got {diag.dpi}")
    if diag.figsize is not None:
        if len(diag.figsize) != 2 or any(v <= 0 for v in diag.figsize):
            errors.append(f"{prefix}: diagram.figsize must be two positive numbers")
    kind = diag.kind.lower()
    cfg = diag.config or {}
    if kind == "roadmap":
        layers = cfg.get("layers")
        if not isinstance(layers, list) or not (1 <= len(layers) <= 6):
            errors.append(f"{prefix}: roadmap diagram requires 1-6 layers")
        elif any(not isinstance(it, dict) or not str(it.get("label", "")).strip() for it in layers):
            errors.append(f"{prefix}: every roadmap layer must be a mapping with a non-empty 'label'")
    elif kind == "block_flow":
        blocks = cfg.get("blocks")
        if not isinstance(blocks, list) or not blocks:
            errors.append(f"{prefix}: block_flow diagram requires at least 1 block")
        elif any(not isinstance(it, dict) for it in blocks):
            errors.append(f"{prefix}: every block_flow entry must be a mapping")
        else:
            n_blk = len(blocks)
            canvas_w = float(diag.figsize[0]) if (diag.figsize and len(diag.figsize) == 2 and diag.figsize[0] > 0) else 11.8
            gap = 0.28 if n_blk >= 6 else 0.42
            bw = (canvas_w - 0.40 - gap * (n_blk - 1)) / n_blk
            if n_blk > 8 or bw < 0.90:
                errors.append(
                    f"{prefix}: block_flow has too many blocks ({n_blk}) for width {canvas_w:g} in (block width {bw:.2f} in < 0.90 in)"
                )
    elif kind == "function_intuition":
        preset = str(cfg.get("preset", "logit_sensitivity")).lower()
        if preset not in {"logit_sensitivity", "potential_peak"}:
            errors.append(f"{prefix}: unsupported function_intuition preset {preset!r}")
    return errors


def validate_chart_spec(ch: ChartSpec, prefix: str = "") -> list[str]:
    """Validate chart category & series lengths consistently for schema loading and plotting."""
    errors: list[str] = []
    head = f"{prefix}: " if prefix else ""
    if ch.render_mode not in ALLOWED_RENDER_MODES:
        errors.append(f"{head}chart.render_mode must be one of {sorted(ALLOWED_RENDER_MODES)}, got {ch.render_mode!r}")
    elif ch.render_mode.lower() == "native":
        for reason in native_chart_incompatibilities(ch):
            errors.append(f"{head}{reason}")
    if ch.dpi <= 0:
        errors.append(f"{head}chart.dpi must be positive, got {ch.dpi}")
    if ch.figsize is not None and (len(ch.figsize) != 2 or any(v <= 0 for v in ch.figsize)):
        errors.append(f"{head}chart.figsize must be two positive numbers")
    if not ch.series:
        return errors + [f"{head}chart.series must not be empty"]
    kind = ch.kind.lower()
    if kind == "bar":
        if not isinstance(ch.x, list) or not ch.x:
            return [f"{head}bar chart requires a non-empty x category list"]
        expected_x = [str(v) for v in ch.x]
        for s_idx, series in enumerate(ch.series):
            ys = series.get("y")
            if not isinstance(ys, list) or len(ys) != len(expected_x):
                errors.append(
                    f"{head}chart.series[{s_idx}] bar length mismatch (x={len(expected_x)}, y={len(ys) if isinstance(ys, list) else 0})"
                )
            if "x" in series:
                sx = series["x"]
                if not isinstance(sx, list) or [str(v) for v in sx] != expected_x:
                    errors.append(
                        f"{head}chart.series[{s_idx}].x must match bar chart x categories ({expected_x})"
                    )
        return errors

    for s_idx, series in enumerate(ch.series):
        ys = series.get("y")
        xs = series.get("x", ch.x)
        if not isinstance(ys, list) or not ys:
            errors.append(f"{head}chart.series[{s_idx}].y must be a non-empty list")
        elif not isinstance(xs, list) or len(xs) != len(ys):
            errors.append(
                f"{head}chart.series[{s_idx}] length mismatch (x={len(xs) if isinstance(xs, list) else 0}, y={len(ys)})"
            )
    return errors


@dataclass
class DeckSpec:
    meta: DeckMeta
    sections: list[str]
    slides: list[SlideSpec]
    source_path: Path | None = None

    def validate(self) -> list[str]:
        errors: list[str] = []
        if self.meta.theme not in ALLOWED_THEMES:
            errors.append(f"Unsupported theme {self.meta.theme!r}; expected one of {sorted(ALLOWED_THEMES)}")
        if self.meta.title_style not in ALLOWED_TITLE_STYLES:
            errors.append(
                f"Unsupported title_style {self.meta.title_style!r}; expected one of {sorted(ALLOWED_TITLE_STYLES)}"
            )
        if not self.meta.title.strip():
            errors.append("meta.title must not be empty")
        if self.meta.storyline is not None:
            sl = self.meta.storyline
            if sl.paper_type and sl.paper_type not in ALLOWED_PAPER_TYPES:
                errors.append(
                    f"Unsupported storyline.paper_type {sl.paper_type!r}; expected one of {sorted(ALLOWED_PAPER_TYPES)}"
                )
            seen_canonicals: set[str] = set()
            canonical_by_idx = {
                idx: t.canonical.strip()
                for idx, t in enumerate(sl.terminology, 1)
                if t.canonical.strip()
            }
            for t_idx, term in enumerate(sl.terminology, 1):
                canon = term.canonical.strip()
                if not canon:
                    errors.append(f"storyline.terminology[{t_idx}] requires a non-empty canonical term")
                    continue
                key = canon.lower()
                if key in seen_canonicals:
                    errors.append(f"Duplicate canonical term {canon!r} in storyline.terminology")
                seen_canonicals.add(key)
                other_canonicals_lower = {
                    c.lower() for other_idx, c in canonical_by_idx.items() if other_idx != t_idx
                }
                for variant in term.banned_variants:
                    clean_v = variant.strip()
                    if not clean_v:
                        errors.append(f"storyline.terminology[{t_idx}] contains an empty banned_variant")
                    elif clean_v == canon or clean_v.lower() in other_canonicals_lower:
                        errors.append(
                            f"storyline.terminology[{t_idx}] banned_variant {clean_v!r} conflicts with a canonical term"
                        )
        if len(self.sections) > 8:
            errors.append(f"sections supports at most 8 chapters for legible footer navigation, got {len(self.sections)}")
        if not self.slides:
            errors.append("slides must contain at least one slide")
        seen_ids: set[str] = set()
        for idx, slide in enumerate(self.slides, 1):
            if not slide.id.strip():
                errors.append(f"Slide #{idx} has empty id")
            elif slide.id in seen_ids:
                errors.append(f"Duplicate slide id {slide.id!r}")
            seen_ids.add(slide.id)
            if slide.layout not in ALLOWED_LAYOUTS:
                errors.append(f"Slide {slide.id} has unknown layout {slide.layout!r}")
            if slide.section_index is not None:
                if not (0 <= slide.section_index < len(self.sections)):
                    errors.append(
                        f"Slide {slide.id} section_index={slide.section_index} out of range (sections={len(self.sections)})"
                    )
            has_primary_vis = slide.chart is not None or slide.diagram is not None or bool(slide.figure_path)
            has_right_vis = (
                slide.chart_right is not None
                or slide.diagram_right is not None
                or bool(slide.figure_path_right)
            )
            if slide.layout == "prose_table" and slide.table is None:
                errors.append(f"Slide {slide.id} (prose_table) requires a table")
            if slide.layout == "figure_table" and (slide.table is None or not has_primary_vis):
                errors.append(f"Slide {slide.id} (figure_table) requires both a table and a chart/diagram/figure_path")
            if slide.layout in ("hero_figure", "top_bottom") and not has_primary_vis:
                errors.append(f"Slide {slide.id} ({slide.layout}) requires a chart, diagram, or figure_path")
            if slide.layout == "dual_figure" and (not has_primary_vis or not has_right_vis):
                errors.append(
                    f"Slide {slide.id} (dual_figure) requires both primary and right visuals (figure_path/chart/diagram)"
                )
            if slide.figure_ratio is not None and not (0.35 <= slide.figure_ratio <= 0.78):
                errors.append(f"Slide {slide.id}: figure_ratio={slide.figure_ratio} must be between 0.35 and 0.78")
            if slide.layout == "prose_figure" and slide.takeaways:
                if len(slide.takeaways) > 5:
                    errors.append(f"Slide {slide.id} (prose_figure) supports at most 5 takeaways, got {len(slide.takeaways)}")
                if slide.bullets or slide.equations:
                    errors.append(
                        f"Slide {slide.id} (prose_figure) cannot combine 'takeaways' with 'bullets' or 'equations'"
                    )
                _, _, tk_h = prose_figure_takeaway_layout(
                    self.meta.theme,
                    slide.prose,
                    len(slide.takeaways),
                    takeaways=slide.takeaways,
                )
                if tk_h < 0.42:
                    errors.append(
                        f"Slide {slide.id} (prose_figure) takeaways card height too small ({tk_h:.2f} in < 0.42 in); reduce takeaways or prose length"
                    )
            if slide.layout == "top_bottom":
                if len(slide.takeaways) > 4:
                    errors.append(f"Slide {slide.id} (top_bottom) supports at most 4 takeaways, got {len(slide.takeaways)}")
                bottom_modes = sum(bool(x) for x in (slide.table is not None, bool(slide.equations), bool(slide.takeaways)))
                if bottom_modes > 1:
                    errors.append(
                        f"Slide {slide.id} (top_bottom) accepts at most one bottom mode among table, equations, and takeaways"
                    )
            if slide.layout == "framework" and len(slide.framework_layers) > 6:
                errors.append(
                    f"Slide {slide.id} (framework) supports at most 6 roadmap stages per slide, got {len(slide.framework_layers)}"
                )
            if slide.framework_render_mode not in ALLOWED_DIAGRAM_RENDER_MODES:
                errors.append(f"Slide {slide.id}: unsupported framework_render_mode {slide.framework_render_mode!r}")
            if slide.layout == "lit_matrix" and slide.table is None:
                errors.append(f"Slide {slide.id} (lit_matrix) requires a table")
            if slide.layout == "key_claim" and not (slide.claim.strip() or slide.message.strip() or slide.title.strip()):
                errors.append(f"Slide {slide.id} (key_claim) requires a non-empty claim, message, or title")
            if slide.layout == "timeline" and not (2 <= len(slide.timeline_items) <= 6):
                errors.append(
                    f"Slide {slide.id} (timeline) expects 2-6 timeline_items, got {len(slide.timeline_items)}"
                )
            if slide.layout == "gantt":
                if not (2 <= len(slide.gantt_periods) <= 12):
                    errors.append(
                        f"Slide {slide.id} (gantt) expects 2-12 gantt_periods, got {len(slide.gantt_periods)}"
                    )
                if not (1 <= len(slide.gantt_items) <= 8):
                    errors.append(f"Slide {slide.id} (gantt) expects 1-8 gantt_items, got {len(slide.gantt_items)}")
                n_per = len(slide.gantt_periods)
                for gi_idx, gi in enumerate(slide.gantt_items):
                    if n_per > 0 and not (1 <= gi.start <= gi.end <= n_per):
                        errors.append(
                            f"Slide {slide.id}: gantt_items[{gi_idx}] range [{gi.start}, {gi.end}] out of 1..{n_per}"
                        )
            if slide.layout == "achievements" and not (1 <= len(slide.achievements) <= 8):
                errors.append(
                    f"Slide {slide.id} (achievements) expects 1-8 achievements, got {len(slide.achievements)}"
                )
            if slide.inset_zoom is not None:
                iz = slide.inset_zoom
                if len(iz.box) != 4:
                    errors.append(f"Slide {slide.id}: inset_zoom.box must have 4 numbers [x, y, w, h]")
                else:
                    bx, by, bw, bh = iz.box
                    if not (0.0 <= bx < 1.0 and 0.0 <= by < 1.0 and bw > 0.0 and bh > 0.0 and bx + bw <= 1.001 and by + bh <= 1.001):
                        errors.append(f"Slide {slide.id}: inset_zoom.box {iz.box} must be normalized inside [0, 1]")
                if iz.target not in ALLOWED_INSET_TARGETS:
                    errors.append(
                        f"Slide {slide.id}: inset_zoom.target {iz.target!r} must be one of {sorted(ALLOWED_INSET_TARGETS)}"
                    )
                if not (0.18 <= iz.scale <= 0.55):
                    errors.append(f"Slide {slide.id}: inset_zoom.scale={iz.scale} must be between 0.18 and 0.55")
            if slide.diagram is not None:
                errors.extend(_validate_diagram_spec(slide.diagram, f"Slide {slide.id}"))
            if slide.diagram_right is not None:
                errors.extend(_validate_diagram_spec(slide.diagram_right, f"Slide {slide.id} (right)"))
            if slide.table is not None:
                tbl = slide.table
                if not tbl.headers:
                    errors.append(f"Slide {slide.id}: table.headers must not be empty")
                else:
                    n_cols = len(tbl.headers)
                    for r_idx, row in enumerate(tbl.rows):
                        if len(row) != n_cols:
                            errors.append(
                                f"Slide {slide.id}: table row {r_idx} has {len(row)} columns, expected {n_cols}"
                            )
                    if tbl.col_widths_ratio is not None:
                        if len(tbl.col_widths_ratio) != n_cols or any(w <= 0 for w in tbl.col_widths_ratio):
                            errors.append(
                                f"Slide {slide.id}: table.col_widths_ratio must have {n_cols} positive numbers"
                            )
                    for hl in tbl.highlight_rows:
                        if not (0 <= hl < len(tbl.rows)):
                            errors.append(
                                f"Slide {slide.id}: table.highlight_rows index {hl} out of range (rows={len(tbl.rows)})"
                            )
            if slide.chart is not None:
                errors.extend(validate_chart_spec(slide.chart, f"Slide {slide.id}"))
            if slide.chart_right is not None:
                errors.extend(validate_chart_spec(slide.chart_right, f"Slide {slide.id} (right)"))
            if slide.layout == "metrics_grid" and not (2 <= len(slide.metrics) <= 6):
                errors.append(f"Slide {slide.id} (metrics_grid) expects 2-6 metric blocks, got {len(slide.metrics)}")
            if slide.layout == "zones_analysis":
                if not (2 <= len(slide.zones) <= 4):
                    errors.append(f"Slide {slide.id} (zones_analysis) expects 2-4 zones, got {len(slide.zones)}")
                if slide.zone_palette not in ALLOWED_ZONE_PALETTES:
                    errors.append(
                        f"Slide {slide.id}: unsupported zone_palette {slide.zone_palette!r}; expected one of {sorted(ALLOWED_ZONE_PALETTES)}"
                    )
        return errors


def _parse_table(raw: dict[str, Any] | None) -> TableSpec | None:
    if not raw:
        return None
    return TableSpec(
        headers=[str(h) for h in raw.get("headers", [])],
        rows=[[str(cell) for cell in row] for row in raw.get("rows", [])],
        highlight_rows=[int(i) for i in raw.get("highlight_rows", [])],
        left_align_cols=[int(i) for i in raw.get("left_align_cols", [0])],
        caption=str(raw.get("caption", "")),
        note=str(raw.get("note", "")),
        col_widths_ratio=[float(v) for v in raw["col_widths_ratio"]] if raw.get("col_widths_ratio") else None,
    )


_XLSX_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
_COL_REF_RE = re.compile(r"^([A-Za-z]+)\d+$")


def _col_letters_to_index(letters: str) -> int:
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def _coerce_cell_value(raw: str, *, numeric_only: bool = False) -> Any:
    text = raw.strip()
    if text == "":
        if numeric_only:
            raise ValueError("空单元格无法解析为数值")
        return ""
    try:
        val = float(text)
    except ValueError:
        if numeric_only:
            raise ValueError(f"单元格值 {raw!r} 不是有效数字") from None
        return text
    if not math.isfinite(val):
        if numeric_only:
            raise ValueError(f"单元格值 {raw!r} 不是有限数值（NaN/Inf/溢出）")
        raise ValueError(f"单元格值 {raw!r} 不是有限数值（NaN/Inf/溢出）")
    return int(val) if val.is_integer() and re.fullmatch(r"[+-]?\d+", text) else val


def _build_validated_records(
    headers: list[str],
    data_rows: list[list[str]],
    path: Path,
) -> tuple[list[str], list[dict[str, str]]]:
    seen: set[str] = set()
    for h in headers:
        if not h:
            continue
        if h in seen:
            raise ValueError(f"数据文件存在重复表头 {h!r}：{path}")
        seen.add(h)
    records: list[dict[str, str]] = []
    for row_idx, row in enumerate(data_rows, start=2):
        for col_idx, cell in enumerate(row):
            if cell.strip() and (col_idx >= len(headers) or not headers[col_idx]):
                raise ValueError(f"数据文件 {path.name} 第 {row_idx} 行第 {col_idx + 1} 列缺少表头")
        records.append({headers[i]: (row[i].strip() if i < len(row) else "") for i in range(len(headers)) if headers[i]})
    return [h for h in headers if h], records


def _read_tabular_rows(path: Path, *, sheet: str = "") -> tuple[list[str], list[dict[str, str]]]:
    """Read header names and row dicts from .csv, .tsv, or .xlsx using stdlib + lxml."""
    ext = path.suffix.lower()
    if ext in {".csv", ".tsv"}:
        delim = "\t" if ext == ".tsv" else ","
        with path.open("r", encoding="utf-8-sig", newline="") as fh:
            reader = csv.reader(fh, delimiter=delim)
            raw_rows = [row for row in reader if any(cell.strip() for cell in row)]
        if len(raw_rows) < 2:
            raise ValueError(f"数据文件缺少表头或数据行：{path}")
        headers = [h.strip() for h in raw_rows[0]]
        return _build_validated_records(headers, raw_rows[1:], path)

    if ext == ".xlsx":
        with ZipFile(path) as zf:
            names = set(zf.namelist())
            shared: list[str] = []
            if "xl/sharedStrings.xml" in names:
                sroot = etree.fromstring(zf.read("xl/sharedStrings.xml"))
                for si in sroot.findall(f"{{{_XLSX_NS}}}si"):
                    shared.append("".join(t.text or "" for t in si.iter(f"{{{_XLSX_NS}}}t")))

            wb = etree.fromstring(zf.read("xl/workbook.xml"))
            rels = etree.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
            rel_map = {
                rel.get("Id", ""): rel.get("Target", "")
                for rel in rels.findall(f"{{{_PKG_REL_NS}}}Relationship")
            }
            sheets = wb.findall(f".//{{{_XLSX_NS}}}sheet")
            if not sheets:
                raise ValueError(f"Excel 文件不含工作表：{path}")
            target_el = None
            if sheet:
                for sh in sheets:
                    if sh.get("name") == sheet:
                        target_el = sh
                        break
                if target_el is None:
                    avail = [sh.get("name", "") for sh in sheets]
                    raise ValueError(f"Excel 文件中未找到工作表 {sheet!r}（可用：{avail}）")
            else:
                target_el = sheets[0]

            rid = target_el.get(f"{{{_REL_NS}}}id", "")
            raw_target = rel_map.get(rid, "")
            sheet_part = posixpath.normpath(
                raw_target.lstrip("/") if raw_target.startswith("/") else posixpath.join("xl", raw_target)
            )
            sxml = etree.fromstring(zf.read(sheet_part))
            grid_rows: list[list[str]] = []
            for row_el in sxml.findall(f".//{{{_XLSX_NS}}}sheetData/{{{_XLSX_NS}}}row"):
                cells_by_col: dict[int, str] = {}
                next_col = 0
                for c_el in row_el.findall(f"{{{_XLSX_NS}}}c"):
                    ref = c_el.get("r", "")
                    m = _COL_REF_RE.match(ref)
                    col_idx = _col_letters_to_index(m.group(1)) if m else next_col
                    next_col = col_idx + 1
                    ctype = c_el.get("t", "")
                    val_str = ""
                    if ctype == "inlineStr":
                        val_str = "".join(t.text or "" for t in c_el.iter(f"{{{_XLSX_NS}}}t"))
                    else:
                        v_el = c_el.find(f"{{{_XLSX_NS}}}v")
                        raw_v = (v_el.text or "").strip() if v_el is not None else ""
                        if ctype == "s" and raw_v.isdigit() and int(raw_v) < len(shared):
                            val_str = shared[int(raw_v)]
                        else:
                            val_str = raw_v
                    cells_by_col[col_idx] = val_str.strip()
                if not cells_by_col:
                    continue
                max_c = max(cells_by_col)
                row_vals = [cells_by_col.get(i, "") for i in range(max_c + 1)]
                if any(v for v in row_vals):
                    grid_rows.append(row_vals)
        if len(grid_rows) < 2:
            raise ValueError(f"Excel 工作表缺少表头或数据行：{path}")
        headers = [h.strip() for h in grid_rows[0]]
        return _build_validated_records(headers, grid_rows[1:], path)

    raise ValueError(f"不支持的数据文件格式 {ext!r}（仅支持 .csv / .tsv / .xlsx）：{path}")


def _extract_paired_xy(
    records: list[dict[str, str]],
    x_name: str,
    y_name: str,
    *,
    is_bar: bool,
    path: Path,
) -> tuple[list[int], list[Any], list[Any]]:
    """Pair X and Y strictly by source row; refuse half-empty rows so unrelated rows never stitch."""
    row_nos: list[int] = []
    xs: list[Any] = []
    ys: list[Any] = []
    for row_no, rec in enumerate(records, start=2):
        xv = rec[x_name]
        yv = rec[y_name]
        if xv == "" and yv == "":
            continue
        if xv == "" or yv == "":
            raise ValueError(
                f"数据文件 {path.name} 第 {row_no} 行存在缺失配对（{x_name!r}={xv!r}, {y_name!r}={yv!r}），拒绝拼接不完整记录"
            )
        row_nos.append(row_no)
        xs.append(str(xv) if is_bar else _coerce_cell_value(xv, numeric_only=False))
        ys.append(_coerce_cell_value(yv, numeric_only=True))
    if not row_nos:
        raise ValueError(f"数据文件 {path.name} 列 ({x_name!r}, {y_name!r}) 不含有效数据行")
    return row_nos, xs, ys


def load_chart_data_file(
    data_path: str | Path,
    *,
    sheet: str = "",
    x_col: str = "",
    series_specs: list[dict[str, Any]] | None = None,
    kind: str = "line",
) -> tuple[list[Any], list[dict[str, Any]], str]:
    """Load real experimental chart series from .csv / .tsv / .xlsx and return (x, series, sha256)."""
    path = Path(data_path).resolve()
    if not path.is_file():
        raise FileNotFoundError(f"图表数据文件不存在：{path}")
    sha256 = hashlib.sha256(path.read_bytes()).hexdigest()
    headers, records = _read_tabular_rows(path, sheet=sheet)
    header_set = set(headers)
    is_bar = kind.lower() == "bar"

    chosen_x_col = x_col.strip() or headers[0]
    if chosen_x_col not in header_set:
        raise ValueError(f"数据文件 {path.name} 中不存在横轴列 {chosen_x_col!r}（可用列：{headers}）")

    raw_specs = (
        list(series_specs)
        if series_specs
        else [{"label": col, "y_col": col} for col in headers if col != chosen_x_col]
    )
    if not raw_specs:
        raise ValueError(f"数据文件 {path.name} 缺少可用的纵轴数据列")

    out_series: list[dict[str, Any]] = []
    shared_row_nos: list[int] | None = None
    shared_xs: list[Any] | None = None

    for s_raw in raw_specs:
        s_item = dict(s_raw)
        y_col = str(s_item.get("y_col", "")).strip()
        s_x_col = str(s_item.get("x_col", "")).strip()
        if s_x_col and s_x_col not in header_set:
            raise ValueError(f"数据文件 {path.name} 中不存在系列横轴列 {s_x_col!r}")
        if y_col and y_col not in header_set:
            raise ValueError(f"数据文件 {path.name} 中不存在纵轴列 {y_col!r}（可用列：{headers}）")

        if y_col:
            pair_x = s_x_col or chosen_x_col
            row_nos, px, py = _extract_paired_xy(records, pair_x, y_col, is_bar=is_bar, path=path)
            s_item["y"] = py
            if not s_item.get("label"):
                s_item["label"] = y_col
            if s_x_col:
                s_item["x"] = px
            else:
                if shared_row_nos is None:
                    shared_row_nos, shared_xs = row_nos, px
                elif row_nos != shared_row_nos:
                    raise ValueError(
                        f"数据文件 {path.name} 共享横轴列 {chosen_x_col!r} 与纵轴列 {y_col!r} 的有效行不一致，请补全空单元格或为该系列指定独立 x_col"
                    )
        elif s_x_col:
            sx_raw = [rec[s_x_col] for rec in records if rec[s_x_col] != ""]
            s_item["x"] = [str(v) for v in sx_raw] if is_bar else [_coerce_cell_value(v, numeric_only=False) for v in sx_raw]
        out_series.append(s_item)

    if shared_xs is not None:
        xs = shared_xs
    else:
        raw_x = [rec[chosen_x_col] for rec in records if rec[chosen_x_col] != ""]
        xs = [str(v) for v in raw_x] if is_bar else [_coerce_cell_value(v, numeric_only=False) for v in raw_x]

    return xs, out_series, sha256


def _parse_chart(raw: dict[str, Any] | None, *, base_dir: Path | None = None) -> ChartSpec | None:
    if not raw:
        return None
    kind = str(raw["kind"])
    data_file = str(raw.get("data_file", "")).strip()
    sheet = str(raw.get("sheet", "")).strip()
    x_col = str(raw.get("x_col", "")).strip()
    xs = list(raw.get("x", []))
    series = [dict(s) for s in raw.get("series", [])]
    source_sha256 = ""
    resolved_data_file = ""
    if data_file:
        dp = Path(data_file)
        if not dp.is_absolute() and base_dir is not None:
            dp = (base_dir / dp).resolve()
        else:
            dp = dp.resolve()
        loaded_x, loaded_series, source_sha256 = load_chart_data_file(
            dp,
            sheet=sheet,
            x_col=x_col,
            series_specs=series or None,
            kind=kind,
        )
        resolved_data_file = str(dp)
        if not xs:
            xs = loaded_x
        series = loaded_series
    return ChartSpec(
        kind=kind,
        title=str(raw.get("title", "")),
        xlabel=str(raw.get("xlabel", "")),
        ylabel=str(raw.get("ylabel", "")),
        ylabel_right=str(raw.get("ylabel_right", "")),
        x=xs,
        series=series,
        zones=list(raw.get("zones", [])),
        annotations=list(raw.get("annotations", [])),
        ylim=[float(v) for v in raw["ylim"]] if raw.get("ylim") else None,
        ylim_right=[float(v) for v in raw["ylim_right"]] if raw.get("ylim_right") else None,
        figsize=[float(v) for v in raw["figsize"]] if raw.get("figsize") else None,
        dpi=int(raw.get("dpi", 300)),
        render_mode=str(raw.get("render_mode", "auto")),
        source_note=str(raw.get("source_note", "")),
        data_file=data_file,
        sheet=sheet,
        x_col=x_col,
        source_sha256=source_sha256,
        resolved_data_file=resolved_data_file,
    )


def _parse_diagram(raw: dict[str, Any] | None) -> DiagramSpec | None:
    if not raw:
        return None
    kind = str(raw["kind"])
    reserved = {"kind", "figsize", "dpi", "config", "render_mode"}
    cfg = dict(raw.get("config") or {})
    for k, v in raw.items():
        if k not in reserved:
            cfg[k] = v
    return DiagramSpec(
        kind=kind,
        config=cfg,
        figsize=[float(v) for v in raw["figsize"]] if raw.get("figsize") else None,
        dpi=int(raw.get("dpi", 300)),
        render_mode=str(raw.get("render_mode", "auto")),
    )


def _parse_storyline(raw: dict[str, Any] | None) -> StorylineSpec | None:
    if raw is None:
        return None
    if not isinstance(raw, dict):
        raise ValueError("meta.storyline must be a mapping")
    raw_pt = raw.get("paper_type")
    if raw_pt is not None and not isinstance(raw_pt, str):
        raise ValueError("storyline.paper_type must be a string")
    terms: list[TermEntry] = []
    if "terminology" in raw and raw["terminology"] is not None:
        raw_terms = raw["terminology"]
        if not isinstance(raw_terms, list):
            raise ValueError("storyline.terminology must be a list of term entries")
    else:
        raw_terms = []
    for idx, item in enumerate(raw_terms, 1):
        if not isinstance(item, dict):
            raise ValueError(f"storyline.terminology[{idx}] must be a mapping")
        raw_canon = item.get("canonical")
        if raw_canon is None or not isinstance(raw_canon, str):
            raise ValueError(f"storyline.terminology[{idx}].canonical must be a non-empty string")
        raw_def = item.get("definition")
        if raw_def is not None and not isinstance(raw_def, str):
            raise ValueError(f"storyline.terminology[{idx}].definition must be a string")
        if "banned_variants" in item and item["banned_variants"] is not None:
            raw_variants = item["banned_variants"]
        elif "variants" in item and item["variants"] is not None:
            raw_variants = item["variants"]
        else:
            raw_variants = []
        if not isinstance(raw_variants, list) or any(not isinstance(v, str) for v in raw_variants):
            raise ValueError(f"storyline.terminology[{idx}].banned_variants must be a list of strings")
        terms.append(
            TermEntry(
                canonical=raw_canon.strip(),
                definition=(raw_def or "").strip(),
                banned_variants=[v.strip() for v in raw_variants],
            )
        )
    return StorylineSpec(
        core_thesis=str(raw.get("core_thesis", "")),
        chapter_logic=[str(c) for c in raw.get("chapter_logic", [])],
        audience=str(raw.get("audience", "")),
        paper_type=(raw_pt or "").strip().lower(),
        terminology=terms,
    )


def _parse_inset_zoom(raw: dict[str, Any] | None) -> InsetZoomSpec | None:
    if not raw:
        return None
    return InsetZoomSpec(
        box=[float(v) for v in raw.get("box", [])],
        target=str(raw.get("target", "top_right")),
        label=str(raw.get("label", "")),
        border_color=str(raw.get("border_color", "#C00000")),
        scale=float(raw.get("scale", 0.36)),
    )


def load_deck_spec(path: str | Path) -> DeckSpec:
    """Load and validate a declarative deck YAML specification."""
    p = Path(path).resolve()
    raw = yaml.safe_load(p.read_text(encoding="utf-8"))
    if not isinstance(raw, dict):
        raise ValueError(f"Deck YAML must be a mapping: {p}")

    meta_raw = raw.get("meta") or {}
    meta = DeckMeta(
        title=str(meta_raw.get("title", "")),
        subtitle_en=str(meta_raw.get("subtitle_en", "")),
        presenter=str(meta_raw.get("presenter", "汇报人")),
        advisor=str(meta_raw.get("advisor", "")),
        date=str(meta_raw.get("date", "")),
        theme=str(meta_raw.get("theme", "defense")),
        college=str(meta_raw.get("college", "吉林大学 XX 学院")),
        event_label=str(meta_raw.get("event_label", "课题组学术汇报")),
        show_college_brand=bool(meta_raw.get("show_college_brand", True)),
        show_campus_bg=bool(meta_raw.get("show_campus_bg", True)),
        title_style=str(meta_raw.get("title_style", "topic")),
        storyline=_parse_storyline(meta_raw.get("storyline") or raw.get("storyline")),
    )
    sections = [str(s) for s in raw.get("sections", [])]

    slides: list[SlideSpec] = []
    for idx, sr in enumerate(raw.get("slides", []), 1):
        slides.append(
            SlideSpec(
                id=str(sr.get("id", f"s{idx:02d}")),
                layout=str(sr["layout"]),
                title=str(sr.get("title", "")),
                section_index=int(sr["section_index"]) if sr.get("section_index") is not None else None,
                prose=str(sr.get("prose", "")),
                bullets=[str(b) for b in sr.get("bullets", [])],
                takeaways=[
                    {
                        "label": str(tk.get("label", "")),
                        "body": str(tk.get("body", "")),
                        **(
                            {"highlight": tk["highlight"]}
                            if "highlight" in tk and isinstance(tk["highlight"], bool)
                            else (
                                (_ for _ in ()).throw(
                                    ValueError(f"Slide {sr.get('id', f's{idx:02d}')}: takeaway.highlight must be a boolean")
                                )
                                if "highlight" in tk
                                else {}
                            )
                        ),
                    }
                    for tk in sr.get("takeaways", [])
                ],
                equations=[str(eq) for eq in sr.get("equations", [])],
                equation_notes=[str(n) for n in sr.get("equation_notes", [])],
                left_title=str(sr.get("left_title", "理论依据")),
                right_title=str(sr.get("right_title", "结果展示")),
                figure_path=str(sr.get("figure_path", "")),
                figure_caption=str(sr.get("figure_caption", "")),
                chart=_parse_chart(sr.get("chart"), base_dir=p.parent),
                diagram=_parse_diagram(sr.get("diagram")),
                figure_path_right=str(sr.get("figure_path_right", "")),
                figure_caption_right=str(sr.get("figure_caption_right", "")),
                chart_right=_parse_chart(sr.get("chart_right"), base_dir=p.parent),
                diagram_right=_parse_diagram(sr.get("diagram_right")),
                table=_parse_table(sr.get("table")),
                metrics=[
                    MetricBlock(title=str(m["title"]), items=[str(it) for it in m.get("items", [])])
                    for m in sr.get("metrics", [])
                ],
                zones=[
                    ZoneItem(
                        level=str(z.get("level", "blue")),
                        header=str(z["header"]),
                        body=str(z["body"]),
                    )
                    for z in sr.get("zones", [])
                ],
                zone_palette=str(sr.get("zone_palette", "blue")),
                framework_layers=[
                    FrameworkLayer(
                        label=str(fl["label"]),
                        nodes=[str(nd) for nd in fl.get("nodes", [])],
                        parent=str(fl.get("parent", "")),
                        side_note=str(fl.get("side_note", "")),
                        methods=[str(mt) for mt in fl.get("methods", [])],
                        highlight=bool(fl.get("highlight", False)),
                    )
                    for fl in sr.get("framework_layers", [])
                ],
                framework_side_label=str(sr.get("framework_side_label", "")),
                framework_render_mode=str(sr.get("framework_render_mode", "auto")),
                figure_position=str(sr.get("figure_position", "right")),
                figure_ratio=float(sr["figure_ratio"]) if sr.get("figure_ratio") is not None else None,
                message=str(sr.get("message", "")),
                evidence=str(sr.get("evidence", "")),
                claim=str(sr.get("claim", "")),
                inset_zoom=_parse_inset_zoom(sr.get("inset_zoom")),
                timeline_items=[
                    TimelineItem(
                        year=str(it.get("year", "")),
                        title=str(it.get("title", "")),
                        detail=str(it.get("detail", "")),
                        highlight=bool(it.get("highlight", False)),
                    )
                    for it in sr.get("timeline_items", [])
                ],
                gantt_periods=[str(p) for p in sr.get("gantt_periods", [])],
                gantt_items=[
                    GanttItem(
                        phase=str(it.get("phase", "")),
                        task=str(it.get("task", "")),
                        start=int(it["start"]),
                        end=int(it["end"]),
                        milestone=str(it.get("milestone", "")),
                        highlight=bool(it.get("highlight", False)),
                    )
                    for it in sr.get("gantt_items", [])
                ],
                achievements=[
                    AchievementItem(
                        category=str(it.get("category", "")),
                        citation=str(it.get("citation", "")),
                        venue=str(it.get("venue", "")),
                        status=str(it.get("status", "")),
                        highlight=bool(it.get("highlight", False)),
                    )
                    for it in sr.get("achievements", [])
                ],
                closing_zh=str(sr.get("closing_zh", "恳请各位老师批评指正")),
                closing_en=str(sr.get("closing_en", "Thank you for listening")),
                speaker_notes=str(sr.get("speaker_notes", "")),
                word_detail=str(sr.get("word_detail", "")),
                qa_prep=[
                    {"q": str(qa.get("q", "")), "a": str(qa.get("a", ""))}
                    for qa in sr.get("qa_prep", [])
                ],
            )
        )

    spec = DeckSpec(meta=meta, sections=sections, slides=slides, source_path=p)
    errors = spec.validate()
    if errors:
        raise ValueError("Invalid DeckSpec:\n- " + "\n- ".join(errors))
    return spec
