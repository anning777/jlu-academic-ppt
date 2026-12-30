"""Mechanical Quality Gates (Gate 1 Content/Anti-AI + Gate 2 OOXML/Geometry/Brand)."""

from __future__ import annotations

import hashlib
import json
import math
import posixpath
import re
from dataclasses import asdict, dataclass, field
from io import BytesIO
from itertools import combinations
from pathlib import Path
from typing import Literal
from zipfile import BadZipFile, ZipFile

from lxml import etree
from PIL import Image, UnidentifiedImageError
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

from .brand import BrandIntegrityError, BrandRegistry
from .ooxml import A_NS, A14_NS, M_NS, validate_latex_for_omml
from .origin_charts import is_origin_available
from .schema import (
    DeckSpec,
    SlideSpec,
    chart_data_fingerprint,
    native_chart_incompatibilities,
    parse_emphasis_runs,
    should_use_native_chart,
    should_use_native_diagram,
    should_use_origin_chart,
    strip_emphasis_keep_scripts,
    strip_emphasis_markup,
)
from .tokens import (
    AI_CAPTION_BLACKLIST,
    AI_PHRASE_BLACKLIST,
    BANNED_HEX_COLORS,
    CAPTION_MAX_CHARS,
    CHART_CHANNEL_TAG_PREFIX,
    FIGURE_STYLE,
    MAX_CONSECUTIVE_RED_SLIDES,
    MAX_DARK_SLIDE_RATIO,
    MAX_RED_ACCENT_SLIDE_RATIO,
    MAX_SPLIT_LAYOUT_RATIO,
    MIN_IMAGE_DPI,
    MIN_RASTER_FONT_PT,
    ORIGIN_EXPORT_DPI,
    TITLE_MAX_CHARS_CONCLUSION,
    TITLE_MAX_CHARS_TOPIC,
    RED_EMPHASIS_MAX_RATIO,
    RED_EMPHASIS_MAX_SPAN_CHARS,
    TOC_PROSE_MAX_CHARS,
)


@dataclass(frozen=True)
class Finding:
    severity: Literal["high", "medium", "low"]
    slide: int | None
    code: str
    message: str


@dataclass
class QAReport:
    deck_path: str
    slide_count: int
    media_count: int
    omml_count: int
    findings: list[Finding] = field(default_factory=list)
    slide_summaries: list[dict] = field(default_factory=list)

    @property
    def counts(self) -> dict[str, int]:
        out = {"high": 0, "medium": 0, "low": 0}
        for item in self.findings:
            out[item.severity] += 1
        return out

    def passed(self, fail_on: Literal["high", "medium", "low", "none"] = "high") -> bool:
        if fail_on == "none":
            return True
        rank = {"low": 1, "medium": 2, "high": 3}
        threshold = rank[fail_on]
        return not any(rank[f.severity] >= threshold for f in self.findings)

    def to_dict(self) -> dict:
        return {
            "deck_path": self.deck_path,
            "slide_count": self.slide_count,
            "media_count": self.media_count,
            "omml_count": self.omml_count,
            "finding_counts": self.counts,
            "findings": [asdict(f) for f in self.findings],
            "slides": self.slide_summaries,
        }

    def to_markdown(self) -> str:
        lines = ["# 演示文稿质量报告", "", f"文件：{self.deck_path}", "",
                 "| 页数 | 媒体数 | 原生公式数 | 高风险 | 中风险 | 低风险 |",
                 "|---:|---:|---:|---:|---:|---:|",
                 f"| {self.slide_count} | {self.media_count} | {self.omml_count} | "
                 f"{self.counts['high']} | {self.counts['medium']} | {self.counts['low']} |"]
        for level, label in (("high", "高风险"), ("medium", "中风险"), ("low", "低风险")):
            lines.extend(["", f"## {label}（{self.counts[level]}）", ""])
            for item in self.findings:
                if item.severity == level:
                    where = f"第 {item.slide} 页" if item.slide else "全稿"
                    lines.append(f"- {where} · `{item.code}` · {item.message}")
            if not self.counts[level]:
                lines.append("无")
        return "\n".join(lines) + "\n"


def _phrases(text, page):
    return [Finding("medium", page, "ai_template_phrase", f"发现套话“{label}”")
            for label, pattern in AI_PHRASE_BLACKLIST if pattern.search(text)]


_SKIP_STRING_KEYS = frozenset(
    {
        "id",
        "layout",
        "figure_path",
        "figure_path_right",
        "figure_position",
        "equations",
        "terminology",
        "paper_type",
        "data_file",
        "resolved_data_file",
        "source_sha256",
        "color",
        "border_color",
        "label_color",
        "render_mode",
        "framework_render_mode",
        "kind",
        "preset",
        "target",
        "level",
        "zone_palette",
        "theme",
        "title_style",
    }
)


def _strings(value):
    if isinstance(value, str):
        yield strip_emphasis_markup(value)
    elif isinstance(value, dict):
        for key, child in value.items():
            if key not in _SKIP_STRING_KEYS:
                yield from _strings(child)
    elif isinstance(value, list):
        for child in value:
            yield from _strings(child)


def _strings_keep_scripts(value):
    if isinstance(value, str):
        yield strip_emphasis_keep_scripts(value)
    elif isinstance(value, dict):
        for key, child in value.items():
            if key not in _SKIP_STRING_KEYS:
                yield from _strings_keep_scripts(child)
    elif isinstance(value, list):
        for child in value:
            yield from _strings_keep_scripts(child)


def _token_boundary_regex(term: str, *, flags: int = 0) -> re.Pattern[str]:
    prefix = r"(?<![A-Za-z0-9_])" if term and term[0].isascii() and (term[0].isalnum() or term[0] == "_") else ""
    suffix = r"(?![A-Za-z0-9_])" if term and term[-1].isascii() and (term[-1].isalnum() or term[-1] == "_") else ""
    return re.compile(f"{prefix}{re.escape(term)}{suffix}", flags)


def _inspect_terminology(spec: DeckSpec, findings: list[Finding]) -> None:
    """Enforce cross-slide terminology ledger consistency across metadata, slides, tables, captions, and notes."""
    sl = spec.meta.storyline
    if sl is None or not sl.terminology:
        return
    canon_patterns = [
        _token_boundary_regex(strip_emphasis_keep_scripts(entry.canonical).strip())
        for entry in sorted(sl.terminology, key=lambda e: len(e.canonical.strip()), reverse=True)
        if entry.canonical.strip()
    ]
    variant_rules: list[tuple[str, str, re.Pattern[str]]] = []
    seen_rules: set[tuple[str, str]] = set()
    for entry in sl.terminology:
        canon = strip_emphasis_keep_scripts(entry.canonical).strip()
        if not canon:
            continue
        for raw_v in entry.banned_variants:
            variant = strip_emphasis_keep_scripts(raw_v).strip()
            if not variant or variant == canon:
                continue
            rule_key = (canon, variant.lower())
            if rule_key in seen_rules:
                continue
            seen_rules.add(rule_key)
            variant_rules.append((canon, variant, _token_boundary_regex(variant, flags=re.IGNORECASE)))
    if not variant_rules:
        return

    def _scan_text(raw_text: str, page: int | None) -> None:
        # Compute canonical match intervals without mutating raw_text so longer banned variants
        # that contain a shorter canonical term (e.g. "最优条件分解法" vs "最优条件分解") are never masked out.
        canon_spans: list[tuple[int, int]] = [
            (m.start(), m.end()) for cpat in canon_patterns for m in cpat.finditer(raw_text)
        ]
        seen_hits: set[tuple[str, str]] = set()
        for canon, variant, vpat in variant_rules:
            for match in vpat.finditer(raw_text):
                v_start, v_end = match.span()
                if any(c_start <= v_start and v_end <= c_end for c_start, c_end in canon_spans):
                    continue
                hit_key = (canon, variant.lower())
                if hit_key in seen_hits:
                    continue
                seen_hits.add(hit_key)
                findings.append(
                    Finding(
                        "medium",
                        page,
                        "inconsistent_terminology",
                        f"出现非规范术语变体“{match.group(0)}”，请统一替换为术语台账标准写法“{canon}”",
                    )
                )
                break

    _scan_text("\n".join(_strings_keep_scripts([asdict(spec.meta), spec.sections])), None)
    for page, slide in enumerate(spec.slides, 1):
        _scan_text("\n".join(_strings_keep_scripts(asdict(slide))), page)


_RED_CLAUSE_PUNCT_RE = re.compile(r"[，。；：,;]")


def _slide_red_capable_texts(slide: SlideSpec, theme: str = "defense") -> list[str]:
    """Collect raw text fields that actually render with non-light ink (where ==...== turns ACADEMIC_RED)."""
    texts: list[str] = []
    if slide.title and slide.layout not in ("cover", "toc", "closing"):
        texts.append(slide.title)
    if slide.layout == "key_claim":
        hero = (slide.claim or slide.message or "").strip()
        if hero:
            texts.append(hero)
    if slide.prose and slide.layout != "toc":
        texts.append(slide.prose)
    texts.extend(slide.bullets)
    for tk in slide.takeaways:
        if tk.get("label"):
            texts.append(str(tk["label"]))
        if tk.get("body"):
            texts.append(str(tk["body"]))
    for z in slide.zones:
        if z.header and not (slide.layout == "zones_analysis" and slide.zone_palette == "pressure"):
            texts.append(z.header)
        if z.body:
            texts.append(z.body)
    for m in slide.metrics:
        if m.title:
            texts.append(m.title)
        texts.extend(m.items)
    for ti in slide.timeline_items:
        # ti.year renders BG_WHITE on solid badge -> never red; only title & detail use dark ink
        if ti.title:
            texts.append(ti.title)
        if ti.detail:
            texts.append(ti.detail)
    texts.extend(slide.gantt_periods)
    for gi in slide.gantt_items:
        # gi.milestone renders BG_WHITE on bar -> never red; phase+task renders INK_BLACK
        label_str = f"**{gi.phase}**  {gi.task}" if gi.phase else gi.task
        if label_str.strip():
            texts.append(label_str)
    for ach in slide.achievements:
        # ach.category renders BG_WHITE on pill -> never red; citation, venue, status use dark/accent ink
        if ach.citation:
            texts.append(ach.citation)
        if ach.venue:
            texts.append(ach.venue)
        if ach.status:
            texts.append(ach.status)
    if slide.layout == "theory_result" and theme != "defense":
        if slide.left_title:
            texts.append(slide.left_title)
        if slide.right_title:
            texts.append(slide.right_title)
    texts.extend(slide.equation_notes)
    if slide.table is not None:
        if slide.table.caption:
            texts.append(slide.table.caption)
        texts.extend(slide.table.headers)
        for row in slide.table.rows:
            texts.extend(row)
        if slide.table.note:
            texts.append(slide.table.note)
    if slide.figure_caption:
        texts.append(slide.figure_caption)
    if slide.figure_caption_right:
        texts.append(slide.figure_caption_right)
    return texts


def _diagram_has_highlighted_item(diagram) -> bool:
    if diagram is None:
        return False
    cfg = diagram.config or {}
    kind = diagram.kind.lower()
    if kind == "roadmap":
        return any(isinstance(fl, dict) and bool(fl.get("highlight", False)) for fl in cfg.get("layers", []))
    if kind == "block_flow":
        return any(isinstance(blk, dict) and bool(blk.get("highlight", False)) for blk in cfg.get("blocks", []))
    return False


def _slide_has_red_accent(slide: SlideSpec, theme: str = "defense") -> bool:
    """Return True when a content slide actually renders red text emphasis or red structural highlight."""
    if any(_extract_rendered_red_spans(raw)[0] for raw in _slide_red_capable_texts(slide, theme)):
        return True
    if slide.layout == "zones_analysis" and slide.zone_palette == "pressure":
        return True
    if any(fl.highlight for fl in slide.framework_layers):
        return True
    if any(ti.highlight for ti in slide.timeline_items):
        return True
    if any(gi.highlight for gi in slide.gantt_items):
        return True
    if any(ach.highlight for ach in slide.achievements):
        return True
    if any(bool(tk.get("highlight", False)) for tk in slide.takeaways):
        return True
    if _diagram_has_highlighted_item(slide.diagram) or _diagram_has_highlighted_item(slide.diagram_right):
        return True
    return False


def _extract_rendered_red_spans(raw: str) -> tuple[list[str], str]:
    """Use the exact rich-text parser to collect contiguous rendered red spans and plain text."""
    segments = parse_emphasis_runs(raw)
    spans: list[str] = []
    cur: list[str] = []
    for seg in segments:
        if seg.emphasis == "red":
            cur.append(seg.text)
        else:
            if cur:
                spans.append("".join(cur))
                cur = []
    if cur:
        spans.append("".join(cur))
    return spans, "".join(seg.text for seg in segments)


def _inspect_red_emphasis(slide: SlideSpec, page: int, findings: list[Finding], theme: str = "defense") -> None:
    """Enforce restrained keyword/number-only red emphasis using the real rich-text parser."""
    for raw in _slide_red_capable_texts(slide, theme):
        spans, plain_all = _extract_rendered_red_spans(raw)
        if not spans:
            continue
        flagged_this_block = False
        total_red_chars = 0
        for plain in spans:
            compact = re.sub(r"\s+", "", plain)
            total_red_chars += len(compact)
            if len(compact) > RED_EMPHASIS_MAX_SPAN_CHARS or _RED_CLAUSE_PUNCT_RE.search(plain):
                flagged_this_block = True
                findings.append(
                    Finding(
                        "medium",
                        page,
                        "overlong_red_emphasis",
                        f"标红内容过长或包含整句标点（“{plain[:18]}”）：请仅对核心关键词或关键数值标红（单处 ≤ {RED_EMPHASIS_MAX_SPAN_CHARS} 字、不含逗号/句号）",
                    )
                )
        total_plain_chars = len(re.sub(r"\s+", "", plain_all))
        if not flagged_this_block and total_plain_chars > 0:
            ratio = total_red_chars / total_plain_chars
            pure_red_short = total_plain_chars >= 6 and total_red_chars == total_plain_chars and total_plain_chars > 8
            if pure_red_short or (total_plain_chars >= 16 and ratio > RED_EMPHASIS_MAX_RATIO):
                findings.append(
                    Finding(
                        "medium",
                        page,
                        "overlong_red_emphasis",
                        f"单段标红占比达 {ratio:.0%}（上限 {RED_EMPHASIS_MAX_RATIO:.0%}）：请克制标红，仅突出核心词或关键数据",
                    )
                )


def _inspect_chart_style_rules(slide: SlideSpec, page: int, findings: list[Finding]) -> None:
    """Enforce unified IEEE+Nature figure rules aligned with charts.py effective rendering."""
    default_ls = list(FIGURE_STYLE["series_linestyles"])
    default_mk = list(FIGURE_STYLE["series_markers"])
    for slot_label, ch in (("主图", slide.chart), ("右图", slide.chart_right)):
        if ch is None:
            continue
        if not ch.xlabel.strip() or not ch.ylabel.strip():
            findings.append(
                Finding(
                    "medium",
                    page,
                    "chart_missing_axis_label",
                    f"{slot_label}缺少横轴或纵轴名称（IEEE 规范要求坐标轴须标明物理量及单位）",
                )
            )
        has_right_axis = any(s.get("axis") == "right" for s in ch.series)
        if has_right_axis and not ch.ylabel_right.strip():
            findings.append(
                Finding(
                    "medium",
                    page,
                    "chart_missing_axis_label",
                    f"{slot_label}包含右侧双纵轴数据系列，但缺少右纵轴名称 ylabel_right（含单位）",
                )
            )
        if ch.kind.lower() in {"line", "multi_zone"} and len(ch.series) >= 2:
            # Resolve effective (linestyle, marker) identically to charts.py so explicit overrides
            # colliding with default styles are also caught.
            effective_pairs = [
                (
                    str(s.get("linestyle", default_ls[idx % len(default_ls)])),
                    str(s.get("marker", default_mk[idx % len(default_mk)])),
                )
                for idx, s in enumerate(ch.series)
            ]
            if len(set(effective_pairs)) < len(effective_pairs):
                findings.append(
                    Finding(
                        "medium",
                        page,
                        "chart_missing_dual_encoding",
                        f"{slot_label}多条曲线最终绘制的线型与标记完全相同：请区分线型或标记以满足 IEEE 灰度/色盲双通道区分规范",
                    )
                )


def _inspect_captions(slide: SlideSpec, page: int, findings: list[Finding]) -> None:
    """Reject AI-style self-narrating figure/table captions and bloated sentence captions."""
    captions: list[tuple[str, str]] = []
    if slide.figure_caption.strip():
        captions.append(("图注", slide.figure_caption))
    if slide.figure_caption_right.strip():
        captions.append(("右图注", slide.figure_caption_right))
    if slide.table is not None and slide.table.caption.strip():
        captions.append(("表题", slide.table.caption))

    for kind_label, raw_cap in captions:
        plain = strip_emphasis_markup(raw_cap).strip()
        for label, pattern in AI_CAPTION_BLACKLIST:
            if pattern.search(plain):
                findings.append(
                    Finding(
                        "medium",
                        page,
                        "ai_caption_style",
                        f"{kind_label}含 AI 自述式措辞“{label}”（{plain}）：请改写为简洁客观的学术名词短语，不写自绘/据原文绘制/原文 Fig./直觉示意等元说明",
                    )
                )
        compact = re.sub(r"\s+", "", plain)
        if len(compact) > CAPTION_MAX_CHARS:
            findings.append(
                Finding(
                    "medium",
                    page,
                    "caption_too_long",
                    f"{kind_label}共 {len(compact)} 字，超过 {CAPTION_MAX_CHARS} 字上限：请精简为干练的学术图名",
                )
            )


_NON_BODY = {"cover", "toc", "closing"}
_SPLIT = {"theory_result", "prose_figure", "figure_table", "zones_analysis"}
_SPLIT_RHYTHM = _SPLIT | {"prose_table"}
_WALL_EXEMPT = _NON_BODY | {"key_claim", "metrics_grid", "timeline", "gantt",
                            "achievements", "framework", "lit_matrix"}


def _split_polarity(slide: SlideSpec) -> str | None:
    """Return left-right visual polarity for split layouts to guard against rigid repetitive streaks."""
    if slide.layout not in _SPLIT_RHYTHM:
        return None
    if slide.layout == "zones_analysis":
        return "visual_left"
    if slide.layout in {"prose_figure", "figure_table"}:
        return "visual_left" if slide.figure_position == "left" else "visual_right"
    return "visual_right"


def _inspect_numbering(slides, findings):
    declared = {"图": set(), "表": set()}
    last = {"图": 0, "表": 0}
    subfigures = set()
    for page, slide in enumerate(slides, 1):
        for kind, caption in (("图", slide.figure_caption), ("图", slide.figure_caption_right),
                              ("表", slide.table.caption if slide.table else "")):
            match = re.match(kind + r"\s*(\d+)(?:\s*[(（]([a-zA-Z])[\)）])?",
                             strip_emphasis_markup(caption).strip())
            if not match:
                continue
            number, sub = int(match[1]), match[2]
            shared = (kind == "图" and number == last[kind] and sub and subfigures
                      and sub not in subfigures)
            if not shared and number != last[kind] + 1:
                findings.append(Finding("medium", page, "figure_table_number_sequence",
                                        f"{kind} {number} 编号不连续，预期 {last[kind] + 1}"))
            if kind == "图":
                if not shared:
                    subfigures.clear()
                if sub:
                    subfigures.add(sub)
            declared[kind].add(number)
            last[kind] = number

    # Resolve forward references only after collecting both caption slots.
    for page, slide in enumerate(slides, 1):
        fields = [slide.prose, slide.bullets, slide.takeaways, slide.message, slide.evidence,
                  slide.claim, [asdict(z) for z in slide.zones]]
        for kind, raw in re.findall(r"([图表])\s*(\d+)", "\n".join(_strings(fields))):
            number = int(raw)
            if number not in declared[kind] and (declared[kind] or number != 1 or len(slides) > 1):
                findings.append(Finding("medium", page, "figure_table_number_sequence",
                                        f"正文引用的{kind} {number} 未声明"))


def audit_deck_spec(spec: DeckSpec) -> list[Finding]:
    """Run Gate 1 content & anti-AI checks against a DeckSpec before build."""
    findings = _phrases("\n".join(_strings([asdict(spec.meta), spec.sections])), None)
    _inspect_terminology(spec, findings)
    _inspect_numbering(spec.slides, findings)
    limit = TITLE_MAX_CHARS_CONCLUSION if spec.meta.title_style == "conclusion" else TITLE_MAX_CHARS_TOPIC
    body = [s for s in spec.slides if s.layout not in _NON_BODY]
    if len(body) >= 5:
        ratio = sum(s.layout in _SPLIT for s in body) / len(body)
        if ratio > MAX_SPLIT_LAYOUT_RATIO:
            findings.append(Finding("medium", None, "monotonous_split_ratio", f"正文两栏版式占比达 {ratio:.1%}"))
    if len(body) >= 6:
        red_flags = [_slide_has_red_accent(s, spec.meta.theme) for s in body]
        red_pages = sum(red_flags)
        max_red_streak = 0
        cur_red_streak = 0
        for flag in red_flags:
            cur_red_streak = cur_red_streak + 1 if flag else 0
            if cur_red_streak > max_red_streak:
                max_red_streak = cur_red_streak
        red_ratio = red_pages / len(body)
        if red_ratio > MAX_RED_ACCENT_SLIDE_RATIO or max_red_streak > MAX_CONSECUTIVE_RED_SLIDES:
            findings.append(
                Finding(
                    "medium",
                    None,
                    "excessive_red_accent_pages",
                    f"正文含红强调页过多（{red_pages}/{len(body)} 页，占比 {red_ratio:.0%}，最长连续 {max_red_streak} 页）："
                    f"学术红（#C00000）仅用于少数真正需要视觉聚焦的核心指标或关键结论，请将含红正文页控制在 {MAX_RED_ACCENT_SLIDE_RATIO:.0%} 以内且不连续超过 {MAX_CONSECUTIVE_RED_SLIDES} 页",
                )
            )
    previous = None
    streak = 0
    prev_split_side: str | None = None
    split_side_streak = 0
    prev_body_sec: int | None = None
    pending_transition: int | None = None
    for page, slide in enumerate(spec.slides, 1):
        findings.extend(_phrases("\n".join(_strings(asdict(slide))), page))
        _inspect_red_emphasis(slide, page, findings, spec.meta.theme)
        _inspect_captions(slide, page, findings)
        _inspect_chart_style_rules(slide, page, findings)
        if slide.layout == "timeline" and any(ti.highlight for ti in slide.timeline_items):
            findings.append(
                Finding(
                    "medium",
                    page,
                    "unnecessary_structural_red",
                    "研究演进时间轴（timeline）各阶段同等重要，应保持统一吉大蓝白视觉主线，请移除 timeline_items[].highlight，避免刻意染红末项",
                )
            )
        has_roadmap_hl = any(fl.highlight for fl in slide.framework_layers) or any(
            d is not None and d.kind.lower() == "roadmap" and _diagram_has_highlighted_item(d)
            for d in (slide.diagram, slide.diagram_right)
        )
        if has_roadmap_hl:
            findings.append(
                Finding(
                    "medium",
                    page,
                    "unnecessary_structural_red",
                    "技术路线图（framework / roadmap）应以统一吉大蓝连贯呈现完整研究流程，请移除 highlight: true，避免中途刻意染红单一阶段",
                )
            )
        if slide.layout == "toc":
            if previous == "toc":
                findings.append(
                    Finding(
                        "medium",
                        page,
                        "duplicate_toc_slide",
                        "连续出现两页目录/章节过渡页：封面后可直接进入 PART 01 过渡页，无需重复堆叠总目录",
                    )
                )
            if slide.section_index is not None and 0 <= slide.section_index < len(spec.sections):
                pending_transition = slide.section_index
            else:
                pending_transition = None
            prose_len = len(re.sub(r"\s+", "", strip_emphasis_markup(slide.prose)))
            if prose_len > TOC_PROSE_MAX_CHARS:
                findings.append(
                    Finding(
                        "medium",
                        page,
                        "toc_prose_too_long",
                        f"章节过渡页导语共 {prose_len} 字，超过 {TOC_PROSE_MAX_CHARS} 字上限：请精简为一两句引语，避免左侧蓝底文字溢出",
                    )
                )
        elif slide.layout not in ("cover", "closing"):
            if slide.section_index is not None:
                if prev_body_sec is not None and slide.section_index != prev_body_sec:
                    if pending_transition != slide.section_index:
                        sec_name = (
                            spec.sections[slide.section_index]
                            if 0 <= slide.section_index < len(spec.sections)
                            else f"第 {slide.section_index + 1} 章"
                        )
                        findings.append(
                            Finding(
                                "medium",
                                page,
                                "missing_chapter_transition",
                                f"从第 {prev_body_sec + 1} 章切换至第 {slide.section_index + 1} 章（{sec_name}）前缺少章节过渡页：请在两章之间紧邻插入 layout: toc（section_index: {slide.section_index}）单页过渡",
                            )
                        )
                prev_body_sec = slide.section_index
            pending_transition = None
        if slide.layout == "zones_analysis" and slide.zone_palette == "pressure":
            has_pressure_zones = (
                slide.chart is not None
                and slide.chart.kind.lower() in {"line", "multi_zone"}
                and len(slide.chart.zones) >= 2
            )
            if not has_pressure_zones:
                findings.append(
                    Finding(
                        "medium",
                        page,
                        "unmatched_pressure_palette",
                        "zones_analysis 使用了红黄绿压力套色（zone_palette='pressure'），但左侧未配对多区间压力图；常规总结/启示页请改用默认纯吉大蓝白样式（zone_palette='blue'）",
                    )
                )
        bullets = list(_strings(slide.bullets))
        if sum(bool(re.match(r"^[\u4e00-\u9fffA-Za-z0-9]{2,8}[：:]", b.strip())) for b in bullets) >= 3:
            findings.append(Finding("medium", page, "ai_parallel_bullets", "至少三条要点以短语加冒号开头"))
        if slide.layout not in ("cover", "closing") and len(strip_emphasis_markup(slide.title)) > limit:
            findings.append(Finding("medium", page, "title_too_long", f"标题超过 {limit} 字"))
        count = len(re.sub(r"\s+", "", strip_emphasis_markup(slide.prose) + "".join(bullets)))
        if count > 260:
            findings.append(Finding("medium", page, "text_budget_exceeded", f"正文和要点共 {count} 字，超过 260 字"))
        elif count > 180 and slide.layout not in _WALL_EXEMPT and not any((
            slide.chart, slide.chart_right, slide.diagram, slide.diagram_right, slide.figure_path,
            slide.figure_path_right, slide.table, slide.equations, slide.zones, slide.takeaways,
            slide.framework_layers,
        )):
            findings.append(Finding("medium", page, "text_only_wall", f"纯文字达 {count} 字，缺少图表或数据支撑"))
        streak = streak + 1 if previous == slide.layout else 1
        previous = slide.layout
        if streak == 3 and slide.layout not in ("cover", "toc", "closing"):
            findings.append(Finding("medium", page, "repeated_layout_streak", f"连续三页使用 {slide.layout} 版式"))
        split_side = _split_polarity(slide)
        if split_side is None:
            prev_split_side = None
            split_side_streak = 0
        else:
            split_side_streak = split_side_streak + 1 if split_side == prev_split_side else 1
            prev_split_side = split_side
            if split_side_streak == 3 and streak < 3:
                side_desc = "左图右文" if split_side == "visual_left" else "左文右图/表"
                findings.append(
                    Finding(
                        "medium",
                        page,
                        "consecutive_same_side_splits",
                        f"连续三页采用同向左右分栏（{side_desc}）：请穿插全宽图、双图、上下结构或翻转 figure_position 打破刻板节奏",
                    )
                )
        for eq in slide.equations:
            err = validate_latex_for_omml(eq)
            if err is not None:
                findings.append(
                    Finding("high", page, "unsupported_omml_syntax", f"公式暂不支持原生编译（{err}）：{eq[:40]}")
                )
    return findings


_A = f"{{{A_NS}}}"
_M = f"{{{M_NS}}}"
_CJK = re.compile(r"[\u4e00-\u9fff]")


@dataclass(frozen=True)
class _Box:
    name: str
    x: float
    y: float
    w: float
    h: float

    @property
    def area(self):
        return self.w * self.h

    def overlaps(self, other):
        dx = min(self.x+self.w, other.x+other.w) - max(self.x, other.x)
        dy = min(self.y+self.h, other.y+other.h) - max(self.y, other.y)
        return dx > 0 and dy > 0 and dx * dy > 0.15 * min(self.area, other.area)


def _shapes(shapes, ox=0, oy=0, sx=1, sy=1):
    """Map group-local coordinates to absolute slide EMUs."""
    for shape in shapes:
        props = shape._element.xpath("./*/p:cNvPr")
        if props and props[0].get("hidden") in ("1", "true"):
            continue
        x, y = ox + (shape.left or 0)*sx, oy + (shape.top or 0)*sy
        w, h = (shape.width or 0)*sx, (shape.height or 0)*sy
        if shape.shape_type == MSO_SHAPE_TYPE.GROUP:
            xf = shape._element.grpSpPr.xfrm
            if xf is None or xf.chExt is None or xf.chOff is None:
                yield from _shapes(shape.shapes, ox, oy, sx, sy)
                continue
            gx, gy = w/(xf.chExt.cx or 1), h/(xf.chExt.cy or 1)
            yield from _shapes(shape.shapes, x-xf.chOff.x*gx, y-xf.chOff.y*gy, gx, gy)
        else:
            yield shape, _Box(shape.name, x, y, w, h)


def _inspect_fonts(root, page, findings, code="missing_ea_font"):
    for run in root.iter(_A+"r"):
        text = run.findtext(_A+"t") or ""
        if not _CJK.search(text):
            continue
        direct = run.find(_A+"rPr/"+_A+"ea")
        default = run.getparent().find(_A+"pPr/"+_A+"defRPr/"+_A+"ea")
        if not any(font is not None and font.get("typeface", "").strip() for font in (direct, default)):
            findings.append(Finding("high", page, code, f"未锁定中文字体：{text[:18]}"))


def _inspect_text(shape, box, page, findings):
    texts = []
    height = 0
    body = Inches(0.95) <= box.y <= Inches(6.65)
    for para in shape._element.iter(_A+"p"):
        defaults = para.find(_A+"pPr/"+_A+"defRPr")
        runs = []
        width = largest = 0
        for run in para.findall(_A+"r"):
            text = run.findtext(_A+"t") or ""
            if not text:
                continue
            runs.append(text)
            props = [p for p in (run.find(_A+"rPr"), defaults) if p is not None]
            size = next((int(p.get("sz"))/100 for p in props if p.get("sz")), None)
            baseline = next((p.get("baseline") for p in props if p.get("baseline")), "0")
            if body and size is not None and size < 11 and float(baseline.rstrip("%")) == 0 and text.strip():
                findings.append(Finding("high" if size < 9 else "medium", page, "font_too_small",
                                        f"{box.name} 正文字号为 {size:g} pt"))
            if size:
                largest = max(largest, size)
                width += sum(size if _CJK.match(c) else size/2 for c in text)
        if runs:
            texts.append("".join(runs))
            if box.w:
                height += math.ceil(width * Pt(1) / box.w) * largest * 1.35
    text = "\n".join(texts).strip()
    est_emu = height * Pt(1)
    if shape.has_text_frame and len(text) >= 30 and est_emu > box.h * 1.20:
        findings.append(Finding("medium", page, "likely_text_overflow", f"{box.name} 估算文字高度超过框高的 120%"))
    return text, est_emu


def _inspect_hollow_cards(slide_shapes_info, slide_area, page, findings):
    """Flag tall (>2.25 in) body cards/panels where enclosed text fills <30% and leaves >=1.90 in dead void."""
    rect_prsts = {"rect"} | _ROUNDED
    non_text_boxes = [
        box
        for shape, box, _, _, is_non_text in slide_shapes_info
        if is_non_text
    ]
    text_items = [
        (shape, box, text, est_emu)
        for shape, box, text, est_emu, _ in slide_shapes_info
        if text and est_emu > 0
    ]
    for shape, box, self_text, self_emu, _ in slide_shapes_info:
        if shape._element.tag != qn("p:sp"):
            continue
        if box.name.startswith(("bg_dual_", "bg_roadmap_", "bg_panel_")):
            continue
        if box.y < Inches(0.85) or box.y + box.h > Inches(6.95):
            continue
        if box.w < Inches(1.80) or box.h < Inches(2.25) or box.area >= 0.70 * slide_area:
            continue
        props = shape._element.find(qn("p:spPr"))
        geom = props.find(qn("a:prstGeom")) if props is not None else None
        if geom is None or geom.get("prst") not in rect_prsts:
            continue
        has_fill = props.find(qn("a:solidFill")) is not None
        has_border = props.find(qn("a:ln") + "/" + qn("a:solidFill")) is not None
        if not (has_fill or has_border):
            continue
        # Exclude containers wrapping pictures, charts, tables, OMML equations, or connectors
        if any(
            box.x - Pt(2) <= (nb.x + nb.w / 2.0) <= box.x + box.w + Pt(2)
            and box.y - Pt(2) <= (nb.y + nb.h / 2.0) <= box.y + box.h + Pt(2)
            for nb in non_text_boxes
        ):
            continue
        # Sum text height of this card itself plus text shapes enclosed inside its bounds
        total_emu = self_emu if self_text else 0.0
        for t_shape, t_box, _, t_emu in text_items:
            if t_shape is shape:
                continue
            cx = t_box.x + t_box.w / 2.0
            cy = t_box.y + t_box.h / 2.0
            if (
                box.x - Pt(2) <= cx <= box.x + box.w + Pt(2)
                and box.y - Pt(2) <= cy <= box.y + box.h + Pt(2)
                and t_box.w <= box.w + Pt(4)
                and t_box.h <= box.h + Pt(4)
            ):
                total_emu += t_emu
        if total_emu <= 0:
            continue
        fill_ratio = total_emu / box.h
        dead_h_in = (box.h - total_emu) / Inches(1)
        if fill_ratio < 0.30 and dead_h_in >= 1.90:
            findings.append(
                Finding(
                    "medium",
                    page,
                    "hollow_oversized_card",
                    f"{box.name} 卡片高 {box.h / Inches(1):.2f} in 但文字仅占 {fill_ratio:.0%}（净空高 {dead_h_in:.2f} in）：请收紧卡片高度或补充实质内容，避免空旷框体",
                )
            )


_UNPARSED_TEX_RE = re.compile(r"\\[A-Za-z]+")


def _inspect_math(root, page, findings):
    count = 0
    for wrapper in root.iter(f"{{{A14_NS}}}m"):
        equations = list(wrapper.iter(_M+"oMath"))
        valid = 0
        had_degraded = False
        had_empty = False
        for eq in equations:
            texts = [t.text or "" for t in eq.iter(_M+"t")]
            if not "".join(texts).strip():
                had_empty = True
                continue
            bad_node = next((t for t in texts if _UNPARSED_TEX_RE.search(t)), None)
            if bad_node is not None:
                had_degraded = True
                findings.append(
                    Finding("high", page, "unsupported_omml_syntax", f"公式降级为原始 LaTeX 文本：{bad_node[:40]}")
                )
                continue
            valid += 1
        if not equations or had_empty or (valid == 0 and not had_degraded):
            findings.append(Finding("high", page, "empty_omml", "公式缺少有效的数学文本"))
        count += valid
    return count


def _check_package(package, findings):
    _validate_opc_package_parts(package)
    if etree.fromstring(package.read("ppt/presentation.xml")).tag != qn("p:presentation"):
        raise ValueError("无效的演示文稿根节点")
    for name in sorted(package.namelist()):
        if re.fullmatch(r"ppt/slide(?:Masters|Layouts)/[^/]+\.xml", name):
            _inspect_fonts(etree.fromstring(package.read(name)), None, findings)


_CELL_REF_RE = re.compile(r"^\$?([A-Za-z]+)\$?(\d+)$")
_RANGE_FORMULA_RE = re.compile(r"^(?:'([^']+)'|([^'!]+))!(\$?[A-Za-z]+\$?\d+)(?::(\$?[A-Za-z]+\$?\d+))?$")
_SS_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _col_to_index(col: str) -> int:
    num = 0
    for ch in col.upper():
        num = num * 26 + (ord(ch) - ord("A") + 1)
    return num


def _index_to_col(num: int) -> str:
    chars = []
    while num > 0:
        num, rem = divmod(num - 1, 26)
        chars.append(chr(ord("A") + rem))
    return "".join(reversed(chars))


def _validate_opc_package_parts(package: ZipFile) -> None:
    """Validate OPC [Content_Types].xml mappings and all internal .rels targets inside a ZIP archive."""
    names = {n for n in package.namelist() if not n.endswith("/")}
    if "[Content_Types].xml" not in names:
        raise ValueError("缺少 [Content_Types].xml")
    types = etree.fromstring(package.read("[Content_Types].xml"))
    ct = "{http://schemas.openxmlformats.org/package/2006/content-types}"
    if types.tag != ct + "Types":
        raise ValueError("无效的内容类型清单")
    overrides: set[str] = set()
    for override in types.findall(ct + "Override"):
        part = override.get("PartName", "")
        if not part.startswith("/") or part[1:] not in names or not override.get("ContentType"):
            raise ValueError(f"无效的内容类型声明 {part}")
        overrides.add(part[1:].lower())
    defaults: set[str] = set()
    for default in types.findall(ct + "Default"):
        ext = (default.get("Extension") or "").lstrip(".").lower()
        if not ext or not default.get("ContentType"):
            raise ValueError("无效的默认内容类型")
        defaults.add(ext)
    for part in sorted(names):
        if part == "[Content_Types].xml":
            continue
        base = posixpath.basename(part)
        ext = base.rsplit(".", 1)[1].lower() if "." in base else ""
        if part.lower() not in overrides and ext not in defaults:
            raise ValueError(f"[Content_Types].xml 缺少部件 /{part} 的内容类型映射")
    if "_rels/.rels" not in names:
        raise ValueError("缺少根关系清单 _rels/.rels")
    for name in sorted(names):
        if name.endswith(".rels"):
            base = posixpath.dirname(posixpath.dirname(name))
            root = etree.fromstring(package.read(name))
            if root.tag != "{http://schemas.openxmlformats.org/package/2006/relationships}Relationships":
                raise ValueError(f"无效的关系清单 {name}")
            for rel in root.findall("{*}Relationship"):
                if rel.get("TargetMode") == "External":
                    continue
                target = rel.get("Target", "").partition("#")[0]
                path = posixpath.normpath(posixpath.join(base, target)).lstrip("/")
                if path not in names:
                    raise ValueError(f"{name} 缺少关系目标 {target}")


def read_pptx_chart_channel(pptx_or_prs: str | Path | Any) -> str | None:
    """Read the recorded jlu-ppt chart channel ('origin' | 'fallback' | 'none') from PPTX core properties."""
    if hasattr(pptx_or_prs, "core_properties"):
        prs = pptx_or_prs
    else:
        try:
            prs = Presentation(str(pptx_or_prs))
        except (OSError, BadZipFile, KeyError, ValueError, etree.XMLSyntaxError):
            return None
    raw_kw = (prs.core_properties.keywords or "").strip()
    for tok in raw_kw.split():
        if tok.startswith(CHART_CHANNEL_TAG_PREFIX):
            val = tok[len(CHART_CHANNEL_TAG_PREFIX):].strip().lower()
            if val in {"origin", "fallback", "none"}:
                return val
    return None


def _load_workbook_sheets(blob: bytes) -> dict[str, dict[str, str]]:
    """Validate OPC package integrity of an embedded XLSX workbook and parse all worksheet cells (numbers & strings)."""
    with ZipFile(BytesIO(blob)) as wb:
        _validate_opc_package_parts(wb)
        wb_xml = etree.fromstring(wb.read("xl/workbook.xml"))
        if wb_xml.tag != f"{{{_SS_NS}}}workbook":
            raise ValueError("无效的工作簿根节点")
        shared_strings: list[str] = []
        if "xl/sharedStrings.xml" in wb.namelist():
            sst_xml = etree.fromstring(wb.read("xl/sharedStrings.xml"))
            for si in sst_xml.findall(f"{{{_SS_NS}}}si"):
                shared_strings.append("".join(t.text or "" for t in si.iter(f"{{{_SS_NS}}}t")))
        rels_xml = etree.fromstring(wb.read("xl/_rels/workbook.xml.rels"))
        rel_map = {
            r.get("Id"): posixpath.normpath(posixpath.join("xl", r.get("Target", ""))).lstrip("/")
            for r in rels_xml.findall("{*}Relationship")
            if r.get("TargetMode") != "External"
        }
        sheets: dict[str, dict[str, str]] = {}
        for sheet_el in wb_xml.findall(f".//{{{_SS_NS}}}sheet"):
            name = sheet_el.get("name", "")
            rid = sheet_el.get(qn("r:id"))
            target = rel_map.get(rid or "")
            if not target or target not in wb.namelist():
                raise ValueError(f"工作簿缺少工作表部件 {name}")
            sxml = etree.fromstring(wb.read(target))
            cells: dict[str, str] = {}
            for cell in sxml.findall(f".//{{{_SS_NS}}}c"):
                ref = cell.get("r")
                if not ref:
                    continue
                ctype = cell.get("t", "")
                if ctype == "inlineStr":
                    cells[ref.upper()] = "".join(t.text or "" for t in cell.iter(f"{{{_SS_NS}}}t"))
                else:
                    val_el = cell.find(f"{{{_SS_NS}}}v")
                    if val_el is None or val_el.text is None:
                        continue
                    if ctype == "s" and val_el.text.isdigit():
                        idx = int(val_el.text)
                        if 0 <= idx < len(shared_strings):
                            cells[ref.upper()] = shared_strings[idx]
                    else:
                        cells[ref.upper()] = val_el.text
            sheets[name] = cells
        if not sheets:
            raise ValueError("工作簿不含有效工作表")
        return sheets


def _read_formula_strings(sheets: dict[str, dict[str, str]], formula: str) -> list[str] | None:
    m = _RANGE_FORMULA_RE.match((formula or "").strip())
    if not m:
        return None
    sheet_name = m.group(1) or m.group(2)
    start_ref, end_ref = m.group(3), m.group(4) or m.group(3)
    if sheet_name not in sheets:
        return None
    ms, me = _CELL_REF_RE.match(start_ref), _CELL_REF_RE.match(end_ref)
    if not ms or not me:
        return None
    c1, r1 = _col_to_index(ms.group(1)), int(ms.group(2))
    c2, r2 = _col_to_index(me.group(1)), int(me.group(2))
    if c1 > c2 or r1 > r2:
        return None
    cells = sheets[sheet_name]
    out: list[str] = []
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            raw = cells.get(f"{_index_to_col(c)}{r}")
            if raw is None:
                return None
            out.append(raw)
    return out


def _read_formula_numbers(sheets: dict[str, dict[str, str]], formula: str) -> list[float] | None:
    raw_vals = _read_formula_strings(sheets, formula)
    if raw_vals is None:
        return None
    out: list[float] = []
    for raw in raw_vals:
        try:
            out.append(float(raw))
        except ValueError:
            return None
    return out


def _extract_cat_values(series) -> tuple[str | None, list[str] | None, bool]:
    cat_el = series.find(qn("c:cat"))
    if cat_el is None:
        return None, None, False
    ref = cat_el.find(qn("c:strRef"))
    cache_tag = "c:strCache"
    is_numeric = False
    if ref is None:
        ref = cat_el.find(qn("c:numRef"))
        cache_tag = "c:numCache"
        is_numeric = True
    if ref is None:
        return None, None, False
    formula = ref.findtext(qn("c:f"))
    cache = ref.find(qn(cache_tag))
    if cache is None:
        return formula, None, is_numeric
    points = cache.findall(qn("c:pt"))
    count = cache.find(qn("c:ptCount"))
    if count is None or not (count.get("val") or "").isdigit():
        return formula, None, is_numeric
    expected_n = int(count.get("val"))
    if len(points) != expected_n:
        return formula, None, is_numeric
    try:
        actual = {int(pt.get("idx")): (pt.findtext(qn("c:v")) or "") for pt in points}
        return formula, [actual[i] for i in range(expected_n)], is_numeric
    except (KeyError, TypeError, ValueError):
        return formula, None, is_numeric


def _categories_match(lhs: list[str] | None, rhs: list[Any], *, allow_numeric: bool = False) -> bool:
    if lhs is None or len(lhs) != len(rhs):
        return False
    for a, b in zip(lhs, rhs):
        sa, sb = str(a).strip(), str(b).strip()
        if sa == sb:
            continue
        # Preserve string category distinctions (e.g. "001" vs "1"): only compare numerically
        # when the reference is explicitly numeric (c:numRef) or the expected value is a non-bool number.
        numeric_expected = isinstance(b, (int, float)) and not isinstance(b, bool)
        if allow_numeric or numeric_expected:
            try:
                fa, fb = float(sa), float(sb)
                if math.isfinite(fa) and math.isfinite(fb) and math.isclose(fa, fb, rel_tol=0, abs_tol=1e-6):
                    continue
            except ValueError:
                pass
        return False
    return True


def _extract_cache_values(series, key) -> tuple[str | None, list[float] | None]:
    num_ref = series.find(qn("c:" + key) + "/" + qn("c:numRef"))
    if num_ref is None:
        return None, None
    formula = num_ref.findtext(qn("c:f"))
    cache = num_ref.find(qn("c:numCache"))
    if cache is None:
        return formula, None
    points = cache.findall(qn("c:pt"))
    count = cache.find(qn("c:ptCount"))
    if count is None or not (count.get("val") or "").isdigit():
        return formula, None
    expected_n = int(count.get("val"))
    if len(points) != expected_n:
        return formula, None
    try:
        actual = {int(pt.get("idx")): float(pt.findtext(qn("c:v"))) for pt in points}
        return formula, [actual[i] for i in range(expected_n)]
    except (KeyError, TypeError, ValueError):
        return formula, None


def _values_close(lhs: list[float] | None, rhs: list[Any]) -> bool:
    if lhs is None or len(lhs) != len(rhs):
        return False
    try:
        return all(math.isclose(a, float(b), rel_tol=0, abs_tol=1e-6) for a, b in zip(lhs, rhs))
    except (TypeError, ValueError):
        return False


def _verify_embedded_workbook(chart_part, root) -> tuple[dict[str, dict[str, str]] | None, str | None]:
    """Verify embedded XLSX workbook exists, parses cleanly, and matches every chart numCache."""
    ext = root.find(qn("c:externalData"))
    if ext is None:
        return None, "原生图表缺少内嵌 Excel 数据源（c:externalData）"
    rid = ext.get(qn("r:id"))
    if not rid:
        return None, "原生图表内嵌数据源缺少关系标识"
    try:
        wb_part = chart_part.related_part(rid)
        sheets = _load_workbook_sheets(wb_part.blob)
    except (KeyError, BadZipFile, ValueError, etree.XMLSyntaxError) as exc:
        return None, f"内嵌 Excel 工作簿损坏或不可解析（{exc}）"

    for ser in root.iter(qn("c:ser")):
        if ser.find(qn("c:cat")) is not None:
            cat_formula, cat_cached, is_num_cat = _extract_cat_values(ser)
            if cat_cached is None:
                return sheets, "图表系列横轴分类（cat）缓存缺失或格式非法"
            if not (cat_formula or "").strip():
                return sheets, "图表系列横轴分类（cat）缺少工作簿数据引用公式（c:f）"
            wb_cats = _read_formula_strings(sheets, cat_formula)
            if not _categories_match(wb_cats, cat_cached, allow_numeric=is_num_cat):
                return sheets, f"内嵌工作簿分类区域 {cat_formula} 与图表横轴缓存不一致"
        for key in ("val", "xVal", "yVal"):
            if ser.find(qn("c:" + key)) is None:
                continue
            formula, cached = _extract_cache_values(ser, key)
            if cached is None:
                return sheets, f"图表系列 {key} 缓存缺失或格式非法"
            if not (formula or "").strip():
                return sheets, f"图表系列 {key} 缺少工作簿数据引用公式（c:f）"
            wb_vals = _read_formula_numbers(sheets, formula)
            if not _values_close(wb_vals, cached):
                return sheets, f"内嵌工作簿数据区域 {formula} 与图表缓存不一致"
    return sheets, None


def _chart_matches(root, chart, sheets: dict[str, dict[str, str]] | None) -> str | None:
    if native_chart_incompatibilities(chart):
        return "结构稿包含原生图表不支持的特性（如双纵轴/分区带/标注）"
    has_right_axis = any(s.get("axis") == "right" for s in chart.series)
    val_axes = list(root.iter(qn("c:valAx")))
    if has_right_axis and len(val_axes) < 2:
        return "双纵轴图表缺少次数值坐标轴（c:valAx）"
    series = list(root.iter(qn("c:ser")))
    if len(series) != len(chart.series):
        return f"图表系列数不一致（预期 {len(chart.series)}，实际 {len(series)}）"
    for node, data in zip(series, chart.series):
        if chart.kind.lower() != "scatter":
            expected_x = data.get("x", chart.x)
            cat_formula, cat_cached, is_num_cat = _extract_cat_values(node)
            strict_str_spec = all(isinstance(v, str) for v in expected_x)
            allow_num = is_num_cat and not strict_str_spec
            if not _categories_match(cat_cached, expected_x, allow_numeric=allow_num):
                return "图表横轴分类缓存与结构稿不一致（cat）"
            if sheets is not None:
                if not (cat_formula or "").strip():
                    return "图表横轴分类（cat）缺少工作簿数据引用公式（c:f）"
                wb_cats = _read_formula_strings(sheets, cat_formula)
                if not _categories_match(wb_cats, expected_x, allow_numeric=allow_num):
                    return f"内嵌 Excel 工作簿横轴分类与结构稿不一致（{cat_formula}）"
        checks = (
            (("xVal", data.get("x", chart.x)), ("yVal", data["y"]))
            if chart.kind.lower() == "scatter"
            else (("val", data["y"]),)
        )
        for key, expected_vals in checks:
            formula, cached = _extract_cache_values(node, key)
            if not _values_close(cached, expected_vals):
                return f"图表缓存数值与结构稿不一致（{key}）"
            if sheets is not None:
                if not (formula or "").strip():
                    return f"图表系列 {key} 缺少工作簿数据引用公式（c:f）"
                wb_vals = _read_formula_numbers(sheets, formula)
                if not _values_close(wb_vals, expected_vals):
                    return f"内嵌 Excel 工作簿数值与结构稿不一致（{formula}）"
    return None


def _inspect_charts(slide, spec, page, findings, *, origin_available: bool = True):
    slots = (spec.chart, spec.chart_right) if spec else ()
    expected = [ch for ch in slots if ch and should_use_native_chart(ch, origin_available=origin_available)]
    refs = list(slide._element.iter(qn("c:chart")))
    if spec and len(refs) != len(expected):
        findings.append(Finding("high", page, "chart_data_mismatch", "原生图表数量与结构稿不一致"))
    for i, ref in enumerate(refs):
        chart_part = slide.part.related_part(ref.get(qn("r:id")))
        root = etree.fromstring(chart_part.blob)
        _inspect_fonts(root, page, findings, "missing_chart_ea_font")
        sheets, wb_err = _verify_embedded_workbook(chart_part, root)
        if wb_err is not None:
            findings.append(Finding("high", page, "chart_data_mismatch", f"第 {i+1} 幅图表{wb_err}"))
        elif i < len(expected):
            err = _chart_matches(root, expected[i], sheets)
            if err is not None:
                findings.append(Finding("high", page, "chart_data_mismatch", f"第 {i+1} 幅图表{err}"))


def _picture_dpis(spec, *, origin_available: bool = True):
    """Match non-background pictures in the same slot order as DeckBuilder."""
    if spec is None:
        return
    for chart, diagram, path in ((spec.chart, spec.diagram, spec.figure_path),
                                 (spec.chart_right, spec.diagram_right, spec.figure_path_right)):
        if chart and not should_use_native_chart(chart, origin_available=origin_available):
            if should_use_origin_chart(chart, origin_available=origin_available):
                yield (ORIGIN_EXPORT_DPI, True)
            else:
                yield (chart.dpi, False)
        elif diagram and not should_use_native_diagram(diagram):
            yield (diagram.dpi, False)
        elif path:
            yield None
    if spec.framework_layers and spec.framework_render_mode.lower() == "image":
        yield (300, False)


def _inspect_picture(shape, box, blob, dpi_info, page, findings):
    try:
        with Image.open(BytesIO(blob)) as image:
            if image.format in {"WMF", "EMF"}:
                return
            px, py = image.size
            resolution = image.info.get("dpi")
    except UnidentifiedImageError:
        return
    rect = shape._element.find(".//" + qn("a:srcRect"))
    if rect is not None:
        px *= 1 - (int(rect.get("l", 0)) + int(rect.get("r", 0))) / 100000
        py *= 1 - (int(rect.get("t", 0)) + int(rect.get("b", 0))) / 100000
    w, h = box.w / Inches(1), box.h / Inches(1)
    if min(px, py) <= 0 or not 0.97 * h * px <= w * py <= 1.03 * h * px:
        findings.append(Finding("high", page, "image_aspect_distorted", f"{box.name} 裁切后宽高比偏差超过 3%"))
    effective = min(px / w, py / h)
    if min(w, h) >= 0.5 and effective < MIN_IMAGE_DPI:
        findings.append(Finding("medium", page, "image_low_resolution", f"{box.name} 有效分辨率 {effective:.1f} DPI"))
    if isinstance(dpi_info, tuple):
        dpi, force_dpi = dpi_info
    else:
        dpi, force_dpi = dpi_info, False
    if dpi and min(px, py) > 0:
        dx, dy = (dpi, dpi) if force_dpi else (resolution or (dpi, dpi))
        size = FIGURE_STYLE["tick_size"] * min(w * dx / px, h * dy / py)
        if size < MIN_RASTER_FONT_PT:
            findings.append(Finding("medium", page, "raster_text_too_small", f"{box.name} 等效字号 {size:.1f} pt"))


def _audit_origin_provenance(
    expected_spec: DeckSpec | None,
    origin_manifest: str | Path | None,
    pptx_path: str | Path,
    findings: list[Finding],
    *,
    slide_pic_hashes: dict[int, set[str]] | None = None,
    origin_available: bool = True,
) -> None:
    """Verify Origin .opju project, 600 DPI PNG/SVG exports, embedded slide images, and data SHA-256."""
    if expected_spec is None:
        return
    expected_origin: list[tuple[int, str, str, Any]] = []
    for page, slide_spec in enumerate(expected_spec.slides, 1):
        for slot, ch in (("primary", slide_spec.chart), ("right", slide_spec.chart_right)):
            if ch is not None and should_use_origin_chart(ch, origin_available=origin_available):
                suffix = "_right" if slot == "right" else ""
                expected_origin.append((page, slot, f"slide_{page:02d}{suffix}", ch))
    if not expected_origin:
        return

    sibling = Path(pptx_path).resolve().with_name(f"{Path(pptx_path).stem}_origin_manifest.json")
    mpath = Path(origin_manifest) if origin_manifest is not None else sibling
    if not mpath.is_file():
        findings.append(Finding("high", None, "origin_provenance_mismatch", f"缺少 Origin 溯源清单：{mpath.name}"))
        return
    try:
        payload = json.loads(mpath.read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        findings.append(Finding("high", None, "origin_provenance_mismatch", f"Origin 溯源清单无法解析：{exc}"))
        return

    if payload.get("engine") != "origin":
        findings.append(Finding("high", None, "origin_provenance_mismatch", "Origin 溯源清单引擎标识非 origin"))
    opju_raw = str(payload.get("opju_path", "")).strip()
    opju_path = Path(opju_raw) if opju_raw else Path()
    if not opju_raw or not opju_path.is_file() or opju_path.stat().st_size <= 0:
        findings.append(Finding("high", None, "origin_provenance_mismatch", f"配套可编辑 Origin 工程文件缺失或为空：{opju_raw}"))
    elif payload.get("opju_sha256"):
        actual_opju_sha = hashlib.sha256(opju_path.read_bytes()).hexdigest()
        if actual_opju_sha != payload["opju_sha256"]:
            findings.append(Finding("high", None, "origin_provenance_mismatch", "配套 Origin 工程文件哈希与溯源清单不一致"))

    charts_map = payload.get("charts") or {}
    for page, _slot, key, ch in expected_origin:
        entry = charts_map.get(key)
        if not isinstance(entry, dict):
            findings.append(Finding("high", page, "origin_provenance_mismatch", f"Origin 溯源清单缺少图表条目 {key}"))
            continue
        expected_hash = chart_data_fingerprint(ch)
        if entry.get("data_sha256") != expected_hash:
            findings.append(Finding("high", page, "origin_provenance_mismatch", f"图表 {key} 数据指纹与结构稿不一致"))
        if ch.source_sha256 and entry.get("source_sha256") != ch.source_sha256:
            findings.append(Finding("high", page, "origin_provenance_mismatch", f"图表 {key} 原始数据文件哈希与溯源记录不一致"))
        png_disk_sha: str | None = None
        for field_name, sha_key, label in (
            ("png_path", "png_sha256", "600 DPI PNG"),
            ("svg_path", "svg_sha256", "矢量 SVG"),
        ):
            p_raw = str(entry.get(field_name, "")).strip()
            p_obj = Path(p_raw) if p_raw else Path()
            if not p_raw or not p_obj.is_file() or p_obj.stat().st_size <= 0:
                findings.append(Finding("high", page, "origin_provenance_mismatch", f"图表 {key} 缺失 {label} 产物：{p_raw}"))
                continue
            disk_sha = hashlib.sha256(p_obj.read_bytes()).hexdigest()
            if entry.get(sha_key) and disk_sha != entry[sha_key]:
                findings.append(Finding("high", page, "origin_provenance_mismatch", f"图表 {key} 的 {label} 文件内容与溯源哈希不一致"))
            if field_name == "png_path":
                png_disk_sha = entry.get(sha_key) or disk_sha
        if slide_pic_hashes is not None and png_disk_sha:
            if png_disk_sha not in slide_pic_hashes.get(page, set()):
                findings.append(
                    Finding("high", page, "origin_provenance_mismatch", f"第 {page} 页 PPTX 内嵌图件与 Origin 导出 PNG 哈希不一致（{key}）")
                )


def _dark_fill(props):
    if props is None:
        return False
    color = props.find(qn("a:solidFill") + "/" + qn("a:srgbClr"))
    if color is None:
        return False
    r, g, b = bytes.fromhex(color.get("val"))
    return 0.299*r + 0.587*g + 0.114*b < 95


def _static_boxes(slide):
    layout = slide.slide_layout
    for layer in (layout, layout.slide_master):
        for shape, box in _shapes(layer.shapes):
            if not shape.is_placeholder and not box.name.startswith("bg_") and min(box.w, box.h) >= Inches(0.05):
                yield box


def _body_footer_top(slide) -> float | None:
    """Return the top EMU coordinate of the static footer boundary on a body slide layout."""
    tops = [
        box.y
        for shape, box in _shapes(slide.slide_layout.shapes)
        if not shape.is_placeholder and box.name in {"footer", "page"} and box.y >= Inches(5.0)
    ]
    return min(tops) if tops else None


_ROUNDED = {"roundRect", "round1Rect", "round2SameRect", "round2DiagRect", "snipRoundRect"}


def audit_pptx_file(
    pptx_path: str | Path,
    *,
    brand_registry: BrandRegistry | None = None,
    expected_spec: DeckSpec | None = None,
    origin_manifest: str | Path | None = None,
    origin_available: bool | None = None,
) -> QAReport:
    """Run Gate 2 OOXML, typography, geometry, overlap, OMML, Origin provenance, and brand integrity checks."""
    report = QAReport(str(pptx_path), 0, 0, 0)
    findings = report.findings
    brands = {}
    slide_pic_hashes: dict[int, set[str]] = {}
    try:
        with ZipFile(pptx_path) as package:
            _check_package(package, findings)
            media = [n for n in package.namelist() if n.startswith("ppt/media/") and not n.endswith("/")]
            report.media_count = len(media)
            if media:
                known = (brand_registry or BrandRegistry()).known_image_hashes()
                for name in media:
                    asset = known.get(hashlib.sha256(package.read(name)).hexdigest())
                    if asset:
                        brands[name] = asset
        deck = Presentation(str(pptx_path))
        report.slide_count = len(deck.slides)
    except (BadZipFile, KeyError, ValueError, etree.XMLSyntaxError) as exc:
        findings.append(Finding("high", None, "corrupt_package_structure", str(exc)))
        return report

    recorded_channel = read_pptx_chart_channel(deck)
    effective_origin_manifest = origin_manifest
    if recorded_channel == "origin":
        # Recorded Origin identity inside the PPTX cannot be bypassed by host environment or --no-origin
        effective_origin_available = True
    elif recorded_channel == "fallback":
        # Recorded Channel 2 identity ignores stale sibling manifests from earlier Origin builds
        effective_origin_available = False
        effective_origin_manifest = None
    elif origin_available is not None:
        effective_origin_available = bool(origin_available)
    elif origin_manifest is not None:
        effective_origin_available = True
    elif Path(pptx_path).resolve().with_name(f"{Path(pptx_path).stem}_origin_manifest.json").is_file():
        effective_origin_available = True
    elif expected_spec is not None and any(
        ch is not None and ch.render_mode.lower() == "origin"
        for sl in expected_spec.slides
        for ch in (sl.chart, sl.chart_right)
    ):
        effective_origin_available = True
    else:
        effective_origin_available = is_origin_available()
    width, height = deck.slide_width, deck.slide_height
    if brand_registry is not None:
        try:
            errors = brand_registry.verify_all()
        except (BrandIntegrityError, OSError) as exc:
            errors = [str(exc)]
        findings.extend(Finding("high", None, "brand_tampered", error) for error in errors)
    body_count = dark_count = 0
    for page, slide in enumerate(deck.slides, 1):
        spec = expected_spec.slides[page - 1] if expected_spec and page <= len(expected_spec.slides) else None
        slide_layout = spec.layout if spec else slide.slide_layout.name.lower()
        _inspect_charts(slide, spec, page, findings, origin_available=effective_origin_available)
        dpis = _picture_dpis(spec, origin_available=effective_origin_available)
        rounded = 0
        dark = _dark_fill(slide._element.find(".//" + qn("p:bgPr")))
        if any(slide._element.find(".//" + qn("a:" + tag)) is not None for tag in ("gradFill", "outerShdw", "glow")):
            findings.append(Finding("medium", page, "banned_visual_effect", "含渐变、阴影或发光效果"))
        _inspect_fonts(slide._element, page, findings)
        count = _inspect_math(slide._element, page, findings)
        report.omml_count += count
        colors = {c.get("val", "").upper() for c in slide._element.iter(_A+"srgbClr")}
        for color in sorted(colors & BANNED_HEX_COLORS):
            findings.append(Finding("high", page, "banned_garish_color", f"使用了禁用色 #{color}"))
        blocks = []
        texts = []
        body_pictures = []
        slide_shapes_info = []
        inset_source = None
        footer_top = _body_footer_top(slide) if slide_layout not in _NON_BODY else None
        for z_idx, (shape, box) in enumerate(_shapes(slide.shapes)):
            is_line = shape.shape_type == MSO_SHAPE_TYPE.LINE or shape._element.tag == qn("p:cxnSp")
            bad_size = (
                (box.w < 0 or box.h < 0 or (box.w == 0 and box.h == 0))
                if is_line
                else (box.w <= 0 or box.h <= 0)
            )
            if bad_size:
                findings.append(
                    Finding("high", page, "non_positive_shape_size", f"{box.name} 尺寸非正（w={box.w}, h={box.h}）")
                )
            if min(box.x, box.y, width-box.x-box.w, height-box.y-box.h) < -Pt(1):
                findings.append(Finding("high", page, "shape_out_of_bounds", f"{box.name} 超出画布"))
            text, est_emu = _inspect_text(shape, box, page, findings)
            if text:
                texts.append(text)
            picture = shape._element.tag == qn("p:pic")
            is_non_text = bool(
                picture
                or shape.has_chart
                or shape.has_table
                or is_line
                or shape._element.find(".//" + _M + "oMath") is not None
            )
            slide_shapes_info.append((shape, box, text, est_emu, is_non_text))
            if brand_registry and brands and box.h > 0:
                for blip in shape._element.iter(_A+"blip"):
                    rid = blip.get(qn("r:embed"))
                    if not rid:
                        continue
                    part = slide.part.related_part(rid)
                    asset = brands.get(str(part.partname).lstrip("/"))
                    if not asset or not asset.aspect_ratio:
                        continue
                    expected_width = box.h * asset.aspect_ratio
                    if not 0.97 * expected_width <= box.w <= 1.03 * expected_width:
                        findings.append(Finding("high", page, "brand_aspect_distorted",
                                                f"{box.name} 中的 {asset.key} 宽高比偏差超过 3%"))
            is_bg = bool(picture and box.name.startswith("bg_"))
            if footer_top is not None and not is_bg and box.y >= Inches(0.85) and box.y + box.h > footer_top + Pt(1):
                findings.append(
                    Finding(
                        "high",
                        page,
                        "body_footer_overflow",
                        f"{box.name} 底边超出页脚分界线（{((box.y + box.h) / Inches(1)):.2f} in > {(footer_top / Inches(1)):.2f} in）",
                    )
                )
            is_brand_pic = False
            in_body_zone = Inches(0.95) <= box.y <= Inches(6.65)
            props = shape._element.find(qn("p:spPr"))
            geom = props.find(qn("a:prstGeom")) if props is not None else None
            if geom is not None:
                if in_body_zone and geom.get("prst") in _ROUNDED:
                    rounded += 1
                if geom.get("prst") == "rect" and box.area >= 0.8 * width * height:
                    dark |= _dark_fill(props)
            if picture and not is_bg and min(box.w, box.h) > 0:
                blip = shape._element.find(".//" + qn("a:blip"))
                rid = blip.get(qn("r:embed")) if blip is not None else None
                if rid:
                    part = slide.part.related_part(rid)
                    slide_pic_hashes.setdefault(page, set()).add(hashlib.sha256(part.blob).hexdigest())
                    is_brand_pic = str(part.partname).lstrip("/") in brands
                    if not is_brand_pic:
                        if spec and spec.inset_zoom and inset_source is None:
                            inset_source = box
                        _inspect_picture(shape, box, part.blob, next(dpis, None), page, findings)
            if picture and in_body_zone and not is_bg and not is_brand_pic and box.h > 0:
                body_pictures.append(box)
            if box.area and (text or picture or shape.has_chart or shape.has_table or shape._element.find(".//"+_M+"oMath") is not None):
                blocks.append((z_idx, box, is_bg))
        if rounded >= 3:
            findings.append(Finding("medium", page, "banned_rounded_card", f"正文区含 {rounded} 个圆角卡片"))
        if slide_layout not in _NON_BODY:
            body_count += 1
            dark_count += int(dark)
            _inspect_hollow_cards(slide_shapes_info, width * height, page, findings)
        for static in _static_boxes(slide):
            for _, block, bg in blocks:
                if not bg and block.overlaps(static):
                    findings.append(Finding("high", page, "shape_overlap", f"{block.name} 与版式 {static.name} 重叠超过 15%"))
        # Only flag wide banners squeezed into a single-picture half-column (never legitimate dual_figure slides)
        if slide_layout != "dual_figure" and len(body_pictures) == 1:
            pic_box = body_pictures[0]
            ar = pic_box.w / pic_box.h
            if ar >= 2.2 and pic_box.w < 0.62 * width and pic_box.h < Inches(2.15):
                findings.append(
                    Finding(
                        "medium",
                        page,
                        "figure_aspect_layout_mismatch",
                        f"{pic_box.name} 为宽横幅图（宽高比 {ar:.2f}）却被压缩在半栏内，建议改用 top_bottom 或 hero_figure 版式",
                    )
                )
        for (z1, first, bg1), (z2, second, bg2) in combinations(blocks, 2):
            # Only exempt an explicitly bg_-marked backdrop strictly underneath the other shape
            if (bg1 and z1 < z2) or (bg2 and z2 < z1):
                continue
            # The generated inset and its caption intentionally cover only their source photo.
            if first is inset_source and second.name in {f"bg_inset_crop_s{page:02d}", f"inset_label_s{page:02d}"}:
                continue
            if first.overlaps(second):
                findings.append(Finding("high", page, "shape_overlap", f"{first.name} 与 {second.name} 重叠超过 15%"))
        findings.extend(_phrases("\n".join(texts), page))
        report.slide_summaries.append({"slide": page, "shape_count": len(slide.shapes), "omml_count": count})
    _audit_origin_provenance(
        expected_spec,
        effective_origin_manifest,
        pptx_path,
        findings,
        slide_pic_hashes=slide_pic_hashes,
        origin_available=effective_origin_available,
    )
    if body_count >= 4 and dark_count / body_count > MAX_DARK_SLIDE_RATIO:
        findings.append(Finding("medium", None, "excessive_dark_slides", f"深色正文页占比达 {dark_count/body_count:.1%}"))
    if expected_spec is not None:
        pages_with_bad_math = {f.slide for f in findings if f.code == "unsupported_omml_syntax"}
        for page, slide_spec in enumerate(expected_spec.slides, 1):
            if page in pages_with_bad_math:
                continue
            for eq in slide_spec.equations:
                err = validate_latex_for_omml(eq)
                if err is not None:
                    findings.append(
                        Finding("high", page, "unsupported_omml_syntax", f"公式暂不支持原生编译（{err}）：{eq[:40]}")
                    )
        expected = sum(len(s.equations) for s in expected_spec.slides)
        if report.omml_count < expected:
            findings.append(Finding("high", None, "missing_omml_equations",
                                    f"预期 {expected} 个原生公式，实际 {report.omml_count} 个"))
    return report
