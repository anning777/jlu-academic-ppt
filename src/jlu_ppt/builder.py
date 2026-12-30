"""Deterministic 16:9 PPTX compiler for JLU Blue-White Academic Paradigm."""

from __future__ import annotations

import math
import tempfile
from collections.abc import Callable
from dataclasses import replace
from pathlib import Path
from typing import Any

from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR
from pptx.util import Inches, Pt

from .brand import BrandAsset, BrandRegistry
from .charts import render_chart
from .diagrams import render_diagram, render_roadmap
from .masters import build_theme_presentation
from .native_charts import add_native_chart
from .native_diagrams import add_inset_zoom_overlay, add_native_diagram, add_native_roadmap
from .ooxml import (
    add_omml_equation,
    add_rich_paragraph,
    remove_shape_shadow,
    set_shape_border,
    style_three_line_table,
)
from .origin_charts import (
    OriginBatchArtifacts,
    OriginChartJob,
    OriginRenderError,
    is_origin_available,
    render_deck_charts_in_origin,
)
from .schema import (
    DeckSpec,
    SlideSpec,
    prose_figure_takeaway_layout,
    should_use_native_chart,
    should_use_native_diagram,
    should_use_origin_chart,
    strip_emphasis_markup,
)
from .tokens import (
    ACADEMIC_RED,
    BG_SUBTLE,
    BG_TAB_INACTIVE,
    BG_WHITE,
    BLUE_CARD_ACCENTS,
    BLUE_CARD_ALT_BG,
    BLUE_CARD_BADGE_BG,
    BORDER_BLUE,
    BORDER_GRAY,
    CHART_CHANNEL_TAG_PREFIX,
    CHROME_LAYOUT,
    FONT_BODY_CN,
    FONT_BODY_EN,
    FONT_CITATION_EN,
    FONT_TITLE_CN,
    FONT_TITLE_EN,
    INK_BLACK,
    INK_BODY,
    INK_CAPTION,
    INK_MUTED,
    JLU_BLUE,
    JLU_DEEP_BLUE,
    JLU_NAVY,
    JLU_SOFT_BLUE,
    SLIDE_HEIGHT_IN,
    SLIDE_WIDTH_IN,
    ZONE_HIGH_HEADER,
    ZONE_LOW_HEADER,
    ZONE_MID_HEADER,
    hex_to_rgb_tuple,
)


def _rgb(hex_color: str) -> RGBColor:
    return RGBColor(*hex_to_rgb_tuple(hex_color))


def _add_rect(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    *,
    fill_hex: str | None = None,
    border_hex: str | None = None,
    border_pt: float = 1.0,
    shape_type=MSO_SHAPE.RECTANGLE,
):
    shp = slide.shapes.add_shape(
        shape_type,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    if fill_hex is None:
        shp.fill.background()
    else:
        shp.fill.solid()
        shp.fill.fore_color.rgb = _rgb(fill_hex)
    set_shape_border(shp, border_hex, width_pt=border_pt)
    remove_shape_shadow(shp)
    return shp


def _add_textbox(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    *,
    margin_lr: float = 0.06,
    margin_tb: float = 0.04,
    anchor=MSO_ANCHOR.TOP,
    name: str | None = None,
):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margin_lr)
    tf.margin_right = Inches(margin_lr)
    tf.margin_top = Inches(margin_tb)
    tf.margin_bottom = Inches(margin_tb)
    return tb, tf


def _add_picture_fit(
    slide,
    img_path: Path,
    left: float,
    top: float,
    max_w: float,
    max_h: float,
    *,
    align_h: str = "center",
    align_v: str = "center",
):
    """Insert an image strictly preserving its exact natural aspect ratio inside (max_w, max_h)."""
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = iw / max(ih, 1)
    if max_w / max(max_h, 1e-6) > ratio:
        h = max_h
        w = h * ratio
    else:
        w = max_w
        h = w / ratio

    if align_h == "center":
        x = left + (max_w - w) / 2.0
    elif align_h == "right":
        x = left + (max_w - w)
    else:
        x = left

    if align_v == "center":
        y = top + (max_h - h) / 2.0
    elif align_v == "bottom":
        y = top + (max_h - h)
    else:
        y = top

    return slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))


def _add_brand_by_height(slide, asset: BrandAsset, left: float, top: float, height: float) -> tuple[Any, float]:
    """Insert a verified brand raster strictly locking its manifest aspect ratio."""
    ratio = asset.aspect_ratio or 1.0
    width = height * ratio
    pic = slide.shapes.add_picture(str(asset.path), Inches(left), Inches(top), width=Inches(width), height=Inches(height))
    return pic, width


def _bake_faded_campus_bg(src_path: Path, out_path: Path, *, opacity: float = 0.15) -> Path:
    """Pre-bake grayscale faded campus photo over pure white for identical WPS/PowerPoint rendering."""
    im = Image.open(src_path).convert("L").resize((1920, 1080), Image.Resampling.LANCZOS)
    gray_rgb = Image.merge("RGB", (im, im, im))
    white = Image.new("RGB", (1920, 1080), (255, 255, 255))
    blended = Image.blend(white, gray_rgb, opacity)
    blended.save(out_path, format="PNG")
    return out_path


def _bake_seminar_gate_corner(src_path: Path, out_path: Path, *, opacity: float = 0.11) -> Path:
    """Pre-bake subtle grayscale campus gate for bottom-right of seminar white cover."""
    im = Image.open(src_path).convert("L")
    tw = 1100
    th = int(round(tw * im.height / im.width))
    im = im.resize((tw, th), Image.Resampling.LANCZOS)
    gray_rgb = Image.merge("RGB", (im, im, im))
    white = Image.new("RGB", (tw, th), (255, 255, 255))
    blended = Image.blend(white, gray_rgb, opacity)
    blended.save(out_path, format="PNG")
    return out_path


def _bake_diagonal_toc_panel(monument_path: Path, out_path: Path) -> Path:
    """Pre-bake diagonal-cut official JLU Blue (#144399) TOC panel with subtle monument texture."""
    w, h = 920, 1080
    base_rgb = hex_to_rgb_tuple(JLU_BLUE)
    blue_img = Image.new("RGB", (w, h), base_rgb)

    mon = Image.open(monument_path).convert("L")
    # Center-crop monument to match aspect ratio
    target_r = w / h
    src_r = mon.width / mon.height
    if src_r > target_r:
        nw = int(mon.height * target_r)
        x0 = (mon.width - nw) // 2
        mon = mon.crop((x0, 0, x0 + nw, mon.height))
    else:
        nh = int(mon.width / target_r)
        y0 = (mon.height - nh) // 2
        mon = mon.crop((0, y0, mon.width, y0 + nh))
    mon = mon.resize((w, h), Image.Resampling.LANCZOS)
    mon_rgb = Image.merge("RGB", (mon, mon, mon))
    panel = Image.blend(blue_img, mon_rgb, 0.14)

    # Diagonal alpha mask: top-right 100%, bottom-right 80%
    mask = Image.new("L", (w, h), 0)
    draw = ImageDraw.Draw(mask)
    draw.polygon([(0, 0), (w, 0), (int(w * 0.80), h), (0, h)], fill=255)
    rgba = panel.convert("RGBA")
    rgba.putalpha(mask)
    rgba.save(out_path, format="PNG")
    return out_path


def _bake_seminar_toc_panel(emblem_white_path: Path, out_path: Path) -> Path:
    """Pre-bake straight JLU Blue left panel with subtle bottom-right white emblem watermark."""
    w, h = 660, 1080
    panel = Image.new("RGBA", (w, h), (*hex_to_rgb_tuple(JLU_BLUE), 255))
    emb = Image.open(emblem_white_path).convert("RGBA").resize((420, 420), Image.Resampling.LANCZOS)
    r, g, b, a = emb.split()
    a = a.point(lambda v: int(v * 0.12))
    emb_faint = Image.merge("RGBA", (r, g, b, a))
    panel.alpha_composite(emb_faint, (w - 310, h - 320))
    panel.convert("RGB").save(out_path, format="PNG")
    return out_path


class DeckBuilder:
    """Compiles a validated DeckSpec into an editable 16:9 JLU Blue-White PPTX."""

    def __init__(
        self,
        brand_registry: BrandRegistry | None = None,
        *,
        origin_runner: Callable[..., OriginBatchArtifacts] | None = None,
        allow_origin: bool | None = None,
    ) -> None:
        self.brand = brand_registry or BrandRegistry()
        errors = self.brand.verify_all()
        if errors:
            raise RuntimeError("Official JLU brand asset integrity check failed:\n" + "\n".join(errors))
        self._custom_origin_runner = origin_runner
        self._allow_origin = allow_origin
        self.last_origin_artifacts: OriginBatchArtifacts | None = None
        self.used_origin_fallback: bool = False
        self._origin_available_for_build: bool = True
        self._origin_png_map: dict[tuple[int, str], Path] = {}

    def _resolve_origin_available(self) -> bool:
        if self._allow_origin is False:
            return False
        if self._allow_origin is True:
            return True
        if self._custom_origin_runner is not None:
            return True
        return is_origin_available()

    @staticmethod
    def _default_origin_figsize(slide_spec: SlideSpec, chart) -> tuple[float, float]:
        if chart.figsize and len(chart.figsize) == 2:
            return (float(chart.figsize[0]), float(chart.figsize[1]))
        if slide_spec.layout == "dual_figure":
            return (6.0, 4.1)
        if slide_spec.layout == "figure_table" and chart.kind.lower() == "bar":
            return (6.4, 4.6)
        if slide_spec.layout == "theory_result":
            return (6.4, 4.4)
        return (6.8, 4.4)

    def _collect_origin_jobs(self, spec: DeckSpec, *, origin_available: bool = True) -> list[OriginChartJob]:
        jobs: list[OriginChartJob] = []
        for idx, slide_spec in enumerate(spec.slides, 1):
            for slot, ch, caption in (
                ("primary", slide_spec.chart, slide_spec.figure_caption),
                ("right", slide_spec.chart_right, slide_spec.figure_caption_right),
            ):
                if ch is not None and should_use_origin_chart(ch, origin_available=origin_available):
                    suffix = "_right" if slot == "right" else ""
                    jobs.append(
                        OriginChartJob(
                            key=f"slide_{idx:02d}{suffix}",
                            slide_no=idx,
                            slot=slot,
                            spec=ch,
                            figsize_in=self._default_origin_figsize(slide_spec, ch),
                            caption=caption,
                        )
                    )
        return jobs

    def build(
        self,
        spec: DeckSpec,
        output_pptx: str | Path,
        *,
        work_dir: Path | None = None,
        origin_out_dir: str | Path | None = None,
        origin_stem: str | None = None,
    ) -> Path:
        out_path = Path(output_pptx).resolve()
        out_path.parent.mkdir(parents=True, exist_ok=True)
        self.last_origin_artifacts = None
        self.used_origin_fallback = False
        self._origin_png_map = {}

        prs, layout_map = build_theme_presentation(spec, self.brand)

        tmp_ctx = tempfile.TemporaryDirectory(prefix="jlu_ppt_build_") if work_dir is None else None
        asset_work = Path(tmp_ctx.name) if tmp_ctx is not None else Path(work_dir)
        asset_work.mkdir(parents=True, exist_ok=True)

        origin_ok = self._resolve_origin_available()
        self._origin_available_for_build = origin_ok

        try:
            has_auto_charts = any(
                ch is not None and ch.render_mode.lower() == "auto"
                for sl in spec.slides
                for ch in (sl.chart, sl.chart_right)
            )
            self.used_origin_fallback = bool(has_auto_charts and not origin_ok)
            origin_jobs = self._collect_origin_jobs(spec, origin_available=origin_ok)
            if origin_jobs:
                if not origin_ok:
                    explicit_keys = ", ".join(j.key for j in origin_jobs)
                    raise OriginRenderError(
                        f"图表 {explicit_keys} 显式指定了 render_mode='origin'，但当前环境未检测到 OriginPro 或已启用 --no-origin；请安装 Origin 或改为 render_mode='auto' 以启用无 Origin 第二通道"
                    )
                origin_dir = Path(origin_out_dir).resolve() if origin_out_dir is not None else out_path.parent
                stem = origin_stem or out_path.stem
                runner = self._custom_origin_runner or render_deck_charts_in_origin
                artifacts = runner(
                    origin_jobs,
                    origin_dir / f"{stem}_origin.opju",
                    origin_dir / f"{stem}_origin_figures",
                    origin_dir / f"{stem}_origin_manifest.json",
                )
                self.last_origin_artifacts = artifacts
                self._origin_png_map = {
                    (res.slide_no, res.slot): res.png_path for res in artifacts.charts.values()
                }

            baked = self._prepare_baked_backdrops(spec, asset_work)
            total_slides = len(spec.slides)

            for idx, slide_spec in enumerate(spec.slides, 1):
                if slide_spec.layout in ("cover", "toc", "closing"):
                    slide_layout = layout_map[slide_spec.layout]
                elif slide_spec.section_index is not None and f"body_sec_{slide_spec.section_index}" in layout_map:
                    slide_layout = layout_map[f"body_sec_{slide_spec.section_index}"]
                else:
                    slide_layout = layout_map["body_default"]
                slide = prs.slides.add_slide(slide_layout)
                self._render_slide(slide, spec, slide_spec, idx, total_slides, baked, asset_work)
                if slide_spec.speaker_notes.strip():
                    notes_tf = slide.notes_slide.notes_text_frame
                    notes_tf.text = strip_emphasis_markup(slide_spec.speaker_notes.strip())

            # Stamp the resolved chart channel into standard OOXML core properties so standalone QA
            # knows this PPTX's exact build provenance across hosts and same-directory rebuilds.
            channel_val = "origin" if self.last_origin_artifacts is not None else ("fallback" if self.used_origin_fallback else "none")
            existing_kw = [
                tok for tok in (prs.core_properties.keywords or "").split() if not tok.startswith(CHART_CHANNEL_TAG_PREFIX)
            ]
            existing_kw.append(f"{CHART_CHANNEL_TAG_PREFIX}{channel_val}")
            prs.core_properties.keywords = " ".join(existing_kw)

            prs.save(str(out_path))
        finally:
            self._origin_png_map = {}
            self._origin_available_for_build = True
            if tmp_ctx is not None:
                tmp_ctx.cleanup()

        return out_path

    def _prepare_baked_backdrops(self, spec: DeckSpec, work_dir: Path) -> dict[str, Path]:
        out: dict[str, Path] = {}
        if spec.meta.theme == "academic":
            return out
        if spec.meta.show_campus_bg:
            gate = self.brand.get("campus_gate").path
            out["defense_cover_bg"] = _bake_faded_campus_bg(gate, work_dir / "defense_cover_bg.png", opacity=0.16)
            out["seminar_gate_corner"] = _bake_seminar_gate_corner(gate, work_dir / "seminar_gate_corner.png", opacity=0.11)
        out["defense_toc_panel"] = _bake_diagonal_toc_panel(
            self.brand.get("campus_monument").path,
            work_dir / "defense_toc_panel.png",
        )
        out["seminar_toc_panel"] = _bake_seminar_toc_panel(
            self.brand.get("emblem_white").path,
            work_dir / "seminar_toc_panel.png",
        )
        return out

    def _place_visual_slot(
        self,
        slide,
        spec: DeckSpec,
        slide_spec: SlideSpec,
        page_no: int,
        left: float,
        top: float,
        width: float,
        height: float,
        work_dir: Path,
        *,
        slot: str = "primary",
    ) -> bool:
        """Render a visual slot using native editable PPTX charts/shapes when supported, else 300 DPI image."""
        if slot == "right":
            chart, diagram, fig_path = (
                slide_spec.chart_right,
                slide_spec.diagram_right,
                slide_spec.figure_path_right,
            )
            suffix = "_right"
        else:
            chart, diagram, fig_path = (
                slide_spec.chart,
                slide_spec.diagram,
                slide_spec.figure_path,
            )
            suffix = ""

        if chart is not None:
            origin_png = self._origin_png_map.get((page_no, slot))
            if origin_png is not None:
                _add_picture_fit(slide, origin_png, left, top, width, height)
            elif should_use_native_chart(chart, origin_available=self._origin_available_for_build):
                add_native_chart(slide, chart, left, top, width, height)
            else:
                render_spec = chart
                if chart.figsize is None and (width < 6.4 or height < 4.1):
                    render_spec = replace(chart, figsize=[max(5.2, min(6.8, width)), max(3.2, min(4.4, height))])
                img = render_chart(render_spec, work_dir / f"chart_slide_{page_no:02d}{suffix}.png")
                _add_picture_fit(slide, img, left, top, width, height)
            return True

        if diagram is not None:
            if should_use_native_diagram(diagram):
                add_native_diagram(slide, diagram, left, top, width, height)
            else:
                render_spec = diagram
                if diagram.figsize is None and diagram.kind.lower() == "function_intuition" and (width < 6.4 or height < 4.1):
                    render_spec = replace(diagram, figsize=[max(5.2, min(6.8, width)), max(3.2, min(4.4, height))])
                img = render_diagram(render_spec, work_dir / f"diagram_slide_{page_no:02d}{suffix}.png")
                _add_picture_fit(slide, img, left, top, width, height)
            return True

        if fig_path:
            fp = Path(fig_path)
            if not fp.is_absolute() and spec.source_path is not None:
                fp = (spec.source_path.parent / fp).resolve()
            if not fp.is_file():
                raise FileNotFoundError(f"Figure asset not found for slide {slide_spec.id}: {fp}")
            pic = _add_picture_fit(slide, fp, left, top, width, height)
            if slot == "primary" and slide_spec.inset_zoom is not None:
                pic_box = (
                    pic.left / 914400.0,
                    pic.top / 914400.0,
                    pic.width / 914400.0,
                    pic.height / 914400.0,
                )
                add_inset_zoom_overlay(slide, fp, pic_box, slide_spec.inset_zoom, work_dir, tag=f"s{page_no:02d}")
            return True

        return False

    def _resolve_visual_asset(
        self,
        spec: DeckSpec,
        slide_spec: SlideSpec,
        page_no: int,
        work_dir: Path,
        *,
        slot: str = "primary",
    ) -> Path | None:
        if slot == "right":
            chart, diagram, fig_path = (
                slide_spec.chart_right,
                slide_spec.diagram_right,
                slide_spec.figure_path_right,
            )
            suffix = "_right"
        else:
            chart, diagram, fig_path = (
                slide_spec.chart,
                slide_spec.diagram,
                slide_spec.figure_path,
            )
            suffix = ""

        if chart is not None:
            return render_chart(chart, work_dir / f"chart_slide_{page_no:02d}{suffix}.png")
        if diagram is not None:
            return render_diagram(diagram, work_dir / f"diagram_slide_{page_no:02d}{suffix}.png")
        if fig_path:
            fp = Path(fig_path)
            if not fp.is_absolute() and spec.source_path is not None:
                fp = (spec.source_path.parent / fp).resolve()
            if not fp.is_file():
                raise FileNotFoundError(f"Figure asset not found for slide {slide_spec.id}: {fp}")
            return fp
        return None

    def _render_slide(
        self,
        slide,
        spec: DeckSpec,
        s: SlideSpec,
        page_no: int,
        total_pages: int,
        baked: dict[str, Path],
        work_dir: Path,
    ) -> None:
        layout = s.layout
        if layout == "cover":
            self._build_cover(slide, spec, s, baked)
            return
        if layout == "toc":
            self._build_toc(slide, spec, s, baked)
            return
        if layout == "closing":
            self._build_closing(slide, spec, s, baked)
            return

        # All body slides inherit static chrome from their per-chapter SlideLayout; only render dynamic title
        self._add_body_chrome(slide, spec, s, page_no, total_pages)
        chrome = CHROME_LAYOUT[spec.meta.theme]
        left = chrome["margin_x"]
        right = SLIDE_WIDTH_IN - chrome["margin_x"]
        top = chrome["content_top"]
        bottom = chrome["content_bottom"]
        w = right - left
        h = bottom - top

        # s.message is narrative metadata for scripts and key_claim (never painted as an extra body top banner)

        if layout == "framework":
            self._build_framework(slide, spec, s, page_no, left, top, w, h, work_dir)
        elif layout == "theory_result":
            self._build_theory_result(slide, spec, s, page_no, left, top, w, h, work_dir)
        elif layout == "prose_table":
            self._build_prose_table(slide, spec, s, left, top, w, h)
        elif layout == "prose_figure":
            self._build_prose_figure(slide, spec, s, page_no, left, top, w, h, work_dir)
        elif layout == "figure_table":
            self._build_figure_table(slide, spec, s, page_no, left, top, w, h, work_dir)
        elif layout == "top_bottom":
            self._build_top_bottom(slide, spec, s, page_no, left, top, w, h, work_dir)
        elif layout == "hero_figure":
            self._build_hero_figure(slide, spec, s, page_no, left, top, w, h, work_dir)
        elif layout == "dual_figure":
            self._build_dual_figure(slide, spec, s, page_no, left, top, w, h, work_dir)
        elif layout == "metrics_grid":
            self._build_metrics_grid(slide, spec, s, left, top, w, h)
        elif layout == "zones_analysis":
            self._build_zones_analysis(slide, spec, s, page_no, left, top, w, h, work_dir)
        elif layout == "key_claim":
            self._build_key_claim(slide, spec, s, left, top, w, h)
        elif layout == "lit_matrix":
            self._build_lit_matrix(slide, spec, s, left, top, w, h)
        elif layout == "timeline":
            self._build_timeline(slide, spec, s, left, top, w, h)
        elif layout == "gantt":
            self._build_gantt(slide, spec, s, left, top, w, h)
        elif layout == "achievements":
            self._build_achievements(slide, spec, s, left, top, w, h)
        else:
            raise ValueError(f"Unhandled slide layout: {layout!r}")

    # ------------------------------------------------------------------
    # Cover & Closing
    # ------------------------------------------------------------------
    def _build_cover(self, slide, spec: DeckSpec, s: SlideSpec, baked: dict[str, Path]) -> None:
        theme = spec.meta.theme
        if theme == "defense":
            if "defense_cover_bg" in baked:
                bg_pic = slide.shapes.add_picture(
                    str(baked["defense_cover_bg"]),
                    Inches(0),
                    Inches(0),
                    width=Inches(SLIDE_WIDTH_IN),
                    height=Inches(SLIDE_HEIGHT_IN),
                )
                bg_pic.name = "bg_defense_cover"
            # Top-left official transparent JLU emblem + Guo Moruo wordmark + College emblem
            _, em_w = _add_brand_by_height(slide, self.brand.get("emblem_blue"), 0.50, 0.34, 0.72)
            wm_x = 0.50 + em_w + 0.14
            _, wm_w = _add_brand_by_height(slide, self.brand.get("wordmark_black"), wm_x, 0.34, 0.46)
            _, en_tf = _add_textbox(slide, wm_x, 0.80, wm_w, 0.24, margin_lr=0.0, margin_tb=0.0)
            add_rich_paragraph(
                en_tf,
                "JILIN UNIVERSITY",
                font_size_pt=9.0,
                color_hex=INK_BLACK,
                latin_font=FONT_BODY_EN,
                bold=True,
                align="center",
                line_spacing=1.0,
                space_after_pt=0.0,
                first_paragraph=True,
            )
            if spec.meta.show_college_brand:
                sep_x = wm_x + wm_w + 0.18
                _add_rect(slide, sep_x, 0.42, 0.018, 0.56, fill_hex="#94A3B8")
                _add_brand_by_height(slide, self.brand.get("college_emblem"), sep_x + 0.16, 0.35, 0.70)

            # Central translucent-feel official JLU Blue title band
            _add_rect(slide, 0.50, 1.88, SLIDE_WIDTH_IN - 1.00, 2.15, fill_hex=JLU_BLUE)
            _add_rect(slide, 0.50, 1.88, SLIDE_WIDTH_IN - 1.00, 0.055, fill_hex=JLU_DEEP_BLUE)
            _add_rect(slide, 0.50, 3.975, SLIDE_WIDTH_IN - 1.00, 0.055, fill_hex=JLU_DEEP_BLUE)

            _, t_tf = _add_textbox(
                slide,
                0.85,
                2.04,
                SLIDE_WIDTH_IN - 1.70,
                1.84,
                anchor=MSO_ANCHOR.MIDDLE,
                name="slide_title",
            )
            title_sz = 30.0 if len(spec.meta.title) <= 22 else 26.0
            add_rich_paragraph(
                t_tf,
                spec.meta.title,
                font_size_pt=title_sz,
                color_hex=BG_WHITE,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="center",
                line_spacing=1.25,
                space_after_pt=10.0,
                first_paragraph=True,
            )
            if spec.meta.subtitle_en:
                add_rich_paragraph(
                    t_tf,
                    spec.meta.subtitle_en,
                    font_size_pt=15.0,
                    color_hex="#E2ECF9",
                    latin_font=FONT_BODY_EN,
                    align="center",
                    line_spacing=1.22,
                    space_after_pt=0.0,
                )

            # Presenter / Advisor / Date row
            meta_parts = [f"汇报人：{spec.meta.presenter}"]
            if spec.meta.advisor:
                meta_parts.append(f"指导教师：{spec.meta.advisor}")
            if spec.meta.date:
                meta_parts.append(f"日期：{spec.meta.date}")
            _, m_tf = _add_textbox(slide, 0.80, 4.46, SLIDE_WIDTH_IN - 1.60, 0.56, anchor=MSO_ANCHOR.MIDDLE)
            add_rich_paragraph(
                m_tf,
                "        ".join(meta_parts),
                font_size_pt=16.5,
                color_hex=INK_BLACK,
                bold=True,
                align="center",
                space_after_pt=0.0,
                first_paragraph=True,
            )

            # Bottom Motto Row + crisp blue underline
            _add_rect(slide, 0.50, 6.24, 0.34, 0.34, fill_hex=JLU_BLUE)
            _add_brand_by_height(slide, self.brand.get("motto_left"), 0.96, 6.18, 0.46)
            m_right = self.brand.get("motto_right")
            mr_w = 0.46 * (m_right.aspect_ratio or 3.9)
            _add_brand_by_height(slide, m_right, SLIDE_WIDTH_IN - 0.50 - 0.34 - 0.12 - mr_w, 6.18, 0.46)
            _add_rect(slide, SLIDE_WIDTH_IN - 0.50 - 0.34, 6.24, 0.34, 0.34, fill_hex=JLU_BLUE)
            _add_rect(slide, 0.50, 6.92, SLIDE_WIDTH_IN - 1.00, 0.065, fill_hex=JLU_BLUE)
        elif theme == "academic":
            # Neutral Blue-White Academic Cover (zero university-specific logos)
            if spec.meta.event_label:
                badge = _add_rect(slide, 0.56, 0.48, 2.80, 0.40, fill_hex=JLU_SOFT_BLUE)
                badge.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                add_rich_paragraph(
                    badge.text_frame,
                    spec.meta.event_label,
                    font_size_pt=12.0,
                    color_hex=JLU_BLUE,
                    bold=True,
                    align="center",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )
            _add_rect(slide, 0.56, 1.12, SLIDE_WIDTH_IN - 1.12, 0.025, fill_hex=JLU_BLUE)
            _add_rect(slide, 0.56, 2.18, 0.09, 2.55, fill_hex=JLU_BLUE)
            _, t_tf = _add_textbox(slide, 0.86, 2.10, 11.40, 2.75, anchor=MSO_ANCHOR.MIDDLE, name="slide_title")
            title_sz = 29.0 if len(spec.meta.title) <= 22 else 25.5
            add_rich_paragraph(
                t_tf,
                spec.meta.title,
                font_size_pt=title_sz,
                color_hex=JLU_NAVY,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="left",
                line_spacing=1.28,
                space_after_pt=10.0,
                first_paragraph=True,
            )
            if spec.meta.subtitle_en:
                add_rich_paragraph(
                    t_tf,
                    spec.meta.subtitle_en,
                    font_size_pt=14.0,
                    color_hex=INK_MUTED,
                    latin_font=FONT_BODY_EN,
                    align="left",
                    line_spacing=1.25,
                    space_after_pt=14.0,
                )
            info_parts = [f"汇报人：{spec.meta.presenter}"]
            if spec.meta.advisor:
                info_parts.append(f"指导教师：{spec.meta.advisor}")
            if spec.meta.date:
                info_parts.append(spec.meta.date)
            add_rich_paragraph(
                t_tf,
                "      ".join(info_parts),
                font_size_pt=14.5,
                color_hex="#334155",
                bold=True,
                align="left",
                space_after_pt=0.0,
            )
            _add_rect(slide, 0.56, 6.66, SLIDE_WIDTH_IN - 1.12, 0.018, fill_hex=BORDER_GRAY)
        else:
            # Seminar Cover (Direction 2: Clean white canvas + subtle Nanling gate bottom-right)
            if "seminar_gate_corner" in baked:
                bg_gate = _add_picture_fit(slide, baked["seminar_gate_corner"], 5.80, 2.75, 7.53, 4.25, align_h="right", align_v="bottom")
                bg_gate.name = "bg_seminar_gate"

            # Top brand bar
            _, em_w = _add_brand_by_height(slide, self.brand.get("emblem_blue"), 0.56, 0.38, 0.62)
            wm_x = 0.56 + em_w + 0.14
            _, wm_w = _add_brand_by_height(slide, self.brand.get("wordmark_blue"), wm_x, 0.44, 0.46)
            if spec.meta.show_college_brand:
                sep_x = wm_x + wm_w + 0.20
                _add_rect(slide, sep_x, 0.46, 0.018, 0.44, fill_hex="#CBD5E1")
                _, ce_w = _add_brand_by_height(slide, self.brand.get("college_emblem"), sep_x + 0.16, 0.41, 0.56)
                _add_brand_by_height(slide, self.brand.get("college_wordmark"), sep_x + 0.16 + ce_w + 0.10, 0.51, 0.36)

            # Event label badge top-right
            if spec.meta.event_label:
                badge = _add_rect(slide, 10.45, 0.48, 2.32, 0.42, fill_hex=JLU_SOFT_BLUE)
                badge_tf = badge.text_frame
                badge_tf.vertical_anchor = MSO_ANCHOR.MIDDLE
                add_rich_paragraph(
                    badge_tf,
                    spec.meta.event_label,
                    font_size_pt=12.5,
                    color_hex=JLU_BLUE,
                    bold=True,
                    align="center",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )

            _add_rect(slide, 0.56, 1.18, SLIDE_WIDTH_IN - 1.12, 0.02, fill_hex=BORDER_GRAY)

            # Main title anchored by clean JLU blue left bar
            _add_rect(slide, 0.56, 2.18, 0.09, 2.55, fill_hex=JLU_BLUE)
            _, t_tf = _add_textbox(slide, 0.86, 2.10, 11.40, 2.75, anchor=MSO_ANCHOR.MIDDLE, name="slide_title")
            title_sz = 29.0 if len(spec.meta.title) <= 22 else 25.5
            add_rich_paragraph(
                t_tf,
                spec.meta.title,
                font_size_pt=title_sz,
                color_hex=JLU_NAVY,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="left",
                line_spacing=1.28,
                space_after_pt=10.0,
                first_paragraph=True,
            )
            if spec.meta.subtitle_en:
                add_rich_paragraph(
                    t_tf,
                    spec.meta.subtitle_en,
                    font_size_pt=14.0,
                    color_hex=INK_MUTED,
                    latin_font=FONT_BODY_EN,
                    align="left",
                    line_spacing=1.25,
                    space_after_pt=14.0,
                )
            info_parts = [f"汇报人：{spec.meta.presenter}"]
            if spec.meta.advisor:
                info_parts.append(f"指导教师：{spec.meta.advisor}")
            add_rich_paragraph(
                t_tf,
                "      ".join(info_parts),
                font_size_pt=14.5,
                color_hex="#334155",
                bold=True,
                align="left",
                space_after_pt=0.0,
            )

            # Bottom subtle rule + mottos + date
            _add_rect(slide, 0.56, 6.56, SLIDE_WIDTH_IN - 1.12, 0.018, fill_hex=BORDER_GRAY)
            _, ml_w = _add_brand_by_height(slide, self.brand.get("motto_left"), 0.56, 6.74, 0.36)
            _add_brand_by_height(slide, self.brand.get("motto_right"), 0.56 + ml_w + 0.26, 6.74, 0.36)
            if spec.meta.date:
                _, dt_tf = _add_textbox(slide, 9.50, 6.72, 3.27, 0.40, anchor=MSO_ANCHOR.MIDDLE)
                add_rich_paragraph(
                    dt_tf,
                    spec.meta.date,
                    font_size_pt=12.5,
                    color_hex=INK_MUTED,
                    align="right",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )

    def _build_closing(self, slide, spec: DeckSpec, s: SlideSpec, baked: dict[str, Path]) -> None:
        if spec.meta.theme == "defense":
            if "defense_cover_bg" in baked:
                bg_pic = slide.shapes.add_picture(
                    str(baked["defense_cover_bg"]),
                    Inches(0),
                    Inches(0),
                    width=Inches(SLIDE_WIDTH_IN),
                    height=Inches(SLIDE_HEIGHT_IN),
                )
                bg_pic.name = "bg_defense_cover"
            _, em_w = _add_brand_by_height(slide, self.brand.get("emblem_blue"), 0.50, 0.34, 0.72)
            wm_x = 0.50 + em_w + 0.14
            _, wm_w = _add_brand_by_height(slide, self.brand.get("wordmark_black"), wm_x, 0.34, 0.46)
            _, en_tf = _add_textbox(slide, wm_x, 0.80, wm_w, 0.24, margin_lr=0.0, margin_tb=0.0)
            add_rich_paragraph(
                en_tf,
                "JILIN UNIVERSITY",
                font_size_pt=9.0,
                color_hex=INK_BLACK,
                bold=True,
                align="center",
                space_after_pt=0.0,
                first_paragraph=True,
            )
            if spec.meta.show_college_brand:
                sep_x = wm_x + wm_w + 0.18
                _add_rect(slide, sep_x, 0.42, 0.018, 0.56, fill_hex="#94A3B8")
                _add_brand_by_height(slide, self.brand.get("college_emblem"), sep_x + 0.16, 0.35, 0.70)

            _add_rect(slide, 0.50, 2.28, SLIDE_WIDTH_IN - 1.00, 2.15, fill_hex=JLU_BLUE)
            _add_rect(slide, 0.50, 2.28, SLIDE_WIDTH_IN - 1.00, 0.055, fill_hex=JLU_DEEP_BLUE)
            _add_rect(slide, 0.50, 4.375, SLIDE_WIDTH_IN - 1.00, 0.055, fill_hex=JLU_DEEP_BLUE)

            _, c_tf = _add_textbox(slide, 0.85, 2.42, SLIDE_WIDTH_IN - 1.70, 1.88, anchor=MSO_ANCHOR.MIDDLE, name="slide_title")
            add_rich_paragraph(
                c_tf,
                s.closing_zh,
                font_size_pt=36.0,
                color_hex=BG_WHITE,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="center",
                space_after_pt=12.0,
                first_paragraph=True,
            )
            add_rich_paragraph(
                c_tf,
                s.closing_en,
                font_size_pt=20.0,
                color_hex="#E2ECF9",
                latin_font=FONT_BODY_EN,
                bold=True,
                align="center",
                space_after_pt=0.0,
            )

            _add_rect(slide, 0.50, 6.24, 0.34, 0.34, fill_hex=JLU_BLUE)
            _add_brand_by_height(slide, self.brand.get("motto_left"), 0.96, 6.18, 0.46)
            m_right = self.brand.get("motto_right")
            mr_w = 0.46 * (m_right.aspect_ratio or 3.9)
            _add_brand_by_height(slide, m_right, SLIDE_WIDTH_IN - 0.50 - 0.34 - 0.12 - mr_w, 6.18, 0.46)
            _add_rect(slide, SLIDE_WIDTH_IN - 0.50 - 0.34, 6.24, 0.34, 0.34, fill_hex=JLU_BLUE)
            _add_rect(slide, 0.50, 6.92, SLIDE_WIDTH_IN - 1.00, 0.065, fill_hex=JLU_BLUE)
        elif spec.meta.theme == "academic":
            _add_rect(slide, 0.56, 0.86, SLIDE_WIDTH_IN - 1.12, 0.025, fill_hex=JLU_BLUE)
            _, c_tf = _add_textbox(slide, 1.0, 2.40, SLIDE_WIDTH_IN - 2.0, 2.20, anchor=MSO_ANCHOR.MIDDLE, name="slide_title")
            add_rich_paragraph(
                c_tf,
                s.closing_zh,
                font_size_pt=36.0,
                color_hex=JLU_NAVY,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="center",
                space_after_pt=12.0,
                first_paragraph=True,
            )
            add_rich_paragraph(
                c_tf,
                s.closing_en,
                font_size_pt=18.0,
                color_hex=INK_MUTED,
                latin_font=FONT_BODY_EN,
                align="center",
                space_after_pt=0.0,
            )
            _add_rect(slide, 5.66, 4.78, 2.00, 0.04, fill_hex=JLU_BLUE)
            _add_rect(slide, 0.56, 6.66, SLIDE_WIDTH_IN - 1.12, 0.018, fill_hex=BORDER_GRAY)
        else:
            if "seminar_gate_corner" in baked:
                bg_gate = _add_picture_fit(slide, baked["seminar_gate_corner"], 5.80, 2.75, 7.53, 4.25, align_h="right", align_v="bottom")
                bg_gate.name = "bg_seminar_gate"
            _, em_w = _add_brand_by_height(slide, self.brand.get("emblem_blue"), 0.56, 0.38, 0.62)
            _add_brand_by_height(slide, self.brand.get("wordmark_blue"), 0.56 + em_w + 0.14, 0.44, 0.46)
            _add_rect(slide, 0.56, 1.18, SLIDE_WIDTH_IN - 1.12, 0.02, fill_hex=BORDER_GRAY)

            _, c_tf = _add_textbox(slide, 1.0, 2.40, SLIDE_WIDTH_IN - 2.0, 2.20, anchor=MSO_ANCHOR.MIDDLE, name="slide_title")
            add_rich_paragraph(
                c_tf,
                s.closing_zh,
                font_size_pt=36.0,
                color_hex=JLU_NAVY,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="center",
                space_after_pt=12.0,
                first_paragraph=True,
            )
            add_rich_paragraph(
                c_tf,
                s.closing_en,
                font_size_pt=18.0,
                color_hex=INK_MUTED,
                latin_font=FONT_BODY_EN,
                align="center",
                space_after_pt=0.0,
            )
            _add_rect(slide, 5.66, 4.78, 2.00, 0.04, fill_hex=JLU_BLUE)
            _add_rect(slide, 0.56, 6.56, SLIDE_WIDTH_IN - 1.12, 0.018, fill_hex=BORDER_GRAY)
            _, ml_w = _add_brand_by_height(slide, self.brand.get("motto_left"), 0.56, 6.74, 0.36)
            _add_brand_by_height(slide, self.brand.get("motto_right"), 0.56 + ml_w + 0.26, 6.74, 0.36)

    # ------------------------------------------------------------------
    # Section TOC Transition
    # ------------------------------------------------------------------
    def _build_toc(self, slide, spec: DeckSpec, s: SlideSpec, baked: dict[str, Path]) -> None:
        active = s.section_index
        sections = spec.sections or ["研究框架", "核心方法", "实验结果", "总结展望"]
        is_chapter_divider = active is not None and 0 <= active < len(sections)
        active_name = sections[active] if is_chapter_divider else ""

        if spec.meta.theme == "defense":
            bg_toc = slide.shapes.add_picture(
                str(baked["defense_toc_panel"]),
                Inches(0),
                Inches(0),
                width=Inches(6.35),
                height=Inches(SLIDE_HEIGHT_IN),
            )
            bg_toc.name = "bg_defense_toc_panel"
            _, em_w = _add_brand_by_height(slide, self.brand.get("emblem_white"), 0.48, 0.36, 0.66)
            _add_brand_by_height(slide, self.brand.get("wordmark_white"), 0.48 + em_w + 0.14, 0.44, 0.46)

            if is_chapter_divider:
                active_len = len(strip_emphasis_markup(active_name))
                name_sz = 28.0 if active_len <= 10 else (24.0 if active_len <= 16 else 20.5)
                _, l_tf = _add_textbox(slide, 0.62, 1.95, 4.20, 3.85, anchor=MSO_ANCHOR.MIDDLE, name="slide_title")
                add_rich_paragraph(
                    l_tf,
                    f"PART {active + 1:02d}",
                    font_size_pt=14.0,
                    color_hex="#BFD7F6",
                    latin_font=FONT_BODY_EN,
                    bold=True,
                    align="left",
                    space_after_pt=2.0,
                    first_paragraph=True,
                )
                add_rich_paragraph(
                    l_tf,
                    f"{active + 1:02d}",
                    font_size_pt=50.0,
                    color_hex=BG_WHITE,
                    latin_font=FONT_BODY_EN,
                    bold=True,
                    align="left",
                    line_spacing=1.0,
                    space_after_pt=8.0,
                )
                add_rich_paragraph(
                    l_tf,
                    active_name,
                    font_size_pt=name_sz,
                    color_hex=BG_WHITE,
                    ea_font=FONT_TITLE_CN,
                    latin_font=FONT_TITLE_EN,
                    bold=True,
                    align="left",
                    line_spacing=1.2,
                    space_after_pt=10.0 if s.prose else 0.0,
                    red_color_hex=BG_WHITE,
                    blue_color_hex=BG_WHITE,
                )
                if s.prose:
                    add_rich_paragraph(
                        l_tf,
                        s.prose,
                        font_size_pt=13.0,
                        color_hex="#E2ECF9",
                        align="left",
                        line_spacing=1.42,
                        space_after_pt=0.0,
                        red_color_hex=BG_WHITE,
                        blue_color_hex=BG_WHITE,
                    )
            else:
                _, l_tf = _add_textbox(slide, 0.66, 2.75, 4.20, 2.20, anchor=MSO_ANCHOR.MIDDLE, name="slide_title")
                add_rich_paragraph(
                    l_tf,
                    "目录",
                    font_size_pt=40.0,
                    color_hex=BG_WHITE,
                    ea_font=FONT_TITLE_CN,
                    latin_font=FONT_TITLE_EN,
                    bold=True,
                    align="left",
                    space_after_pt=12.0,
                    first_paragraph=True,
                )
                add_rich_paragraph(
                    l_tf,
                    "Contents",
                    font_size_pt=24.0,
                    color_hex="#E2ECF9",
                    latin_font=FONT_BODY_EN,
                    bold=True,
                    align="left",
                    space_after_pt=0.0,
                )
                _add_rect(slide, 0.72, 3.84, 2.15, 0.045, fill_hex=BG_WHITE)

            # Right numbered section circles (chapter progress map, scaled cleanly for 1..8 chapters)
            n = len(sections)
            span = min(5.60, n * 1.16)
            step = span / max(n, 1)
            circ_d = min(0.72, step * 0.74)
            total_h = step * max(n - 1, 0) + circ_d
            start_y = (SLIDE_HEIGHT_IN - total_h) / 2.0
            circ_x = 6.75 + (0.72 - circ_d) / 2.0
            num_sz = 18.0 if circ_d >= 0.66 else (15.5 if circ_d >= 0.58 else 13.5)
            title_on_sz = 21.0 if n <= 5 else (18.0 if n == 6 else 16.0)
            title_off_sz = 19.0 if n <= 5 else (16.5 if n == 6 else 14.5)
            text_h = max(0.38, circ_d - 0.10)
            text_pad_y = max(0.02, (circ_d - text_h) / 2.0 - 0.02)
            for idx, sec_name in enumerate(sections):
                y = start_y + idx * step
                is_on = active is None or idx == active
                is_past = is_chapter_divider and idx < active
                circle_fill = JLU_BLUE if is_on else ("#94A3B8" if is_past else "#CBD5E1")
                txt_col = INK_BLACK if is_on else ("#64748B" if is_past else "#94A3B8")
                line_col = JLU_BLUE if is_on else "#E2E8F0"

                circ = _add_rect(slide, circ_x, y, circ_d, circ_d, fill_hex=circle_fill, shape_type=MSO_SHAPE.OVAL)
                ctf = circ.text_frame
                ctf.vertical_anchor = MSO_ANCHOR.MIDDLE
                add_rich_paragraph(
                    ctf,
                    f"{idx + 1:02d}",
                    font_size_pt=num_sz,
                    color_hex=BG_WHITE,
                    latin_font=FONT_BODY_EN,
                    bold=True,
                    align="center",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )
                _, st_tf = _add_textbox(slide, 7.72, y + text_pad_y, 4.80, text_h, anchor=MSO_ANCHOR.MIDDLE)
                add_rich_paragraph(
                    st_tf,
                    sec_name,
                    font_size_pt=title_on_sz if is_on else title_off_sz,
                    color_hex=txt_col,
                    ea_font=FONT_TITLE_CN if is_on else FONT_BODY_CN,
                    latin_font=FONT_TITLE_EN,
                    bold=is_on,
                    align="left",
                    space_after_pt=0.0,
                    first_paragraph=True,
                    red_color_hex=None if is_on else txt_col,
                    blue_color_hex=None if is_on else txt_col,
                )
                _add_rect(slide, 7.72, y + circ_d - 0.02, 4.80, 0.032 if is_on else 0.018, fill_hex=line_col)
        else:
            # Seminar / Academic TOC / Chapter Divider (clean straight split)
            if spec.meta.theme == "academic":
                bg_stoc = _add_rect(slide, 0.0, 0.0, 4.58, SLIDE_HEIGHT_IN, fill_hex=JLU_BLUE)
                bg_stoc.name = "bg_academic_toc_panel"
            else:
                bg_stoc = slide.shapes.add_picture(
                    str(baked["seminar_toc_panel"]),
                    Inches(0),
                    Inches(0),
                    width=Inches(4.58),
                    height=Inches(SLIDE_HEIGHT_IN),
                )
                bg_stoc.name = "bg_seminar_toc_panel"
                _, em_w = _add_brand_by_height(slide, self.brand.get("emblem_white"), 0.48, 0.42, 0.60)
                _add_brand_by_height(slide, self.brand.get("wordmark_white"), 0.48 + em_w + 0.12, 0.49, 0.42)

            if is_chapter_divider:
                active_len = len(strip_emphasis_markup(active_name))
                name_sz = 26.0 if active_len <= 8 else (22.0 if active_len <= 14 else 19.0)
                _, l_tf = _add_textbox(slide, 0.48, 2.05, 3.68, 3.85, anchor=MSO_ANCHOR.MIDDLE, name="slide_title")
                add_rich_paragraph(
                    l_tf,
                    f"PART {active + 1:02d}",
                    font_size_pt=13.5,
                    color_hex="#BFD7F6",
                    latin_font=FONT_BODY_EN,
                    bold=True,
                    align="left",
                    space_after_pt=2.0,
                    first_paragraph=True,
                )
                add_rich_paragraph(
                    l_tf,
                    f"{active + 1:02d}",
                    font_size_pt=52.0,
                    color_hex=BG_WHITE,
                    latin_font=FONT_BODY_EN,
                    bold=True,
                    align="left",
                    line_spacing=1.0,
                    space_after_pt=10.0,
                )
                add_rich_paragraph(
                    l_tf,
                    active_name,
                    font_size_pt=name_sz,
                    color_hex=BG_WHITE,
                    ea_font=FONT_TITLE_CN,
                    latin_font=FONT_TITLE_EN,
                    bold=True,
                    align="left",
                    line_spacing=1.22,
                    space_after_pt=12.0 if s.prose else 0.0,
                    red_color_hex=BG_WHITE,
                    blue_color_hex=BG_WHITE,
                )
                if s.prose:
                    add_rich_paragraph(
                        l_tf,
                        s.prose,
                        font_size_pt=12.5,
                        color_hex="#E2ECF9",
                        align="left",
                        line_spacing=1.45,
                        space_after_pt=0.0,
                        red_color_hex=BG_WHITE,
                        blue_color_hex=BG_WHITE,
                    )
            else:
                _, l_tf = _add_textbox(slide, 0.50, 4.70, 3.60, 1.80, anchor=MSO_ANCHOR.BOTTOM, name="slide_title")
                add_rich_paragraph(
                    l_tf,
                    "汇报目录",
                    font_size_pt=34.0,
                    color_hex=BG_WHITE,
                    ea_font=FONT_TITLE_CN,
                    latin_font=FONT_TITLE_EN,
                    bold=True,
                    align="left",
                    space_after_pt=6.0,
                    first_paragraph=True,
                )
                add_rich_paragraph(
                    l_tf,
                    "CONTENTS",
                    font_size_pt=15.0,
                    color_hex="#D6E4F7",
                    latin_font=FONT_BODY_EN,
                    bold=True,
                    align="left",
                    space_after_pt=0.0,
                )

            n = len(sections)
            span = min(5.70, n * 1.15)
            step = span / max(n, 1)
            row_h = min(0.78, step * 0.78)
            total_h = step * max(n - 1, 0) + row_h
            start_y = (SLIDE_HEIGHT_IN - total_h) / 2.0
            pad_y = min(0.08, row_h * 0.10)
            inner_h = max(0.38, row_h - 2.0 * pad_y)
            num_sz = 21.0 if n <= 5 else (18.0 if n == 6 else 16.0)
            title_on_sz = 20.0 if n <= 5 else (17.5 if n == 6 else 16.0)
            title_off_sz = 18.5 if n <= 5 else (16.5 if n == 6 else 14.5)
            for idx, sec_name in enumerate(sections):
                y = start_y + idx * step
                is_on = active is None or idx == active
                is_past = is_chapter_divider and idx < active
                if is_on:
                    _add_rect(slide, 5.42, y, 7.10, row_h, fill_hex="#F0F5FC")
                    _add_rect(slide, 5.42, y, 0.09, row_h, fill_hex=JLU_BLUE)
                else:
                    _add_rect(slide, 5.42, y, 0.07, row_h, fill_hex="#CBD5E1" if is_past else "#E2E8F0")

                txt_col = JLU_NAVY if is_on else ("#64748B" if is_past else "#94A3B8")
                _, n_tf = _add_textbox(slide, 5.70, y + pad_y, 0.85, inner_h, anchor=MSO_ANCHOR.MIDDLE)
                add_rich_paragraph(
                    n_tf,
                    f"{idx + 1:02d}",
                    font_size_pt=num_sz,
                    color_hex=JLU_BLUE if is_on else ("#64748B" if is_past else "#94A3B8"),
                    latin_font=FONT_BODY_EN,
                    bold=True,
                    align="left",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )
                _, t_tf = _add_textbox(slide, 6.60, y + pad_y, 5.80, inner_h, anchor=MSO_ANCHOR.MIDDLE)
                add_rich_paragraph(
                    t_tf,
                    sec_name,
                    font_size_pt=title_on_sz if is_on else title_off_sz,
                    color_hex=txt_col,
                    ea_font=FONT_TITLE_CN if is_on else FONT_BODY_CN,
                    latin_font=FONT_TITLE_EN,
                    bold=is_on,
                    align="left",
                    space_after_pt=0.0,
                    first_paragraph=True,
                    red_color_hex=None if is_on else txt_col,
                    blue_color_hex=None if is_on else txt_col,
                )

    # ------------------------------------------------------------------
    # Dynamic Body Header Title (static chrome is locked on SlideLayout!)
    # ------------------------------------------------------------------
    def _add_body_chrome(self, slide, spec: DeckSpec, s: SlideSpec, page_no: int, total_pages: int) -> None:
        theme = spec.meta.theme
        chrome = CHROME_LAYOUT[theme]
        mx = chrome["margin_x"]
        title_len = len(strip_emphasis_markup(s.title))

        if theme == "defense":
            em_w = 0.56 * (self.brand.get("emblem_blue").aspect_ratio or 1.0)
            wm_w = 0.36 * (self.brand.get("wordmark_black").aspect_ratio or 3.0)
            title_left = mx + em_w + 0.10 + wm_w + 0.35
            _, t_tf = _add_textbox(
                slide,
                title_left,
                0.15,
                SLIDE_WIDTH_IN - mx - title_left,
                0.66,
                anchor=MSO_ANCHOR.MIDDLE,
                name="slide_title",
            )
            if spec.meta.title_style == "conclusion":
                title_pt = 21.0 if title_len <= 20 else (18.5 if title_len <= 28 else 16.5)
            else:
                title_pt = 23.0 if title_len <= 18 else 20.0
            add_rich_paragraph(
                t_tf,
                s.title,
                font_size_pt=title_pt,
                color_hex=INK_BLACK,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="right",
                line_spacing=1.1,
                space_after_pt=0.0,
                first_paragraph=True,
            )
        else:
            if theme == "academic":
                title_left = mx + 3.15
            else:
                em_w = 0.52 * (self.brand.get("emblem_blue").aspect_ratio or 1.0)
                wm_w = 0.34 * (self.brand.get("wordmark_blue").aspect_ratio or 3.0)
                title_left = mx + em_w + 0.10 + wm_w + 0.35
            _, t_tf = _add_textbox(
                slide,
                title_left,
                0.14,
                SLIDE_WIDTH_IN - mx - title_left,
                0.62,
                anchor=MSO_ANCHOR.MIDDLE,
                name="slide_title",
            )
            if spec.meta.title_style == "conclusion":
                title_pt = 20.5 if title_len <= 20 else (18.0 if title_len <= 28 else 16.0)
            else:
                title_pt = 22.0 if title_len <= 18 else 19.5
            add_rich_paragraph(
                t_tf,
                s.title,
                font_size_pt=title_pt,
                color_hex=JLU_NAVY,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="right",
                line_spacing=1.1,
                space_after_pt=0.0,
                first_paragraph=True,
            )

    # ------------------------------------------------------------------
    # Body Archetype Builders
    # ------------------------------------------------------------------
    def _build_framework(
        self,
        slide,
        spec: DeckSpec,
        s: SlideSpec,
        page_no: int,
        left: float,
        top: float,
        w: float,
        h: float,
        work_dir: Path,
    ) -> None:
        cap_h = 0.36 if s.figure_caption else 0.0
        if self._place_visual_slot(slide, spec, s, page_no, left + 0.04, top + 0.04, w - 0.08, h - cap_h - 0.08, work_dir):
            if s.figure_caption:
                _, cap_tf = _add_textbox(slide, left, top + h - cap_h + 0.02, w, cap_h - 0.02)
                add_rich_paragraph(
                    cap_tf,
                    s.figure_caption,
                    font_size_pt=11.5,
                    color_hex=INK_CAPTION,
                    align="center",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )
            return

        # Compile framework_layers into a 3-column NSFC technical roadmap (native editable PPTX shapes by default!)
        layers = s.framework_layers
        if not layers:
            return
        rm_h = max(3.6, h - cap_h - 0.08)
        if s.framework_render_mode.lower() == "image":
            rm_path = render_roadmap(
                layers,
                work_dir / f"roadmap_slide_{page_no:02d}.png",
                figsize=(w - 0.08, rm_h),
                spine_header=s.framework_side_label,
            )
            _add_picture_fit(slide, rm_path, left + 0.04, top + 0.04, w - 0.08, rm_h)
        else:
            add_native_roadmap(
                slide,
                layers,
                left + 0.04,
                top + 0.04,
                w - 0.08,
                rm_h,
                side_label=s.framework_side_label,
            )
        if s.figure_caption:
            _, cap_tf = _add_textbox(slide, left, top + h - cap_h + 0.02, w, cap_h - 0.02)
            add_rich_paragraph(
                cap_tf,
                s.figure_caption,
                font_size_pt=11.5,
                color_hex=INK_CAPTION,
                align="center",
                space_after_pt=0.0,
                first_paragraph=True,
            )

    def _build_theory_result(
        self,
        slide,
        spec: DeckSpec,
        s: SlideSpec,
        page_no: int,
        left: float,
        top: float,
        w: float,
        h: float,
        work_dir: Path,
    ) -> None:
        is_defense = spec.meta.theme == "defense"
        arrow_w = 0.56 if is_defense else 0.30
        col_w = (w - arrow_w) / 2.0
        left_x = left
        right_x = left + col_w + arrow_w

        if is_defense:
            def _tab_width(label: str) -> float:
                plain = strip_emphasis_markup(label)
                units = sum(1.0 if ord(ch) > 127 else 0.58 for ch in plain)
                return min(col_w - 0.44, max(1.55, units * 0.21 + 0.44))

            # Clean refined academic frame (no heavy shadows!)
            left_frame = _add_rect(slide, left_x, top + 0.16, col_w, h - 0.16, fill_hex=BG_WHITE, border_hex=BORDER_BLUE, border_pt=1.2)
            left_frame.name = "bg_panel_left"
            tab_l = _add_rect(slide, left_x + 0.22, top, _tab_width(s.left_title), 0.36, fill_hex=JLU_BLUE)
            tab_l.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tab_l.text_frame,
                s.left_title,
                font_size_pt=13.5,
                color_hex=BG_WHITE,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="center",
                space_after_pt=0.0,
                first_paragraph=True,
            )

            right_frame = _add_rect(slide, right_x, top + 0.16, col_w, h - 0.16, fill_hex=BG_WHITE, border_hex=BORDER_BLUE, border_pt=1.2)
            right_frame.name = "bg_panel_right"
            tab_r = _add_rect(slide, right_x + 0.22, top, _tab_width(s.right_title), 0.36, fill_hex=JLU_BLUE)
            tab_r.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                tab_r.text_frame,
                s.right_title,
                font_size_pt=13.5,
                color_hex=BG_WHITE,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="center",
                space_after_pt=0.0,
                first_paragraph=True,
            )

            # Clean directional JLU blue chevron
            _add_rect(
                slide,
                left_x + col_w + 0.08,
                top + h / 2.0 - 0.28,
                arrow_w - 0.16,
                0.56,
                fill_hex=JLU_BLUE,
                shape_type=MSO_SHAPE.CHEVRON,
            )
            inner_top = top + 0.48
            inner_h = h - 0.62
            inner_pad = 0.22
        else:
            # Seminar: frameless light-blue top subbars
            _add_rect(slide, left_x, top, 0.07, 0.38, fill_hex=JLU_BLUE)
            sub_l = _add_rect(slide, left_x + 0.07, top, col_w - 0.07, 0.38, fill_hex=JLU_SOFT_BLUE)
            sub_l.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                sub_l.text_frame,
                s.left_title,
                font_size_pt=13.5,
                color_hex=JLU_BLUE,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="left",
                space_after_pt=0.0,
                first_paragraph=True,
            )

            _add_rect(slide, right_x, top, 0.07, 0.38, fill_hex=JLU_BLUE)
            sub_r = _add_rect(slide, right_x + 0.07, top, col_w - 0.07, 0.38, fill_hex=JLU_SOFT_BLUE)
            sub_r.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                sub_r.text_frame,
                s.right_title,
                font_size_pt=13.5,
                color_hex=JLU_BLUE,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="left",
                space_after_pt=0.0,
                first_paragraph=True,
            )
            inner_top = top + 0.50
            inner_h = h - 0.56
            inner_pad = 0.06

        # Left side content: prose + native OMML equations + variable notes (tightly proportioned & vertically centered)
        lx = left_x + inner_pad
        lw = col_w - 2 * inner_pad
        prose_h = (
            min(1.85, max(0.88, 0.38 + (len(strip_emphasis_markup(s.prose)) / 24.0) * 0.30))
            if s.prose
            else 0.0
        )
        notes_h = 0.62 if s.equation_notes else 0.0
        gap_prose_eq = 0.16 if (s.prose and s.equations) else 0.0
        gap_eq_notes = 0.10 if (s.equations and s.equation_notes) else 0.0
        eq_avail = max(1.15, inner_h - prose_h - gap_prose_eq - notes_h - gap_eq_notes - 0.06)
        eq_h = (
            min(eq_avail, max(1.18, 0.46 + len(s.equations) * 0.72))
            if s.equations
            else 0.0
        )
        left_stack_h = prose_h + gap_prose_eq + eq_h + gap_eq_notes + notes_h
        cur_y = inner_top + max(0.0, (inner_h - left_stack_h) / 2.0)

        if s.prose:
            if is_defense:
                _add_rect(slide, lx, cur_y, lw, prose_h, fill_hex=BG_SUBTLE)
                _add_rect(slide, lx, cur_y, 0.06, prose_h, fill_hex=JLU_BLUE)
            _, p_tf = _add_textbox(
                slide,
                lx + (0.12 if is_defense else 0.0),
                cur_y + 0.04,
                lw - (0.16 if is_defense else 0.0),
                prose_h - 0.08,
                anchor=MSO_ANCHOR.MIDDLE,
            )
            add_rich_paragraph(
                p_tf,
                s.prose,
                font_size_pt=14.0,
                color_hex=INK_BODY,
                align="justify",
                line_spacing=1.38,
                space_after_pt=0.0,
                first_line_indent_in=0.28,
                first_paragraph=True,
            )
            cur_y += prose_h + gap_prose_eq

        if s.equations:
            if not is_defense:
                _add_rect(slide, lx, cur_y, lw, eq_h, fill_hex=BG_SUBTLE)
                _add_rect(slide, lx, cur_y, lw, 0.02, fill_hex=BORDER_BLUE)
                _add_rect(slide, lx, cur_y + eq_h - 0.02, lw, 0.02, fill_hex=BORDER_BLUE)
            _, eq_tf = _add_textbox(slide, lx + 0.04, cur_y + 0.06, lw - 0.08, eq_h - 0.12, anchor=MSO_ANCHOR.MIDDLE)
            eq_sz = 16.5 if len(s.equations) <= 2 else 14.5
            for e_idx, eq in enumerate(s.equations):
                eq_color = JLU_BLUE if (len(s.equations) >= 3 and e_idx == 1) else INK_BLACK
                add_omml_equation(
                    eq_tf,
                    eq,
                    font_size_pt=eq_sz,
                    color_hex=eq_color,
                    align="center",
                    first_paragraph=(e_idx == 0),
                    space_after_pt=10.0 if e_idx < len(s.equations) - 1 else 0.0,
                )
            cur_y += eq_h + gap_eq_notes

        if s.equation_notes:
            _, n_tf = _add_textbox(slide, lx, cur_y, lw, max(0.55, notes_h))
            add_rich_paragraph(
                n_tf,
                "；".join(s.equation_notes),
                font_size_pt=11.5,
                color_hex=INK_MUTED,
                align="left",
                line_spacing=1.3,
                space_after_pt=0.0,
                first_paragraph=True,
            )

        # Right side content: native chart/diagram or high-res figure + optional caption
        rx = right_x + inner_pad
        rw = col_w - 2 * inner_pad
        cap_h = 0.36 if s.figure_caption else 0.0
        self._place_visual_slot(slide, spec, s, page_no, rx, inner_top + 0.04, rw, inner_h - cap_h - 0.08, work_dir)
        if s.figure_caption:
            _, cap_tf = _add_textbox(slide, rx, inner_top + inner_h - cap_h, rw, cap_h)
            add_rich_paragraph(
                cap_tf,
                s.figure_caption,
                font_size_pt=11.5,
                color_hex=INK_CAPTION,
                align="center",
                space_after_pt=0.0,
                first_paragraph=True,
            )

    def _build_prose_table(self, slide, spec: DeckSpec, s: SlideSpec, left: float, top: float, w: float, h: float) -> None:
        is_defense = spec.meta.theme == "defense"
        prose_chars = len(strip_emphasis_markup(s.prose))
        bullet_chars = sum(len(strip_emphasis_markup(b)) for b in s.bullets)
        prose_w = w * (0.34 if (prose_chars <= 75 and not s.bullets) else 0.38)
        gap = 0.36
        tbl_x = left + prose_w + gap
        tbl_w = w - prose_w - gap

        # Precompute right table vertical footprint so left prose box aligns cleanly without hollow bloat
        tbl_block_h = 0.0
        if s.table is not None:
            t_spec = s.table
            n_rows = 1 + len(t_spec.rows)
            cap_h = 0.36 if t_spec.caption else 0.0
            note_h = 0.36 if t_spec.note else 0.0
            tbl_h = min(h - cap_h - note_h - 0.30, max(2.2, n_rows * 0.66))
            tbl_block_h = cap_h + tbl_h + note_h

        chars_per_line = max(12.0, (prose_w - (0.44 if is_defense else 0.08)) * 4.3)
        est_lines = (math.ceil(prose_chars / chars_per_line) if prose_chars else 0) + sum(
            max(1, math.ceil((len(strip_emphasis_markup(b)) + 2) / chars_per_line)) for b in s.bullets
        )
        est_prose_h = min(h - 0.36, max(1.05, 0.44 + est_lines * 0.34 + (0.14 if s.prose and s.bullets else 0.0)))
        pane_h = min(h - 0.32, est_prose_h)
        pane_y = top + (h - pane_h) / 2.0

        # Left natural academic prose pane (tight to content, never a full-height hollow box!)
        if is_defense:
            _add_rect(slide, left, pane_y, prose_w, pane_h, fill_hex=BG_SUBTLE, border_hex=BORDER_GRAY, border_pt=1.0)
            _add_rect(slide, left, pane_y, prose_w, 0.055, fill_hex=JLU_BLUE)
            px, py, pw, ph = left + 0.22, pane_y + 0.18, prose_w - 0.44, pane_h - 0.30
        else:
            div_h = max(pane_h, tbl_block_h, 2.2)
            div_y = top + (h - div_h) / 2.0
            _add_rect(slide, left + prose_w + gap / 2.0, div_y, 0.018, div_h, fill_hex=BORDER_GRAY)
            px, py, pw, ph = left, pane_y, prose_w, pane_h

        _, p_tf = _add_textbox(slide, px, py, pw, ph, anchor=MSO_ANCHOR.MIDDLE)
        if s.prose:
            add_rich_paragraph(
                p_tf,
                s.prose,
                font_size_pt=15.0,
                color_hex=INK_BLACK,
                align="justify",
                line_spacing=1.48,
                space_after_pt=8.0 if s.bullets else 0.0,
                first_line_indent_in=0.30,
                first_paragraph=True,
            )
        for b_idx, b in enumerate(s.bullets):
            add_rich_paragraph(
                p_tf,
                f"•  {b}",
                font_size_pt=13.5,
                color_hex=INK_BODY,
                align="left",
                line_spacing=1.38,
                space_after_pt=6.0 if b_idx < len(s.bullets) - 1 else 0.0,
                first_paragraph=(not s.prose and b_idx == 0),
            )

        # Right academic three-line table
        if s.table is not None:
            t_spec = s.table
            n_rows = 1 + len(t_spec.rows)
            n_cols = len(t_spec.headers)
            ty = top + (h - cap_h - tbl_h - note_h) / 2.0 + cap_h

            if t_spec.caption:
                _, cap_tf = _add_textbox(slide, tbl_x, ty - cap_h, tbl_w, cap_h, anchor=MSO_ANCHOR.BOTTOM)
                add_rich_paragraph(
                    cap_tf,
                    t_spec.caption,
                    font_size_pt=12.5,
                    color_hex=INK_CAPTION,
                    ea_font=FONT_TITLE_CN,
                    latin_font=FONT_TITLE_EN,
                    bold=True,
                    align="center",
                    space_after_pt=2.0,
                    first_paragraph=True,
                )

            table_shape = slide.shapes.add_table(n_rows, n_cols, Inches(tbl_x), Inches(ty), Inches(tbl_w), Inches(tbl_h))
            style_three_line_table(
                table_shape.table,
                headers=t_spec.headers,
                rows=t_spec.rows,
                highlight_rows=t_spec.highlight_rows,
                left_align_cols=t_spec.left_align_cols,
                font_size_pt=12.5 if n_rows <= 6 else 11.5,
                header_font_size_pt=13.0,
                col_widths_ratio=t_spec.col_widths_ratio,
                total_width_in=tbl_w,
            )

            if t_spec.note:
                _, nt_tf = _add_textbox(slide, tbl_x, ty + tbl_h + 0.08, tbl_w, note_h)
                add_rich_paragraph(
                    nt_tf,
                    t_spec.note,
                    font_size_pt=11.0,
                    color_hex=INK_MUTED,
                    align="left",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )

    def _build_prose_figure(
        self,
        slide,
        spec: DeckSpec,
        s: SlideSpec,
        page_no: int,
        left: float,
        top: float,
        w: float,
        h: float,
        work_dir: Path,
    ) -> None:
        is_defense = spec.meta.theme == "defense"
        gap = 0.34

        # Content-driven adaptive width ratio (avoids empty prose columns next to tall/dense visuals)
        if s.figure_ratio is not None:
            fig_ratio = s.figure_ratio
        else:
            text_len = len(strip_emphasis_markup(s.prose)) + sum(len(strip_emphasis_markup(b)) for b in s.bullets)
            if not s.equations and not s.takeaways and text_len <= 115:
                fig_ratio = 0.62
            else:
                fig_ratio = 0.58

        fig_w = (w - gap) * fig_ratio
        prose_w = w - gap - fig_w

        if s.figure_position == "left":
            fig_x = left
            prose_x = left + fig_w + gap
        else:
            prose_x = left
            fig_x = left + prose_w + gap

        has_eq = bool(s.equations)
        has_tk = bool(s.takeaways)

        if has_tk:
            if s.bullets or s.equations:
                raise ValueError(f"Slide {s.id} (prose_figure) 不支持同时使用 takeaways 与 bullets/equations")
            # Shared layout computation keeps DeckSpec.validate() and compilation strictly aligned
            n_tk = len(s.takeaways)
            prose_h, tk_gap, tk_h = prose_figure_takeaway_layout(
                spec.meta.theme,
                s.prose,
                n_tk,
                avail_h=h,
                takeaways=s.takeaways,
                prose_w=prose_w,
            )
            if tk_h < 0.42:
                raise ValueError(f"Slide {s.id} (prose_figure) takeaways 卡片数量过多（{n_tk} 张），单卡高度不足")
            stack_h = prose_h + 0.16 + n_tk * tk_h + max(n_tk - 1, 0) * tk_gap
            py_top = top + max(0.08, (h - stack_h) / 2.0)
            if is_defense:
                _add_rect(slide, prose_x, py_top, prose_w, prose_h, fill_hex=BG_SUBTLE, border_hex=BORDER_GRAY, border_pt=1.0)
                _add_rect(slide, prose_x, py_top, prose_w, 0.055, fill_hex=JLU_BLUE)
                tx, ty, tw, th = prose_x + 0.18, py_top + 0.14, prose_w - 0.36, prose_h - 0.22
            else:
                _add_rect(slide, prose_x, py_top, prose_w, prose_h, fill_hex=BG_SUBTLE)
                _add_rect(slide, prose_x, py_top, 0.06, prose_h, fill_hex=JLU_BLUE)
                tx, ty, tw, th = prose_x + 0.16, py_top + 0.08, prose_w - 0.24, prose_h - 0.16

            _, p_tf = _add_textbox(slide, tx, ty, tw, th, anchor=MSO_ANCHOR.MIDDLE)
            if s.prose:
                add_rich_paragraph(
                    p_tf,
                    s.prose,
                    font_size_pt=13.5 if n_tk >= 4 else 14.5,
                    color_hex=INK_BLACK,
                    align="justify",
                    line_spacing=1.36 if n_tk >= 4 else 1.42,
                    space_after_pt=0.0,
                    first_line_indent_in=0.26,
                    first_paragraph=True,
                )

            tk_top = py_top + prose_h + 0.16
            lbl_pt = 12.0 if n_tk >= 4 else 13.0
            body_pt = 11.8 if n_tk >= 4 else 13.0
            for idx, tk in enumerate(s.takeaways):
                cy = tk_top + idx * (tk_h + tk_gap)
                accent = ACADEMIC_RED if bool(tk.get("highlight", False)) else BLUE_CARD_ACCENTS[idx % len(BLUE_CARD_ACCENTS)]
                _add_rect(slide, prose_x, cy, prose_w, tk_h, fill_hex=BG_WHITE, border_hex=BORDER_GRAY, border_pt=0.9)
                _add_rect(slide, prose_x, cy, 0.065, tk_h, fill_hex=accent)
                _, c_tf = _add_textbox(
                    slide,
                    prose_x + 0.16,
                    cy + (0.03 if n_tk >= 4 else 0.06),
                    prose_w - 0.24,
                    tk_h - (0.06 if n_tk >= 4 else 0.12),
                    margin_tb=0.02 if n_tk >= 4 else 0.04,
                    anchor=MSO_ANCHOR.MIDDLE,
                )
                lbl = tk.get("label", "").strip()
                body = tk.get("body", "").strip()
                if lbl:
                    add_rich_paragraph(
                        c_tf,
                        lbl,
                        font_size_pt=lbl_pt,
                        color_hex=accent,
                        ea_font=FONT_TITLE_CN,
                        latin_font=FONT_TITLE_EN,
                        bold=True,
                        align="left",
                        line_spacing=1.15,
                        space_after_pt=2.0 if (body and n_tk >= 4) else (3.0 if body else 0.0),
                        first_paragraph=True,
                    )
                if body:
                    add_rich_paragraph(
                        c_tf,
                        body,
                        font_size_pt=body_pt,
                        color_hex=INK_BODY,
                        align="left",
                        line_spacing=1.24 if n_tk >= 4 else 1.32,
                        space_after_pt=0.0,
                        first_paragraph=(not lbl),
                    )
        else:
            # Prose + optional native OMML equation
            prose_h = h * (0.60 if has_eq else 0.88)
            py_top = top + (0.10 if has_eq else (h - prose_h) / 2.0)

            if is_defense:
                _add_rect(slide, prose_x, py_top, prose_w, prose_h, fill_hex=BG_SUBTLE, border_hex=BORDER_GRAY, border_pt=1.0)
                _add_rect(slide, prose_x, py_top, prose_w, 0.055, fill_hex=JLU_BLUE)
                tx, ty, tw, th = prose_x + 0.20, py_top + 0.16, prose_w - 0.40, prose_h - 0.26
            else:
                tx, ty, tw, th = prose_x, py_top, prose_w, prose_h

            _, p_tf = _add_textbox(slide, tx, ty, tw, th, anchor=MSO_ANCHOR.MIDDLE)
            if s.prose:
                add_rich_paragraph(
                    p_tf,
                    s.prose,
                    font_size_pt=15.0 if not has_eq else 14.5,
                    color_hex=INK_BLACK,
                    align="justify",
                    line_spacing=1.48,
                    space_after_pt=6.0,
                    first_line_indent_in=0.28,
                    first_paragraph=True,
                )
            for b_idx, b in enumerate(s.bullets):
                add_rich_paragraph(
                    p_tf,
                    f"•  {b}",
                    font_size_pt=13.5,
                    color_hex=INK_BODY,
                    line_spacing=1.38,
                    space_after_pt=5.0,
                    first_paragraph=(not s.prose and b_idx == 0),
                )

            if has_eq:
                eq_top = py_top + prose_h + 0.16
                eq_h = top + h - eq_top - 0.08
                _add_rect(slide, prose_x, eq_top, prose_w, eq_h, fill_hex=BG_WHITE, border_hex=BORDER_BLUE, border_pt=0.9)
                _, eq_tf = _add_textbox(slide, prose_x + 0.08, eq_top + 0.06, prose_w - 0.16, eq_h - 0.12, anchor=MSO_ANCHOR.MIDDLE)
                for idx, eq in enumerate(s.equations):
                    add_omml_equation(
                        eq_tf,
                        eq,
                        font_size_pt=16.0,
                        color_hex=INK_BLACK,
                        align="center",
                        first_paragraph=(idx == 0),
                        space_after_pt=6.0 if idx < len(s.equations) - 1 else 0.0,
                    )

        # Hero figure / native chart / native editable diagram
        cap_h = 0.36 if s.figure_caption else 0.0
        self._place_visual_slot(slide, spec, s, page_no, fig_x, top + 0.06, fig_w, h - cap_h - 0.12, work_dir)
        if s.figure_caption:
            _, cap_tf = _add_textbox(slide, fig_x, top + h - cap_h, fig_w, cap_h)
            add_rich_paragraph(
                cap_tf,
                s.figure_caption,
                font_size_pt=11.5,
                color_hex=INK_CAPTION,
                align="center",
                space_after_pt=0.0,
                first_paragraph=True,
            )

    def _build_top_bottom(
        self,
        slide,
        spec: DeckSpec,
        s: SlideSpec,
        page_no: int,
        left: float,
        top: float,
        w: float,
        h: float,
        work_dir: Path,
    ) -> None:
        """Vertical split layout ideal for wide horizontal diagrams (aspect >= 2.0) or mechanism loops."""
        cap_h = 0.32 if s.figure_caption else 0.0
        gap_y = 0.18

        if s.table is not None:
            top_h = h * 0.50
        elif s.equations or s.takeaways:
            top_h = h * 0.51
        else:
            top_h = h * 0.68

        fig_h = top_h - cap_h - 0.04
        self._place_visual_slot(slide, spec, s, page_no, left + 0.08, top + 0.04, w - 0.16, fig_h, work_dir)
        if s.figure_caption:
            _, cap_tf = _add_textbox(slide, left, top + fig_h + 0.04, w, cap_h)
            add_rich_paragraph(
                cap_tf,
                s.figure_caption,
                font_size_pt=11.5,
                color_hex=INK_CAPTION,
                align="center",
                space_after_pt=0.0,
                first_paragraph=True,
            )

        bot_y = top + top_h + gap_y
        bot_h = top + h - bot_y - 0.04

        if s.table is not None:
            t_spec = s.table
            n_rows = 1 + len(t_spec.rows)
            n_cols = len(t_spec.headers)
            t_cap_h = 0.30 if t_spec.caption else 0.0
            note_h = 0.30 if t_spec.note else 0.0
            tbl_y = bot_y + t_cap_h
            tbl_h = min(bot_h - t_cap_h - note_h - 0.04, max(1.35, n_rows * 0.46))
            if t_spec.caption:
                _, tcap_tf = _add_textbox(slide, left, bot_y, w, t_cap_h, anchor=MSO_ANCHOR.BOTTOM)
                add_rich_paragraph(
                    tcap_tf,
                    t_spec.caption,
                    font_size_pt=11.5,
                    color_hex=INK_CAPTION,
                    ea_font=FONT_TITLE_CN,
                    latin_font=FONT_TITLE_EN,
                    bold=True,
                    align="center",
                    space_after_pt=2.0,
                    first_paragraph=True,
                )
            table_shape = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(tbl_y), Inches(w), Inches(tbl_h))
            style_three_line_table(
                table_shape.table,
                headers=t_spec.headers,
                rows=t_spec.rows,
                highlight_rows=t_spec.highlight_rows,
                left_align_cols=t_spec.left_align_cols,
                font_size_pt=12.0,
                header_font_size_pt=12.5,
                col_widths_ratio=t_spec.col_widths_ratio,
                total_width_in=w,
            )
            if t_spec.note:
                _, nt_tf = _add_textbox(slide, left, tbl_y + tbl_h + 0.04, w, note_h)
                add_rich_paragraph(
                    nt_tf,
                    t_spec.note,
                    font_size_pt=11.0,
                    color_hex=INK_MUTED,
                    align="left",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )
        elif s.equations:
            # Left academic prose + Right native OMML equation(s) (tightly proportioned to avoid hollow panels)
            col_gap = 0.34
            left_w = (w - col_gap) * 0.52
            right_w = w - col_gap - left_w
            prose_cpl = max(14.0, (left_w - 0.28) * 4.4)
            prose_lines = max(1, math.ceil(len(strip_emphasis_markup(s.prose)) / prose_cpl)) if s.prose else 1
            est_left_h = 0.48 + prose_lines * 0.34
            est_right_h = 0.44 + len(s.equations) * 0.62 + (0.44 if s.equation_notes else 0.0)
            panel_h = min(bot_h, max(1.38, min(2.15, max(est_left_h, est_right_h))))
            panel_y = bot_y + max(0.0, (bot_h - panel_h) / 2.0)

            _add_rect(slide, left, panel_y, left_w, panel_h, fill_hex=BG_SUBTLE)
            _add_rect(slide, left, panel_y, 0.065, panel_h, fill_hex=JLU_BLUE)
            _, p_tf = _add_textbox(slide, left + 0.18, panel_y + 0.08, left_w - 0.28, panel_h - 0.16, anchor=MSO_ANCHOR.MIDDLE)
            if s.prose:
                add_rich_paragraph(
                    p_tf,
                    s.prose,
                    font_size_pt=14.8,
                    color_hex=INK_BLACK,
                    align="justify",
                    line_spacing=1.42,
                    space_after_pt=0.0,
                    first_line_indent_in=0.28,
                    first_paragraph=True,
                )

            rx = left + left_w + col_gap
            _add_rect(slide, rx, panel_y, right_w, panel_h, fill_hex=BG_WHITE, border_hex=BORDER_BLUE, border_pt=1.0)
            notes_h = 0.44 if s.equation_notes else 0.0
            _, eq_tf = _add_textbox(
                slide, rx + 0.10, panel_y + 0.08, right_w - 0.20, panel_h - notes_h - 0.14, anchor=MSO_ANCHOR.MIDDLE
            )
            eq_sz = 16.0 if len(s.equations) == 1 else 14.5
            for idx, eq in enumerate(s.equations):
                add_omml_equation(
                    eq_tf,
                    eq,
                    font_size_pt=eq_sz,
                    color_hex=INK_BLACK,
                    align="center",
                    first_paragraph=(idx == 0),
                    space_after_pt=8.0 if idx < len(s.equations) - 1 else 0.0,
                )
            if s.equation_notes:
                _, nt_tf = _add_textbox(slide, rx + 0.14, panel_y + panel_h - notes_h, right_w - 0.28, notes_h)
                add_rich_paragraph(
                    nt_tf,
                    "；".join(s.equation_notes),
                    font_size_pt=11.0,
                    color_hex=INK_MUTED,
                    align="center",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )
        elif s.takeaways:
            n_tk = len(s.takeaways)
            tk_gap = 0.26
            tk_w = (w - tk_gap * (n_tk - 1)) / max(n_tk, 1)
            if tk_w < 1.80:
                raise ValueError(f"Slide {s.id} (top_bottom) takeaways 卡片数量过多（{n_tk} 张），单卡宽度不足")
            for idx, tk in enumerate(s.takeaways):
                tx = left + idx * (tk_w + tk_gap)
                accent = ACADEMIC_RED if bool(tk.get("highlight", False)) else BLUE_CARD_ACCENTS[idx % len(BLUE_CARD_ACCENTS)]
                _add_rect(slide, tx, bot_y, tk_w, bot_h, fill_hex=BG_SUBTLE, border_hex=BORDER_GRAY, border_pt=0.9)
                _add_rect(slide, tx, bot_y, tk_w, 0.055, fill_hex=accent)
                _, c_tf = _add_textbox(slide, tx + 0.16, bot_y + 0.12, tk_w - 0.32, bot_h - 0.20, anchor=MSO_ANCHOR.MIDDLE)
                lbl = tk.get("label", "").strip()
                body = tk.get("body", "").strip()
                if lbl:
                    add_rich_paragraph(
                        c_tf,
                        lbl,
                        font_size_pt=13.5,
                        color_hex=accent,
                        ea_font=FONT_TITLE_CN,
                        latin_font=FONT_TITLE_EN,
                        bold=True,
                        align="left",
                        space_after_pt=4.0 if body else 0.0,
                        first_paragraph=True,
                    )
                if body:
                    add_rich_paragraph(
                        c_tf,
                        body,
                        font_size_pt=13.5,
                        color_hex=INK_BODY,
                        align="left",
                        line_spacing=1.35,
                        space_after_pt=0.0,
                        first_paragraph=(not lbl),
                    )
        elif s.prose:
            _add_rect(slide, left, bot_y, w, bot_h, fill_hex=BG_SUBTLE)
            _add_rect(slide, left, bot_y, 0.07, bot_h, fill_hex=JLU_BLUE)
            _, p_tf = _add_textbox(slide, left + 0.22, bot_y + 0.08, w - 0.36, bot_h - 0.16, anchor=MSO_ANCHOR.MIDDLE)
            add_rich_paragraph(
                p_tf,
                s.prose,
                font_size_pt=15.0,
                color_hex=INK_BLACK,
                align="left",
                line_spacing=1.42,
                space_after_pt=0.0,
                first_paragraph=True,
            )

    def _build_hero_figure(
        self,
        slide,
        spec: DeckSpec,
        s: SlideSpec,
        page_no: int,
        left: float,
        top: float,
        w: float,
        h: float,
        work_dir: Path,
    ) -> None:
        """Full-width hero figure layout for high-density topologies, multi-panel results, or large diagrams."""
        cur_y = top + 0.02
        if s.prose:
            bar_h = 0.68 if len(strip_emphasis_markup(s.prose)) <= 65 else 0.86
            _add_rect(slide, left, cur_y, w, bar_h, fill_hex=BG_SUBTLE)
            _add_rect(slide, left, cur_y, 0.07, bar_h, fill_hex=JLU_BLUE)
            _, p_tf = _add_textbox(slide, left + 0.18, cur_y + 0.04, w - 0.30, bar_h - 0.08, anchor=MSO_ANCHOR.MIDDLE)
            add_rich_paragraph(
                p_tf,
                s.prose,
                font_size_pt=14.2,
                color_hex=INK_BLACK,
                align="left",
                line_spacing=1.32,
                space_after_pt=0.0,
                first_paragraph=True,
            )
            cur_y += bar_h + 0.12

        cap_h = 0.34 if s.figure_caption else 0.0
        fig_h = top + h - cur_y - cap_h - 0.04
        self._place_visual_slot(slide, spec, s, page_no, left + 0.04, cur_y, w - 0.08, fig_h, work_dir)
        if s.figure_caption:
            _, cap_tf = _add_textbox(slide, left, top + h - cap_h, w, cap_h)
            add_rich_paragraph(
                cap_tf,
                s.figure_caption,
                font_size_pt=11.5,
                color_hex=INK_CAPTION,
                align="center",
                space_after_pt=0.0,
                first_paragraph=True,
            )

    def _build_dual_figure(
        self,
        slide,
        spec: DeckSpec,
        s: SlideSpec,
        page_no: int,
        left: float,
        top: float,
        w: float,
        h: float,
        work_dir: Path,
    ) -> None:
        """Side-by-side twin large visuals with optional top takeaway strip and bottom equation banner."""
        cur_y = top + 0.02

        if s.prose:
            bar_h = 0.66 if len(strip_emphasis_markup(s.prose)) <= 65 else 0.84
            _add_rect(slide, left, cur_y, w, bar_h, fill_hex=BG_SUBTLE)
            _add_rect(slide, left, cur_y, 0.07, bar_h, fill_hex=JLU_BLUE)
            _, p_tf = _add_textbox(slide, left + 0.18, cur_y + 0.04, w - 0.30, bar_h - 0.08, anchor=MSO_ANCHOR.MIDDLE)
            add_rich_paragraph(
                p_tf,
                s.prose,
                font_size_pt=14.2,
                color_hex=INK_BLACK,
                align="left",
                line_spacing=1.32,
                space_after_pt=0.0,
                first_paragraph=True,
            )
            cur_y += bar_h + 0.14

        eq_bar_h = 0.88 if s.equations else 0.0
        cap_h = 0.34 if (s.figure_caption or s.figure_caption_right) else 0.0
        fig_h = top + h - cur_y - cap_h - (eq_bar_h + 0.12 if eq_bar_h else 0.0) - 0.04

        gap_x = 0.28
        col_w = (w - gap_x) / 2.0
        rx = left + col_w + gap_x

        self._place_visual_slot(slide, spec, s, page_no, left + 0.04, cur_y, col_w - 0.08, fig_h, work_dir, slot="primary")
        self._place_visual_slot(slide, spec, s, page_no, rx + 0.04, cur_y, col_w - 0.08, fig_h, work_dir, slot="right")

        if cap_h:
            cap_y = cur_y + fig_h + 0.02
            if s.figure_caption:
                _, cl_tf = _add_textbox(slide, left, cap_y, col_w, cap_h)
                add_rich_paragraph(
                    cl_tf,
                    s.figure_caption,
                    font_size_pt=11.5,
                    color_hex=INK_CAPTION,
                    align="center",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )
            if s.figure_caption_right:
                _, cr_tf = _add_textbox(slide, rx, cap_y, col_w, cap_h)
                add_rich_paragraph(
                    cr_tf,
                    s.figure_caption_right,
                    font_size_pt=11.5,
                    color_hex=INK_CAPTION,
                    align="center",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )

        if s.equations:
            eq_y = top + h - eq_bar_h - 0.02
            _add_rect(slide, left, eq_y, w, eq_bar_h, fill_hex=BG_SUBTLE, border_hex=BORDER_BLUE, border_pt=0.9)
            _, eq_tf = _add_textbox(slide, left + 0.20, eq_y + 0.06, w - 0.40, eq_bar_h - 0.12, anchor=MSO_ANCHOR.MIDDLE)
            for idx, eq in enumerate(s.equations):
                add_omml_equation(
                    eq_tf,
                    eq,
                    font_size_pt=15.5,
                    color_hex=INK_BLACK,
                    align="center",
                    first_paragraph=(idx == 0),
                    space_after_pt=4.0 if idx < len(s.equations) - 1 else 0.0,
                )

    def _build_figure_table(
        self,
        slide,
        spec: DeckSpec,
        s: SlideSpec,
        page_no: int,
        left: float,
        top: float,
        w: float,
        h: float,
        work_dir: Path,
    ) -> None:
        gap = 0.32
        fig_w = w * 0.51
        tbl_w = w - fig_w - gap
        if s.figure_position == "left":
            fig_x = left
            tbl_x = left + fig_w + gap
        else:
            tbl_x = left
            fig_x = left + tbl_w + gap

        cap_h = 0.34 if s.figure_caption else 0.0
        self._place_visual_slot(slide, spec, s, page_no, fig_x, top + 0.08, fig_w, h - cap_h - 0.14, work_dir)
        if s.figure_caption:
            _, cap_tf = _add_textbox(slide, fig_x, top + h - cap_h, fig_w, cap_h)
            add_rich_paragraph(
                cap_tf,
                s.figure_caption,
                font_size_pt=11.5,
                color_hex=INK_CAPTION,
                align="center",
                space_after_pt=0.0,
                first_paragraph=True,
            )

        if s.table is not None:
            t_spec = s.table
            n_rows = 1 + len(t_spec.rows)
            n_cols = len(t_spec.headers)
            t_cap_h = 0.32 if t_spec.caption else 0.0
            note_h = 0.36 if t_spec.note else 0.0
            tbl_h = min(h - t_cap_h - note_h - 0.24, max(2.4, n_rows * 0.62))
            block_top = top + (h - t_cap_h - tbl_h - note_h) / 2.0
            ty = block_top + t_cap_h
            if t_spec.caption:
                _, tcap_tf = _add_textbox(slide, tbl_x, block_top, tbl_w, t_cap_h, anchor=MSO_ANCHOR.BOTTOM)
                add_rich_paragraph(
                    tcap_tf,
                    t_spec.caption,
                    font_size_pt=11.5,
                    color_hex=INK_CAPTION,
                    ea_font=FONT_TITLE_CN,
                    latin_font=FONT_TITLE_EN,
                    bold=True,
                    align="center",
                    space_after_pt=2.0,
                    first_paragraph=True,
                )
            table_shape = slide.shapes.add_table(n_rows, n_cols, Inches(tbl_x), Inches(ty), Inches(tbl_w), Inches(tbl_h))
            style_three_line_table(
                table_shape.table,
                headers=t_spec.headers,
                rows=t_spec.rows,
                highlight_rows=t_spec.highlight_rows,
                left_align_cols=t_spec.left_align_cols,
                font_size_pt=11.5,
                header_font_size_pt=12.0,
                col_widths_ratio=t_spec.col_widths_ratio,
                total_width_in=tbl_w,
            )
            if t_spec.note:
                _, nt_tf = _add_textbox(slide, tbl_x, ty + tbl_h + 0.08, tbl_w, note_h)
                add_rich_paragraph(
                    nt_tf,
                    t_spec.note,
                    font_size_pt=11.0,
                    color_hex=INK_MUTED,
                    align="left",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )

    def _build_metrics_grid(self, slide, spec: DeckSpec, s: SlideSpec, left: float, top: float, w: float, h: float) -> None:
        blocks = s.metrics
        n = len(blocks)
        cols = 3 if n >= 5 else 2
        rows = (n + cols - 1) // cols
        gap_x = 0.34
        gap_y = 0.30
        bw = (w - gap_x * (cols - 1)) / cols

        prose_h = 0.0
        prose_gap = 0.0
        if s.prose:
            prose_h = 0.56 if len(strip_emphasis_markup(s.prose)) <= 70 else 0.74
            prose_gap = 0.22

        avail_grid_h = h - prose_h - prose_gap - 0.16
        max_bh = (avail_grid_h - gap_y * (rows - 1)) / max(rows, 1)
        chars_per_line = max(12.0, (bw - 0.44) * 4.7)
        max_lines = max(
            (
                sum(max(1, math.ceil(len(strip_emphasis_markup(it)) / chars_per_line)) for it in blk.items)
                for blk in blocks
            ),
            default=2,
        )
        bh = min(max_bh, max(1.58, 0.58 + max(2, max_lines) * 0.34 + 0.34))
        grid_h = rows * bh + (rows - 1) * gap_y
        stack_h = prose_h + prose_gap + grid_h
        cur_y = top + max(0.06, (h - stack_h) / 2.0)

        if s.prose:
            _add_rect(slide, left, cur_y, w, prose_h, fill_hex=BG_SUBTLE)
            _add_rect(slide, left, cur_y, 0.065, prose_h, fill_hex=JLU_BLUE)
            _, p_tf = _add_textbox(slide, left + 0.18, cur_y + 0.04, w - 0.30, prose_h - 0.08, anchor=MSO_ANCHOR.MIDDLE)
            add_rich_paragraph(
                p_tf,
                s.prose,
                font_size_pt=13.8,
                color_hex=INK_BLACK,
                align="left",
                line_spacing=1.30,
                space_after_pt=0.0,
                first_paragraph=True,
            )
            cur_y += prose_h + prose_gap

        for idx, blk in enumerate(blocks):
            r, c = divmod(idx, cols)
            bx = left + c * (bw + gap_x)
            by = cur_y + r * (bh + gap_y)

            # Refined academic indicator block (compact height, crisp left-aligned bullet list)
            _add_rect(slide, bx, by, bw, bh, fill_hex=BG_WHITE, border_hex=BORDER_BLUE, border_pt=1.0)
            _add_rect(slide, bx, by, bw, 0.055, fill_hex=JLU_BLUE)
            hdr = _add_rect(slide, bx, by + 0.055, bw, 0.46, fill_hex=JLU_SOFT_BLUE)
            hdr.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                hdr.text_frame,
                blk.title,
                font_size_pt=14.5,
                color_hex=JLU_BLUE,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="left",
                space_after_pt=0.0,
                first_paragraph=True,
            )
            hdr.text_frame.margin_left = Inches(0.20)

            _, b_tf = _add_textbox(slide, bx + 0.22, by + 0.58, bw - 0.40, bh - 0.68, anchor=MSO_ANCHOR.MIDDLE)
            for j, item in enumerate(blk.items):
                bullet_text = item if item.lstrip().startswith(("•", "▪", "-", "—")) else f"•  {item}"
                add_rich_paragraph(
                    b_tf,
                    bullet_text,
                    font_size_pt=13.5,
                    color_hex=INK_BLACK,
                    align="left",
                    line_spacing=1.32,
                    space_after_pt=5.0 if j < len(blk.items) - 1 else 0.0,
                    first_paragraph=(j == 0),
                )

    def _build_zones_analysis(
        self,
        slide,
        spec: DeckSpec,
        s: SlideSpec,
        page_no: int,
        left: float,
        top: float,
        w: float,
        h: float,
        work_dir: Path,
    ) -> None:
        gap = 0.32
        fig_w = w * 0.56
        zone_x = left + fig_w + gap
        zone_w = w - fig_w - gap

        cap_h = 0.34 if s.figure_caption else 0.0
        self._place_visual_slot(slide, spec, s, page_no, left, top + 0.08, fig_w, h - cap_h - 0.14, work_dir)
        if s.figure_caption:
            _, cap_tf = _add_textbox(slide, left, top + h - cap_h, fig_w, cap_h)
            add_rich_paragraph(
                cap_tf,
                s.figure_caption,
                font_size_pt=11.5,
                color_hex=INK_CAPTION,
                align="center",
                space_after_pt=0.0,
                first_paragraph=True,
            )

        zones = s.zones
        n = len(zones)
        z_gap = 0.20
        max_zh = (h - 0.18 - z_gap * max(n - 1, 0)) / max(n, 1)
        chars_per_line = max(14.0, (zone_w - 0.38) * 5.0)
        max_body_lines = max(
            (max(1, math.ceil(len(strip_emphasis_markup(z.body)) / chars_per_line)) for z in zones),
            default=2,
        )
        header_overhead = 0.58 if s.zone_palette == "pressure" else 0.64
        zh = min(max_zh, max(1.28, header_overhead + max(2, max_body_lines) * 0.30 + 0.24))
        total_zh = n * zh + max(n - 1, 0) * z_gap
        z_start_y = top + max(0.08, (h - total_zh) / 2.0)

        if s.zone_palette == "pressure":
            color_map = {"low": ZONE_LOW_HEADER, "mid": ZONE_MID_HEADER, "high": ZONE_HIGH_HEADER}
            for idx, z in enumerate(zones):
                zy = z_start_y + idx * (zh + z_gap)
                hdr_color = color_map.get(z.level, JLU_BLUE)
                hdr_h = 0.42
                _add_rect(slide, zone_x, zy, zone_w, zh, fill_hex=BG_WHITE, border_hex=BORDER_GRAY, border_pt=1.0)
                hdr = _add_rect(slide, zone_x, zy, zone_w, hdr_h, fill_hex=hdr_color)
                hdr.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                hdr.text_frame.margin_left = Inches(0.18)
                add_rich_paragraph(
                    hdr.text_frame,
                    z.header,
                    font_size_pt=13.8,
                    color_hex=BG_WHITE,
                    ea_font=FONT_TITLE_CN,
                    latin_font=FONT_TITLE_EN,
                    bold=True,
                    align="left",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )
                _, b_tf = _add_textbox(
                    slide,
                    zone_x + 0.18,
                    zy + hdr_h + 0.06,
                    zone_w - 0.34,
                    zh - hdr_h - 0.12,
                    anchor=MSO_ANCHOR.MIDDLE,
                )
                add_rich_paragraph(
                    b_tf,
                    z.body,
                    font_size_pt=13.0,
                    color_hex=INK_BLACK,
                    align="left",
                    line_spacing=1.34,
                    space_after_pt=0.0,
                    first_paragraph=True,
                )
        else:
            # Default pure JLU Blue-White numbered academic insight cards (no generic traffic-light bars)
            for idx, z in enumerate(zones):
                zy = z_start_y + idx * (zh + z_gap)
                accent = BLUE_CARD_ACCENTS[idx % len(BLUE_CARD_ACCENTS)]
                card_bg = BLUE_CARD_ALT_BG if idx % 2 == 1 else BG_WHITE
                _add_rect(slide, zone_x, zy, zone_w, zh, fill_hex=card_bg, border_hex=BORDER_GRAY, border_pt=1.0)
                _add_rect(slide, zone_x, zy, 0.075, zh, fill_hex=accent)

                # Compact numbered badge ("01", "02", "03") + Source Han Serif SC card title
                head_y = zy + 0.14
                badge_w, badge_h = 0.48, 0.30
                badge = _add_rect(slide, zone_x + 0.20, head_y + 0.02, badge_w, badge_h, fill_hex=BLUE_CARD_BADGE_BG)
                badge.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                badge.text_frame.margin_left = Inches(0.02)
                badge.text_frame.margin_right = Inches(0.02)
                add_rich_paragraph(
                    badge.text_frame,
                    f"{idx + 1:02d}",
                    font_size_pt=11.5,
                    color_hex=JLU_BLUE,
                    latin_font=FONT_BODY_EN,
                    bold=True,
                    align="center",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )
                _, ht_tf = _add_textbox(
                    slide,
                    zone_x + 0.20 + badge_w + 0.10,
                    head_y,
                    zone_w - (0.20 + badge_w + 0.24),
                    0.36,
                    margin_lr=0.02,
                    margin_tb=0.01,
                    anchor=MSO_ANCHOR.MIDDLE,
                )
                add_rich_paragraph(
                    ht_tf,
                    z.header,
                    font_size_pt=14.5,
                    color_hex=JLU_NAVY,
                    ea_font=FONT_TITLE_CN,
                    latin_font=FONT_TITLE_EN,
                    bold=True,
                    align="left",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )

                body_y = head_y + 0.42
                _, b_tf = _add_textbox(
                    slide,
                    zone_x + 0.20,
                    body_y,
                    zone_w - 0.34,
                    max(0.45, zy + zh - body_y - 0.12),
                    margin_lr=0.02,
                    margin_tb=0.02,
                    anchor=MSO_ANCHOR.MIDDLE,
                )
                add_rich_paragraph(
                    b_tf,
                    z.body,
                    font_size_pt=13.2,
                    color_hex=INK_BODY,
                    align="left",
                    line_spacing=1.36,
                    space_after_pt=0.0,
                    first_paragraph=True,
                )

    # ------------------------------------------------------------------
    # v6 Content-Driven Academic Layouts (5 new native editable archetypes)
    # ------------------------------------------------------------------
    def _build_key_claim(self, slide, spec: DeckSpec, s: SlideSpec, left: float, top: float, w: float, h: float) -> None:
        """High-impact single-claim / key-takeaway slide with compact, non-hollow evidence pillars."""
        claim_text = (s.claim or s.message or s.title).strip()
        has_cards = bool(s.takeaways or s.metrics)
        claim_chars = len(strip_emphasis_markup(claim_text))
        claim_sz = 23.0 if claim_chars <= 34 else 20.5
        claim_lines = max(1, math.ceil(claim_chars / (32.0 if claim_sz >= 22.0 else 36.0)))
        prose_chars = len(strip_emphasis_markup(s.prose)) if s.prose else 0
        prose_lines = max(1, math.ceil(prose_chars / 50.0)) if prose_chars else 0

        hero_h = min(
            h * (0.42 if has_cards else 0.62),
            max(1.38, 0.42 + claim_lines * 0.44 + (0.14 + prose_lines * 0.30 if prose_lines else 0.0) + 0.24),
        )

        entries: list[tuple[str, str]] = []
        cards_h = 0.0
        gap_hero_cards = 0.26 if has_cards else 0.0
        if has_cards:
            entries = (
                [(tk.get("label", ""), tk.get("body", "")) for tk in s.takeaways]
                if s.takeaways
                else [(m.title, "\n".join(m.items)) for m in s.metrics]
            )
            n = len(entries)
            gap_x = 0.28
            cw = (w - gap_x * max(n - 1, 0)) / max(n, 1)
            body_cpl = max(10.0, (cw - 0.38) * 4.7)
            max_body_lines = max(
                (
                    sum(max(1, math.ceil(len(strip_emphasis_markup(line)) / body_cpl)) for line in body.splitlines())
                    if body.strip()
                    else 1
                    for _, body in entries
                ),
                default=2,
            )
            cards_h = min(
                h - hero_h - gap_hero_cards - 0.16,
                max(1.38, min(1.96, 0.60 + max_body_lines * 0.32 + 0.30)),
            )

        stack_h = hero_h + gap_hero_cards + cards_h
        hero_y = top + max(0.10, (h - stack_h) / 2.0)

        _add_rect(slide, left, hero_y, w, hero_h, fill_hex=JLU_SOFT_BLUE, border_hex=BORDER_BLUE, border_pt=1.0)
        _add_rect(slide, left, hero_y, 0.10, hero_h, fill_hex=JLU_BLUE)
        _, c_tf = _add_textbox(slide, left + 0.36, hero_y + 0.14, w - 0.66, hero_h - 0.28, anchor=MSO_ANCHOR.MIDDLE)
        add_rich_paragraph(
            c_tf,
            claim_text,
            font_size_pt=claim_sz,
            color_hex=JLU_NAVY,
            ea_font=FONT_TITLE_CN,
            latin_font=FONT_TITLE_EN,
            bold=True,
            align="left",
            line_spacing=1.30,
            space_after_pt=8.0 if s.prose else 0.0,
            first_paragraph=True,
        )
        if s.prose:
            add_rich_paragraph(
                c_tf,
                s.prose,
                font_size_pt=14.0,
                color_hex=INK_BODY,
                align="left",
                line_spacing=1.38,
                space_after_pt=0.0,
            )

        if has_cards:
            cards_top = hero_y + hero_h + gap_hero_cards
            n = len(entries)
            gap_x = 0.28
            cw = (w - gap_x * max(n - 1, 0)) / max(n, 1)
            for idx, (lbl, body) in enumerate(entries):
                cx = left + idx * (cw + gap_x)
                tk_hl = bool(s.takeaways[idx].get("highlight", False)) if s.takeaways and idx < len(s.takeaways) else False
                accent = ACADEMIC_RED if tk_hl else BLUE_CARD_ACCENTS[idx % len(BLUE_CARD_ACCENTS)]
                card_bg = BLUE_CARD_ALT_BG if idx % 2 == 1 else BG_WHITE
                _add_rect(slide, cx, cards_top, cw, cards_h, fill_hex=card_bg, border_hex=BORDER_GRAY, border_pt=1.0)
                _add_rect(slide, cx, cards_top, 0.075, cards_h, fill_hex=accent)
                _, k_tf = _add_textbox(slide, cx + 0.20, cards_top + 0.12, cw - 0.34, cards_h - 0.22, anchor=MSO_ANCHOR.MIDDLE)
                if lbl:
                    add_rich_paragraph(
                        k_tf,
                        lbl,
                        font_size_pt=14.5,
                        color_hex=accent,
                        ea_font=FONT_TITLE_CN,
                        latin_font=FONT_TITLE_EN,
                        bold=True,
                        align="left",
                        space_after_pt=6.0 if body else 0.0,
                        first_paragraph=True,
                    )
                if body:
                    add_rich_paragraph(
                        k_tf,
                        body,
                        font_size_pt=13.2,
                        color_hex=INK_BODY,
                        align="left",
                        line_spacing=1.34,
                        space_after_pt=0.0,
                        first_paragraph=(not lbl),
                    )

    def _build_lit_matrix(self, slide, spec: DeckSpec, s: SlideSpec, left: float, top: float, w: float, h: float) -> None:
        """Literature classification comparison matrix built on native editable three-line table."""
        bar_h = 0.0
        bar_gap = 0.0
        if s.prose:
            bar_h = 0.58 if len(strip_emphasis_markup(s.prose)) <= 70 else 0.76
            bar_gap = 0.22

        if s.table is None:
            if s.prose:
                by = top + (h - bar_h) / 2.0
                _add_rect(slide, left, by, w, bar_h, fill_hex=BG_SUBTLE)
                _add_rect(slide, left, by, 0.065, bar_h, fill_hex=JLU_BLUE)
                _, p_tf = _add_textbox(slide, left + 0.16, by + 0.04, w - 0.26, bar_h - 0.08, anchor=MSO_ANCHOR.MIDDLE)
                add_rich_paragraph(p_tf, s.prose, font_size_pt=13.8, color_hex=INK_BLACK, align="left", line_spacing=1.30, space_after_pt=0.0, first_paragraph=True)
            return

        t_spec = s.table
        n_rows = 1 + len(t_spec.rows)
        n_cols = len(t_spec.headers)
        cap_h = 0.34 if t_spec.caption else 0.0
        note_h = 0.34 if t_spec.note else 0.0
        note_gap = 0.06 if t_spec.note else 0.0
        avail_tbl_h = h - bar_h - bar_gap - cap_h - note_gap - note_h - 0.16
        tbl_h = min(avail_tbl_h, max(2.2, n_rows * 0.56))
        stack_h = bar_h + bar_gap + cap_h + tbl_h + note_gap + note_h
        cur_y = top + max(0.06, (h - stack_h) / 2.0)

        if s.prose:
            _add_rect(slide, left, cur_y, w, bar_h, fill_hex=BG_SUBTLE)
            _add_rect(slide, left, cur_y, 0.065, bar_h, fill_hex=JLU_BLUE)
            _, p_tf = _add_textbox(slide, left + 0.16, cur_y + 0.04, w - 0.26, bar_h - 0.08, anchor=MSO_ANCHOR.MIDDLE)
            add_rich_paragraph(
                p_tf,
                s.prose,
                font_size_pt=13.8,
                color_hex=INK_BLACK,
                align="left",
                line_spacing=1.32,
                space_after_pt=0.0,
                first_paragraph=True,
            )
            cur_y += bar_h + bar_gap

        ty = cur_y + cap_h

        if t_spec.caption:
            _, cap_tf = _add_textbox(slide, left, cur_y, w, cap_h, anchor=MSO_ANCHOR.BOTTOM)
            add_rich_paragraph(
                cap_tf,
                t_spec.caption,
                font_size_pt=12.0,
                color_hex=INK_CAPTION,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="center",
                space_after_pt=2.0,
                first_paragraph=True,
            )

        # Normalize status symbols (✓/✔ in blue, ✗/✘ muted) cleanly while preserving all text
        styled_rows: list[list[str]] = []
        for row in t_spec.rows:
            new_row: list[str] = []
            for cell in row:
                stripped = cell.strip()
                if stripped in ("✓", "✔", "√"):
                    new_row.append("**✓**")
                else:
                    new_row.append(cell)
            styled_rows.append(new_row)

        table_shape = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(ty), Inches(w), Inches(tbl_h))
        style_three_line_table(
            table_shape.table,
            headers=t_spec.headers,
            rows=styled_rows,
            highlight_rows=t_spec.highlight_rows,
            left_align_cols=t_spec.left_align_cols,
            font_size_pt=12.0 if n_rows <= 7 else 11.0,
            header_font_size_pt=12.5,
            col_widths_ratio=t_spec.col_widths_ratio,
            total_width_in=w,
        )
        # Soften '✗' / '—' symbols to muted gray so ✓ patterns pop immediately
        for r_i, row in enumerate(t_spec.rows, 1):
            for c_i, raw_cell in enumerate(row):
                if raw_cell.strip() in ("✗", "✘", "×", "—", "-"):
                    cell = table_shape.table.cell(r_i, c_i)
                    for para in cell.text_frame.paragraphs:
                        for run in para.runs:
                            run.font.color.rgb = _rgb("#94A3B8")

        if t_spec.note:
            _, nt_tf = _add_textbox(slide, left, ty + tbl_h + 0.06, w, note_h)
            add_rich_paragraph(
                nt_tf,
                t_spec.note,
                font_size_pt=11.0,
                color_hex=INK_MUTED,
                align="left",
                space_after_pt=0.0,
                first_paragraph=True,
            )

    def _build_timeline(self, slide, spec: DeckSpec, s: SlideSpec, left: float, top: float, w: float, h: float) -> None:
        """Native editable horizontal research-evolution timeline (2-6 stages, compact vertically-centered cards)."""
        items = s.timeline_items
        n = len(items)
        gap_x = 0.22 if n <= 4 else 0.14
        col_w = (w - gap_x * max(n - 1, 0)) / max(n, 1)

        bar_h = 0.0
        bar_gap = 0.0
        if s.prose:
            bar_h = 0.58 if len(strip_emphasis_markup(s.prose)) <= 70 else 0.74
            bar_gap = 0.28

        avail_h = h - bar_h - bar_gap - 0.16
        detail_cpl = max(9.0, (col_w - 0.26) * 5.0)
        max_detail_lines = max(
            (max(1, math.ceil(len(strip_emphasis_markup(it.detail)) / detail_cpl)) if it.detail else 0 for it in items),
            default=2,
        )
        card_h = min(avail_h - 1.04, max(1.48, min(2.28, 0.62 + max(2, max_detail_lines) * 0.29 + 0.36)))
        tl_h = 1.04 + card_h
        stack_h = bar_h + bar_gap + tl_h
        cur_y = top + max(0.08, (h - stack_h) / 2.0)

        if s.prose:
            _add_rect(slide, left, cur_y, w, bar_h, fill_hex=BG_SUBTLE)
            _add_rect(slide, left, cur_y, 0.065, bar_h, fill_hex=JLU_BLUE)
            _, p_tf = _add_textbox(slide, left + 0.16, cur_y + 0.04, w - 0.26, bar_h - 0.08, anchor=MSO_ANCHOR.MIDDLE)
            add_rich_paragraph(
                p_tf,
                s.prose,
                font_size_pt=13.8,
                color_hex=INK_BLACK,
                align="left",
                line_spacing=1.30,
                space_after_pt=0.0,
                first_paragraph=True,
            )
            cur_y += bar_h + bar_gap

        spine_y = cur_y + 0.68

        # Horizontal timeline spine
        first_cx = left + col_w / 2.0
        last_cx = left + (n - 1) * (col_w + gap_x) + col_w / 2.0
        if last_cx > first_cx:
            _add_rect(slide, first_cx, spine_y - 0.025, last_cx - first_cx, 0.05, fill_hex=BORDER_BLUE)

        card_top = spine_y + 0.36
        for idx, item in enumerate(items):
            cx_left = left + idx * (col_w + gap_x)
            cx_mid = cx_left + col_w / 2.0
            accent = ACADEMIC_RED if item.highlight else JLU_BLUE
            bg = "#FDF2F2" if item.highlight else (JLU_SOFT_BLUE if idx == n - 1 else BG_WHITE)

            # Year badge above spine
            yr_w = min(col_w - 0.08, 1.55)
            yr_box = _add_rect(slide, cx_mid - yr_w / 2.0, cur_y, yr_w, 0.38, fill_hex=accent)
            yr_box.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                yr_box.text_frame,
                item.year,
                font_size_pt=12.5,
                color_hex=BG_WHITE,
                latin_font=FONT_BODY_EN,
                bold=True,
                align="center",
                space_after_pt=0.0,
                first_paragraph=True,
            )

            # Milestone dot on spine + short vertical drop bar
            dot_d = 0.22
            _add_rect(slide, cx_mid - dot_d / 2.0, spine_y - dot_d / 2.0, dot_d, dot_d, fill_hex=accent, shape_type=MSO_SHAPE.OVAL)
            _add_rect(slide, cx_mid - 0.015, spine_y + dot_d / 2.0, 0.03, card_top - (spine_y + dot_d / 2.0), fill_hex=accent)

            # Stage card (compact editable rectangle + title + detail)
            _add_rect(slide, cx_left, card_top, col_w, card_h, fill_hex=bg, border_hex=accent, border_pt=1.05)
            _add_rect(slide, cx_left, card_top, col_w, 0.055, fill_hex=accent)
            _, st_tf = _add_textbox(slide, cx_left + 0.14, card_top + 0.12, col_w - 0.28, card_h - 0.22, anchor=MSO_ANCHOR.MIDDLE)
            add_rich_paragraph(
                st_tf,
                item.title,
                font_size_pt=13.5 if n <= 4 else 12.0,
                color_hex=ACADEMIC_RED if item.highlight else JLU_NAVY,
                ea_font=FONT_TITLE_CN,
                latin_font=FONT_TITLE_EN,
                bold=True,
                align="center",
                line_spacing=1.22,
                space_after_pt=8.0 if item.detail else 0.0,
                first_paragraph=True,
            )
            if item.detail:
                add_rich_paragraph(
                    st_tf,
                    item.detail,
                    font_size_pt=12.0 if n <= 4 else 11.0,
                    color_hex=INK_BODY,
                    align="left",
                    line_spacing=1.34,
                    space_after_pt=0.0,
                )

    def _build_gantt(self, slide, spec: DeckSpec, s: SlideSpec, left: float, top: float, w: float, h: float) -> None:
        """Native editable academic thesis/proposal schedule Gantt chart (vertically centered)."""
        periods = s.gantt_periods
        items = s.gantt_items
        n_per = len(periods)
        n_items = len(items)

        bar_h = 0.0
        bar_gap = 0.0
        if s.prose:
            bar_h = 0.56 if len(strip_emphasis_markup(s.prose)) <= 70 else 0.72
            bar_gap = 0.20

        label_w = min(3.75, w * 0.31)
        grid_x = left + label_w
        grid_w = w - label_w
        col_w = grid_w / max(n_per, 1)
        hdr_h = 0.46
        avail_h = h - bar_h - bar_gap - hdr_h - 0.16
        row_h = min(0.80 if n_items <= 5 else 0.72, avail_h / max(n_items, 1))
        stack_h = bar_h + bar_gap + hdr_h + n_items * row_h
        cur_y = top + max(0.06, (h - stack_h) / 2.0)

        if s.prose:
            _add_rect(slide, left, cur_y, w, bar_h, fill_hex=BG_SUBTLE)
            _add_rect(slide, left, cur_y, 0.065, bar_h, fill_hex=JLU_BLUE)
            _, p_tf = _add_textbox(slide, left + 0.16, cur_y + 0.04, w - 0.26, bar_h - 0.08, anchor=MSO_ANCHOR.MIDDLE)
            add_rich_paragraph(
                p_tf,
                s.prose,
                font_size_pt=13.5,
                color_hex=INK_BLACK,
                align="left",
                line_spacing=1.25,
                space_after_pt=0.0,
                first_paragraph=True,
            )
            cur_y += bar_h + bar_gap

        # Header row: task column + period columns
        hdr_left = _add_rect(slide, left, cur_y, label_w, hdr_h, fill_hex=JLU_BLUE)
        hdr_left.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        add_rich_paragraph(
            hdr_left.text_frame,
            "研究阶段与核心任务",
            font_size_pt=12.5,
            color_hex=BG_WHITE,
            ea_font=FONT_TITLE_CN,
            latin_font=FONT_TITLE_EN,
            bold=True,
            align="center",
            space_after_pt=0.0,
            first_paragraph=True,
        )
        for p_idx, p_lbl in enumerate(periods):
            px = grid_x + p_idx * col_w
            ph = _add_rect(slide, px, cur_y, col_w, hdr_h, fill_hex=JLU_SOFT_BLUE, border_hex=BORDER_GRAY, border_pt=0.6)
            ph.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                ph.text_frame,
                p_lbl,
                font_size_pt=11.5 if n_per <= 8 else 11.0,
                color_hex=JLU_NAVY,
                latin_font=FONT_BODY_EN,
                bold=True,
                align="center",
                space_after_pt=0.0,
                first_paragraph=True,
            )

        rows_top = cur_y + hdr_h
        for idx, gi in enumerate(items):
            ry = rows_top + idx * row_h
            row_bg = BG_SUBTLE if idx % 2 == 1 else BG_WHITE
            _add_rect(slide, left, ry, w, row_h, fill_hex=row_bg, border_hex="#E2E8F0", border_pt=0.5)
            # Subtle vertical period gridlines
            for p_idx in range(1, n_per):
                _add_rect(slide, grid_x + p_idx * col_w, ry, 0.012, row_h, fill_hex="#E2E8F0")

            # Left task label (phase + task)
            _, lt_tf = _add_textbox(slide, left + 0.10, ry + 0.03, label_w - 0.18, row_h - 0.06, anchor=MSO_ANCHOR.MIDDLE)
            label_str = f"**{gi.phase}**  {gi.task}" if gi.phase else gi.task
            add_rich_paragraph(
                lt_tf,
                label_str,
                font_size_pt=11.5 if n_items <= 6 else 11.0,
                color_hex=INK_BLACK,
                align="left",
                line_spacing=1.18,
                space_after_pt=0.0,
                first_paragraph=True,
            )

            # Native schedule bar spanning [start, end] (1-based inclusive)
            bar_x = grid_x + (gi.start - 1) * col_w + 0.06
            bar_w = max(0.30, (gi.end - gi.start + 1) * col_w - 0.12)
            bar_h_in = min(0.36, row_h * 0.56)
            bar_y = ry + (row_h - bar_h_in) / 2.0
            bar_color = ACADEMIC_RED if gi.highlight else JLU_BLUE
            bar = _add_rect(slide, bar_x, bar_y, bar_w, bar_h_in, fill_hex=bar_color)
            if gi.milestone.strip():
                bar.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                bar.text_frame.margin_left = Inches(0.06)
                bar.text_frame.margin_right = Inches(0.06)
                add_rich_paragraph(
                    bar.text_frame,
                    gi.milestone.strip(),
                    font_size_pt=11.0,
                    color_hex=BG_WHITE,
                    bold=True,
                    align="center",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )

    def _build_achievements(self, slide, spec: DeckSpec, s: SlideSpec, left: float, top: float, w: float, h: float) -> None:
        """Native editable academic publications, patents, and awards list for thesis defenses."""
        items = s.achievements
        n = len(items)
        bar_h = 0.0
        bar_gap = 0.0
        if s.prose:
            bar_h = 0.56 if len(strip_emphasis_markup(s.prose)) <= 70 else 0.72
            bar_gap = 0.18

        avail_h = h - bar_h - bar_gap - 0.12
        gap_y = 0.16 if n <= 5 else 0.10
        row_h = min(0.96, (avail_h - gap_y * max(n - 1, 0)) / max(n, 1))
        stack_h = bar_h + bar_gap + n * row_h + max(n - 1, 0) * gap_y
        cur_y = top + max(0.06, (h - stack_h) / 2.0)

        if s.prose:
            _add_rect(slide, left, cur_y, w, bar_h, fill_hex=BG_SUBTLE)
            _add_rect(slide, left, cur_y, 0.065, bar_h, fill_hex=JLU_BLUE)
            _, p_tf = _add_textbox(slide, left + 0.16, cur_y + 0.04, w - 0.26, bar_h - 0.08, anchor=MSO_ANCHOR.MIDDLE)
            add_rich_paragraph(
                p_tf,
                s.prose,
                font_size_pt=13.5,
                color_hex=INK_BLACK,
                align="left",
                line_spacing=1.25,
                space_after_pt=0.0,
                first_paragraph=True,
            )
            cur_y += bar_h + bar_gap

        cat_w = 1.50
        status_w = 1.45

        for idx, ach in enumerate(items):
            ry = cur_y + idx * (row_h + gap_y)
            accent = ACADEMIC_RED if ach.highlight else JLU_BLUE
            row_bg = "#FDF2F2" if ach.highlight else (BG_SUBTLE if idx % 2 == 1 else BG_WHITE)
            _add_rect(slide, left, ry, w, row_h, fill_hex=row_bg, border_hex=BORDER_GRAY, border_pt=0.85)
            _add_rect(slide, left, ry, 0.065, row_h, fill_hex=accent)

            # Category badge
            pill_h = min(0.36, row_h - 0.14)
            pill = _add_rect(slide, left + 0.18, ry + (row_h - pill_h) / 2.0, cat_w, pill_h, fill_hex=accent)
            pill.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
            add_rich_paragraph(
                pill.text_frame,
                ach.category,
                font_size_pt=11.0,
                color_hex=BG_WHITE,
                bold=True,
                align="center",
                space_after_pt=0.0,
                first_paragraph=True,
            )

            # Citation + venue middle block
            cit_x = left + 0.18 + cat_w + 0.18
            cit_w = w - (0.18 + cat_w + 0.18) - (status_w + 0.24 if ach.status else 0.16)
            _, ct_tf = _add_textbox(slide, cit_x, ry + 0.04, cit_w, row_h - 0.08, anchor=MSO_ANCHOR.MIDDLE)
            add_rich_paragraph(
                ct_tf,
                ach.citation,
                font_size_pt=12.5 if n <= 5 else 11.5,
                color_hex=INK_BLACK,
                latin_font=FONT_CITATION_EN,
                bold=ach.highlight,
                align="left",
                line_spacing=1.22,
                space_after_pt=2.0 if ach.venue else 0.0,
                first_paragraph=True,
            )
            if ach.venue:
                add_rich_paragraph(
                    ct_tf,
                    ach.venue,
                    font_size_pt=11.0,
                    color_hex=INK_MUTED,
                    latin_font=FONT_CITATION_EN,
                    align="left",
                    line_spacing=1.15,
                    space_after_pt=0.0,
                )

            if ach.status:
                st_h = min(0.34, row_h - 0.14)
                st_box = _add_rect(
                    slide,
                    left + w - status_w - 0.14,
                    ry + (row_h - st_h) / 2.0,
                    status_w,
                    st_h,
                    fill_hex=JLU_SOFT_BLUE if not ach.highlight else "#FEE2E2",
                )
                st_box.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
                add_rich_paragraph(
                    st_box.text_frame,
                    ach.status,
                    font_size_pt=11.0,
                    color_hex=accent,
                    bold=True,
                    align="center",
                    space_after_pt=0.0,
                    first_paragraph=True,
                )
