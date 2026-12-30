"""Batch OriginPro 2027 chart rendering and editable .opju project generator.

Contract module: defines public dataclasses, errors, and function signatures implemented
for Scheme 1 (Origin 2027 publication-grade JLU Blue-White plotting + 600 DPI PNG + vector SVG
+ unified editable .opju workbook/graph project + SHA-256 provenance manifest).
"""

from __future__ import annotations

import hashlib
import json
import os
import re
import subprocess
import tempfile
from dataclasses import asdict, dataclass, replace
from pathlib import Path

from PIL import Image

from .schema import ChartSpec, chart_data_fingerprint, load_chart_data_file, validate_chart_spec
from .tokens import FIGURE_STYLE, ORIGIN_EXPORT_DPI, ZONE_HIGH_BG, ZONE_LOW_BG, ZONE_MID_BG


class OriginRenderError(RuntimeError):
    """Raised when OriginPro COM automation fails, is unavailable, or times out."""


@dataclass(frozen=True)
class OriginChartJob:
    """Single chart rendering job inside a deck-level Origin batch."""

    key: str  # unique per-deck identifier, e.g. "slide_09" or "slide_14_right"
    slide_no: int  # 1-based slide number
    slot: str  # "primary" | "right"
    spec: ChartSpec
    figsize_in: tuple[float, float] = (6.8, 4.4)
    caption: str = ""


@dataclass(frozen=True)
class OriginChartResult:
    """Rendered output and provenance metadata for one Origin chart."""

    key: str
    slide_no: int
    slot: str
    png_path: Path
    svg_path: Path
    book_name: str
    sheet_name: str
    graph_name: str
    data_sha256: str
    source_file: str = ""
    source_sha256: str = ""
    png_sha256: str = ""
    svg_sha256: str = ""


@dataclass(frozen=True)
class OriginBatchArtifacts:
    """Complete Origin artifacts produced for a compiled presentation."""

    opju_path: Path
    figures_dir: Path
    manifest_path: Path
    charts: dict[str, OriginChartResult]


def find_origin_ticks_out_theme() -> Path | None:
    """Locate Origin's built-in 'Ticks All Out.oth' theme on disk when available."""
    relative = Path("Themes/Graph/Ticks All Out.oth")
    home = os.getenv("ORIGIN_HOME")
    if home and (Path(home) / relative).is_file():
        return Path(home) / relative
    roots = Path(r"C:\Program Files\OriginLab").glob("Origin*")
    versions = sorted(roots, key=lambda p: tuple(map(int, re.findall(r"\d+", p.name))), reverse=True)
    return next((p / relative for p in versions if (p / relative).is_file()), None)


def is_origin_available(*, ignore_env: bool = False) -> bool:
    """Check whether Origin.ApplicationSI COM ProgID is registered and not disabled via JLU_PPT_NO_ORIGIN."""
    if not ignore_env and os.environ.get("JLU_PPT_NO_ORIGIN", "").strip().lower() in {"1", "true", "yes"}:
        return False
    if os.name != "nt":
        return False
    import winreg

    try:
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, "Origin.ApplicationSI"):
            return True
    except OSError:
        return False


def _is_numeric_scalar(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _align_categorical_series(spec: ChartSpec, key: str) -> tuple[list[str] | None, list[dict]]:
    """Map categorical bar/line series strictly by category name so out-of-order series X never swaps values."""
    kind = spec.kind.lower()
    base = spec.x or (spec.series[0].get("x", []) if spec.series else [])
    has_text_x = any(not _is_numeric_scalar(v) for v in base) or any(
        not _is_numeric_scalar(v) for s in spec.series for v in s.get("x", [])
    )
    if kind != "bar" and not (kind == "line" and has_text_x):
        return None, [dict(s) for s in spec.series]

    categories = [str(v) for v in base]
    if len(set(categories)) != len(categories):
        raise OriginRenderError(f"{key}: 分类横轴包含重复类别名 {categories!r}，无法唯一映射数据点")
    cat_index = {name: idx + 1 for idx, name in enumerate(categories)}

    aligned: list[dict] = []
    for s_idx, s in enumerate(spec.series):
        s_copy = dict(s)
        raw_xs = s.get("x", base)
        raw_ys = s["y"]
        labels = [str(v) for v in raw_xs]
        if len(set(labels)) != len(labels):
            raise OriginRenderError(f"{key}: series[{s_idx}] 分类横轴包含重复类别名 {labels!r}")
        unknown = [lbl for lbl in labels if lbl not in cat_index]
        if unknown:
            raise OriginRenderError(
                f"{key}: series[{s_idx}] 包含未出现在共享横轴中的类别 {unknown!r}（共享横轴：{categories!r}）"
            )
        if kind == "bar":
            if len(labels) != len(categories):
                raise OriginRenderError(
                    f"{key}: 柱状图 series[{s_idx}] 类别数 ({len(labels)}) 与共享横轴 ({len(categories)}) 不一致"
                )
            by_cat = dict(zip(labels, raw_ys))
            s_copy["x"] = list(categories)
            s_copy["y"] = [by_cat[c] for c in categories]
        else:
            paired = sorted(((cat_index[lbl], y) for lbl, y in zip(labels, raw_ys)), key=lambda item: item[0])
            s_copy["x"] = [p[0] for p in paired]
            s_copy["y"] = [p[1] for p in paired]
        aligned.append(s_copy)
    return categories, aligned


def _prepare(job):
    spec = job.spec
    if spec.data_file:
        xs, series, digest = load_chart_data_file(
            spec.resolved_data_file or spec.data_file, sheet=spec.sheet, x_col=spec.x_col,
            series_specs=spec.series, kind=spec.kind,
        )
        if spec.source_sha256 and digest != spec.source_sha256:
            raise OriginRenderError(f"{job.key}: 数据源已变化，请重新加载 {spec.data_file}")
        spec = replace(spec, x=spec.x or xs, series=series, source_sha256=digest)
    errors = validate_chart_spec(spec, job.key)
    if errors:
        raise OriginRenderError("\n".join(errors))
    data_fp = chart_data_fingerprint(spec)
    categories, aligned_series = _align_categorical_series(spec, job.key)
    render_spec = replace(spec, series=aligned_series) if categories is not None else spec
    payload = dict(asdict(replace(job, spec=render_spec)), data_sha256=data_fp)
    if categories is not None:
        payload["categories"] = categories
    return payload


def build_origin_batch_python_script(
    jobs: list[OriginChartJob],
    opju_path: Path,
    figures_dir: Path,
    *,
    dpi: int = ORIGIN_EXPORT_DPI,
    ticks_out_theme: Path | None = None,
) -> str:
    """Build a self-contained UTF-8 originpro script rendering all jobs into one .opju + PNG/SVG."""
    payload = dict(
        jobs=[_prepare(job) for job in jobs], project=str(opju_path.resolve()),
        figures=str(figures_dir.resolve()), dpi=dpi, theme=str(ticks_out_theme or ""),
        style=FIGURE_STYLE, fills=dict(low=ZONE_LOW_BG, mid=ZONE_MID_BG, high=ZONE_HIGH_BG),
    )
    return "import json\nconfig = json.loads(" + repr(json.dumps(payload, ensure_ascii=False)) + ")\n" + _ORIGIN_SCRIPT


def build_origin_com_powershell_script(
    py_script: Path,
    before_pids_file: Path,
    pid_file: Path,
) -> str:
    """Build a PID-safe headless PowerShell COM runner for Origin.ApplicationSI."""
    before, owned, script = (str(p.resolve()).replace("'", "''") for p in
                             (before_pids_file, pid_file, py_script))
    return f"""
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$beforePids = @(Get-Process -Name Origin64 -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
Set-Content -LiteralPath '{before}' -Value ($beforePids -join [Environment]::NewLine) -Encoding ASCII
$app = $null
try {{
    $app = New-Object -ComObject Origin.ApplicationSI
    $app.Visible = 0
    $owned = @(Get-CimInstance Win32_Process -Filter "Name='Origin64.exe'" | Where-Object {{
        ($_.ProcessId -notin $beforePids) -and ($_.CommandLine -match '-Embedding|/Automation')
    }})
    if ($owned.Count -eq 1) {{
        Set-Content -LiteralPath '{owned}' -Value $owned[0].ProcessId -Encoding ASCII
    }}
    if (-not $app.Execute('run -pyf "{script}";')) {{ throw 'Origin run -pyf failed' }}
}} finally {{
    if ($null -ne $app) {{ [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }}
}}
"""


def _execute(script, timeout):
    with tempfile.TemporaryDirectory() as tmp:
        folder = Path(tmp)
        py = folder / "render.py"
        report = folder / "result.json"
        owned = folder / "owned.txt"
        py.write_text(script, encoding="utf-8")
        ps = build_origin_com_powershell_script(py, folder / "before.txt", owned)
        try:
            proc = subprocess.run(
                ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                timeout=timeout, capture_output=True, encoding="utf-8", errors="replace",
            )
            log = report.read_text(encoding="utf-8") if report.exists() else ""
            if proc.returncode or not log:
                raise RuntimeError(f"{proc.stderr} {proc.stdout} {log or '未生成 result.json'}")
            result = json.loads(log)
            if "error" in result:
                raise RuntimeError(result["error"])
            return result["charts"]
        except (OSError, ValueError, RuntimeError, subprocess.TimeoutExpired) as exc:
            if owned.is_file():
                pid = owned.read_text(encoding="ascii").strip()
                if pid.isdecimal() and int(pid) > 0:
                    subprocess.run(["taskkill", "/PID", pid, "/F"], capture_output=True)
            reason = f"超时 {timeout}s" if isinstance(exc, subprocess.TimeoutExpired) else str(exc)
            raise OriginRenderError(f"Origin 执行失败：{reason}。请检查 Origin 2027 授权和内置 Python 环境。") from exc


def render_deck_charts_in_origin(
    jobs: list[OriginChartJob],
    opju_path: Path,
    figures_dir: Path,
    manifest_path: Path,
    *,
    dpi: int = ORIGIN_EXPORT_DPI,
    timeout_s: int = 120,
) -> OriginBatchArtifacts:
    """Execute one Origin 2027 batch session to render all jobs and write .opju + manifest."""
    if not is_origin_available():
        raise OriginRenderError("未注册 Origin.ApplicationSI，请安装 Origin 2027 并注册 COM。")
    if not jobs or len({j.key.casefold() for j in jobs}) != len(jobs) or any(
        not j.key or Path(j.key).name != j.key for j in jobs
    ):
        raise OriginRenderError("请提供非空、唯一且不含目录的图表标识。")
    for folder in (figures_dir, opju_path.parent, manifest_path.parent):
        folder.mkdir(parents=True, exist_ok=True)
    script = build_origin_batch_python_script(
        jobs, opju_path, figures_dir, dpi=dpi, ticks_out_theme=find_origin_ticks_out_theme(),
    )
    records = _execute(script, timeout_s)
    charts = {}
    for job in jobs:
        if job.key not in records:
            raise OriginRenderError(f"Origin 缺少 {job.key}，请检查导出日志。")
        row = records[job.key]
        charts[job.key] = OriginChartResult(
            **dict(row, png_path=Path(row["png_path"]), svg_path=Path(row["svg_path"]))
        )
    for path in [opju_path, *(p for c in charts.values() for p in (c.png_path, c.svg_path))]:
        if not path.is_file() or not path.stat().st_size:
            raise OriginRenderError(f"Origin 未生成有效文件 {path}，请检查导出目录和权限。")
    # Origin exports the requested pixels but tags PNGs with its default 300 DPI.
    for chart in charts.values():
        with Image.open(chart.png_path) as png:
            if tuple(round(d) for d in png.info.get("dpi", ())) != (dpi, dpi):
                png.load()
                png.save(chart.png_path, dpi=(dpi, dpi))
    opju_sha256 = hashlib.sha256(opju_path.read_bytes()).hexdigest()
    final_charts: dict[str, OriginChartResult] = {}
    for key, chart in charts.items():
        png_sha = hashlib.sha256(chart.png_path.read_bytes()).hexdigest()
        svg_sha = hashlib.sha256(chart.svg_path.read_bytes()).hexdigest()
        records[key]["png_sha256"] = png_sha
        records[key]["svg_sha256"] = svg_sha
        final_charts[key] = replace(chart, png_sha256=png_sha, svg_sha256=svg_sha)
    manifest = dict(version=1, engine="origin", dpi=dpi, opju_path=opju_path, opju_sha256=opju_sha256,
                    figures_dir=figures_dir, charts=records)
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
    return OriginBatchArtifacts(opju_path, figures_dir, manifest_path, final_charts)


def render_single_chart_in_origin(
    spec: ChartSpec,
    out_png: Path,
    *,
    opju_path: Path | None = None,
    dpi: int = ORIGIN_EXPORT_DPI,
    timeout_s: int = 90,
) -> OriginChartResult:
    """Render one ChartSpec via Origin 2027 into out_png (+ sibling .svg and optional .opju)."""
    job = OriginChartJob(out_png.stem, 1, "primary", spec, tuple(spec.figsize or (6.8, 4.4)))
    batch = render_deck_charts_in_origin(
        [job], opju_path or out_png.with_suffix(".opju"), out_png.parent,
        out_png.with_suffix(".manifest.json"), dpi=dpi, timeout_s=timeout_s,
    )
    return batch.charts[job.key]


# Runs in Origin's embedded interpreter. Keep data out of executable LabTalk commands.
_ORIGIN_SCRIPT = r'''
from pathlib import Path
import traceback

style = config["style"]


def axes(gl, right, dual):
    left, width = (14, 71) if dual else (15, 81)
    gl.lt_exec(f"layer.unit = 0; layer.left = {left}; layer.top = 15; layer.width = {width}; layer.height = 67; layer.showframe = 0;")
    if right:
        gl.lt_exec("""
            layer.x.showAxes = 0; layer.y.showAxes = 2;
            layer.y2.color = color(17,24,39); layer.y2.thickness = 1.25;
            layer.y2.minorTicks = 0; layer.y2.label.font = font("IBM Plex Sans");
            layer.y2.label.pt = 11.5; layer.y2.label.color = color(17,24,39);
            yr.font = font("Noto Sans SC"); yr.fsize = 13; yr.color = color(17,24,39);
        """)
        return
    gl.lt_exec("""
        layer.x.showAxes = 1; layer.y.showAxes = 1;
        layer.x.thickness = 1.25; layer.y.thickness = 1.25;
        layer.x.color = color(17, 24, 39); layer.y.color = color(17, 24, 39);
        layer.x.minorTicks = 0; layer.y.minorTicks = 0;
        layer.x.tickLength = 4.5; layer.y.tickLength = 4.5;
        layer.y.showGrids = 1; layer.y.grid.majorColor = color(226, 232, 240);
        layer.y.grid.majorType = 2; layer.y.grid.majorWidth = 0.75;
        layer.y.grid.behind = 1; layer.x.showGrids = 0;
        layer.x.label.font = font("IBM Plex Sans"); layer.y.label.font = font("IBM Plex Sans");
        layer.x.label.pt = 12; layer.y.label.pt = 12;
        layer.x.label.color = color(17,24,39); layer.y.label.color = color(17,24,39);
        xb.font = font("Noto Sans SC"); yl.font = font("Noto Sans SC");
        xb.fsize = 13.5; yl.fsize = 13.5;
        xb.color = color(17,24,39); yl.color = color(17,24,39);
    """)


def label(gl, text, x, y, size, color="#111827", number=False):
    obj = gl.add_label(f"\\b({text})" if number else str(text), x, y)
    font = "IBM Plex Sans" if number else "Noto Sans SC"
    obj.set_float("fsize", size)
    obj.set_int("color", op.ocolor(color))
    obj.set_int("font", int(op.lt_float(f'font("{font}")')))
    obj.set_float("x", x)
    obj.set_float("y", y)


def render(job):
    ch = job["spec"]
    kind = ch["kind"].lower()
    series = ch["series"]
    n = len(series)
    bar = kind == "bar"
    dual = bool(ch["ylabel_right"] or ch["ylim_right"] or any(s.get("axis") == "right" for s in series))
    template = {"bar": "column", "hist_fit": "column", "scatter": "scatter",
                "line": "line", "multi_zone": "line"}[kind]
    book = op.new_book("w")
    w = book[0]
    source = ch["data_file"] or "inline YAML"
    comment = f"Source: {source} | Data-SHA256: {job['data_sha256'][:16]}"
    columns, plots, values = [], [], []
    categories = job.get("categories")
    base = categories if categories is not None else (ch["x"] or series[0]["x"])
    categorical = categories is not None
    ys = [y for s in series if s.get("axis") != "right" for y in s["y"]]
    lo, hi = min(ys + [0]), max(ys + [0])
    padding = (hi-lo or 1) * .14
    if ch["ylim"]:
        lo, hi = ch["ylim"]
    elif bar:
        lo, hi = lo-padding if lo < 0 else 0, hi+padding if hi >= 0 else 0
    elif ch["zones"]:
        hi += padding

    for zone in ch["zones"]:
        columns.extend([([zone["x0"], zone["x1"]], "X"), ([hi, hi], zone.get("label", "Zone"))])
    for i, s in enumerate(series):
        xs, yy = s.get("x", base), s["y"]
        color = s.get("color", style["series_palette"][i % len(style["series_palette"])])
        if bar:
            xs = [k+1 + (j-(n-1)/2)*.8/n for k in range(len(base)) for j in range(n)]
            yy = [y if j == i else float("nan") for y in yy for j in range(n)]
            if s.get("show_values", True):
                values.extend(zip(xs[i::n], s["y"]))
            typ = "c"
        elif kind == "hist_fit":
            typ = {"bar": "c", "line": "l", "scatter": "s"}[s.get("type", "bar")]
        elif kind == "scatter":
            typ = "s" if str(s.get("linestyle", "none")).lower() == "none" else "y"
        else:
            typ = "y"
        colors = s.get("colors", color)
        # Separate sparse plots retain precise column colors without grouping.
        if isinstance(colors, list):
            if len(colors) != len(yy):
                raise ValueError("hist_fit colors length mismatch")
            groups = [(c, [v if a == c else float("nan") for v,a in zip(yy,colors)]) for c in dict.fromkeys(colors)]
        else:
            groups = [(colors, yy)]
        for j, (shade, data) in enumerate(groups):
            plots.append((len(columns), i, s, typ, shade, j == 0))
            columns.extend([(xs, ch["xlabel"]), (data, s.get("label", ch["ylabel"]))])
    pairs = len(columns)//2
    if categorical:
        columns.append(([str(v) for v in base], "Category"))
    w.cols = len(columns)
    for idx, (data, name) in enumerate(columns):
        w.from_list(idx, data, lname=name, comments=comment)
    w.cols_axis("XY" * pairs, 0, pairs*2-1)

    g = op.new_graph(template="doubley" if dual else template)
    gl1 = g[0]
    gl2 = g[1] if dual else None
    w_in, h_in = job["figsize_in"]
    width, height = int(round(w_in * 600)), int(round(h_in * 600))
    g.lt_exec(f"page.width = {width}; page.height = {height}; page.aa = 1;")
    if config["theme"]:
        g.lt_exec(f'themeApply2g theme:="{config["theme"]}";')
    for k, zone in enumerate(ch["zones"]):
        p = gl1.add_plot(w, k*2+1, k*2, type="l")
        p.set_cmd("-w 0")
        p.set_fill_area(op.ocolor(config["fills"][zone.get("level", "mid")]), 1)
        p.transparency = 30

    counts, legend = [len(ch["zones"]), 0], []
    for col, i, s, typ, color, first in plots:
        right = s.get("axis") == "right"
        gl = gl2 if right else gl1
        p = gl.add_plot(w, col+1, col, type=typ)
        p.color = color
        if typ in ("l", "y"):
            default_dash = 0 if kind == "hist_fit" else (i % 4)
            dash = {"-":0, "--":1, "-.":2, ":":3}.get(s.get("linestyle"), default_dash)
            lw = style["baseline_linewidth" if i else "hero_linewidth"]
            # LabTalk widths use 1/500 pt.
            p.set_cmd(f"-d {dash}", f"-w {round(lw*500)}")
        if typ in ("s", "y"):
            marker = {"o":2, "s":1, "^":3, "D":5}.get(s.get("marker"), (2,1,3,5)[i%4])
            p.set_cmd(f"-k {marker}", "-kf 0")
            p.symbol_size = style["marker_size"]
            p.set_cmd(f"-cl {op.ocolor(color)}", f"-c {op.ocolor(color)}")
        counts[right] += 1
        if first and s.get("label"):
            ref = f"{int(right)+1}.{counts[right]}" if dual else str(counts[right])
            legend.append(f"\\l({ref}) " + s["label"])

    gl1.rescale()
    gl1.axis("x").title = ch["xlabel"]
    gl1.axis("y").title = ch["ylabel"]
    axes(gl1, False, dual)
    if dual:
        gl2.rescale()
        gl2.axis("y2").title = ch["ylabel_right"]
        axes(gl2, True, True)
        if ch["ylim_right"]:
            gl2.set_ylim(*ch["ylim_right"])
        gl2.lt_exec("label -r legend;")
    if bar or ch["ylim"] or ch["zones"]:
        gl1.set_ylim(lo, hi)
    if categorical:
        gl1.set_xlim(.5, len(base)+.5, 1)
        letter, num = "", len(columns)
        while num:
            num, digit = divmod(num-1, 26)
            letter = chr(65+digit) + letter
        gl1.lt_exec(f'layer.x.label.type = 2; layer.x.label.dataset$ = "[{book.name}]{w.name}!{letter}"; layer.x.label.rotate = 0;')
    if bar:
        if lo < 0:
            gl1.add_line(.5, 0, len(base)+.5, 0)
        for x, y in values:
            text = f"{y:g}"
            size = min(11, w_in*72*.8*.81/(len(base)*n*.65*len(text)))
            label(gl1, text, x, y + (.04 if y >= 0 else -.04)*(hi-lo), size, number=True)
    for zone in ch["zones"]:
        if zone.get("label"):
            label(gl1, zone["label"], (zone["x0"]+zone["x1"])/2, hi-.038*(hi-lo), 10.5, zone.get("label_color", "#111827"))
    x_from, x_to = op.lt_float("layer.x.from"), op.lt_float("layer.x.to")
    x_span = abs(x_to - x_from) or 1.0
    for ann in ch["annotations"]:
        if ann.get("xy"):
            ax, ay = ann.get("xytext", ann["xy"])
            ha = str(ann.get("ha", "center")).lower()
            if ha == "right":
                ax = float(ax) - min(0.18, len(str(ann["text"])) * 0.008) * x_span
            elif ha == "left":
                ax = float(ax) + min(0.18, len(str(ann["text"])) * 0.008) * x_span
            if abs(float(ay) - float(ann["xy"][1])) < 0.015 * (hi - lo):
                ay = float(ay) + 0.028 * (hi - lo)
            label(gl1, ann["text"], ax, ay, ann.get("fontsize", 11), ann.get("color", "#144399"))
    if ch["title"]:
        g.lname = ch["title"]
    if legend:
        gl1.lt_exec("legend -r;")
        gl1.label("legend").text = "     ".join(legend)
        gl1.lt_exec('legend.background = 0; legend.font = font("Noto Sans SC"); legend.fsize = 10.8; legend.x = (layer.x.from+layer.x.to)/2; legend.y = layer.y.to + (layer.y.to-layer.y.from)*0.10;')
    else:
        gl1.lt_exec("label -r legend;")
    key = job["key"]
    png = Path(config["figures"]) / (key + ".png")
    svg = Path(config["figures"]) / (key + ".svg")
    if not g.save_fig(str(png), width=int(round(w_in * config["dpi"]))) or not g.save_fig(str(svg)):
        raise RuntimeError(f"Export failed: {key}")
    return dict(key=key, slide_no=job["slide_no"], slot=job["slot"], png_path=str(png),
                svg_path=str(svg), book_name=book.name, sheet_name=w.name, graph_name=g.name,
                data_sha256=job["data_sha256"], source_file=ch["data_file"], source_sha256=ch["source_sha256"])


try:
    import originpro as op
    op.new()
    charts = {job["key"]: render(job) for job in config["jobs"]}
    if not op.save(config["project"]):
        raise RuntimeError("Could not save " + config["project"])
    # Release Origin's file handle on the saved .opju so callers can immediately move/clean staging files.
    op.new()
    result = dict(charts=charts)
except Exception:
    result = dict(error=traceback.format_exc())
Path(__file__).with_name("result.json").write_text(json.dumps(result), encoding="utf-8")
'''
