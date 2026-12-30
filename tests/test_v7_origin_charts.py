"""Real Origin export and offline contract checks."""

import hashlib
import json
from pathlib import Path
import subprocess
from xml.etree import ElementTree

import pytest
from PIL import Image

from jlu_ppt import origin_charts as oc
from jlu_ppt.schema import (
    ChartSpec, chart_data_fingerprint, load_chart_data_file,
    should_use_native_chart, should_use_origin_chart,
)


def jobs(tmp_path):
    path = tmp_path / "原始数据.csv"
    path.write_text("时间,负载\n1,10\n2,15\n3,13\n", encoding="utf-8")
    x, series, sha = load_chart_data_file(path)
    specs = [
        ChartSpec("line", x=x, series=series, data_file=path.name, resolved_data_file=str(path),
                  source_sha256=sha, xlabel="时间 (h)", ylabel="负载 (kW)",
                  annotations=[dict(text='θ "α" ρ/π', xy=[1.4, 14.5])]),
        ChartSpec("bar", x=[f"CS{i}" for i in range(1, 7)],
                  series=[dict(y=[1, -2, 3, 2, 4, 5], label="甲"),
                          dict(y=[3, 2, -1, 4, 2, 6], label="乙")]),
        ChartSpec("scatter", series=[dict(x=[1, 2, 3], y=[3, 5, 4]),
                                     dict(x=[1, 3, 5], y=[4, 2, 3], linestyle="--")]),
        ChartSpec("multi_zone", x=x, ylim=[0, 8], ylim_right=[0, 100], ylabel_right="概率 (%)",
                  series=[dict(y=[1, 2, 4], label="需求"), dict(y=[30, 50, 70], axis="right", label="概率")],
                  zones=[dict(x0=1, x1=2, level="low", label="低压"), dict(x0=2, x1=3, level="high", label="高压")]),
        ChartSpec("hist_fit", x=x, series=[dict(type="bar", y=[2, 4, 2], colors=["#144399", "#C00000", "#144399"]),
                                          dict(type="line", y=[2, 5, 2]), dict(type="scatter", y=[1, 3, 1])]),
    ]
    return [oc.OriginChartJob(s.kind, i, "primary", s) for i, s in enumerate(specs, 1)]


@pytest.mark.skipif(not oc.is_origin_available(), reason="Origin COM unavailable")
def test_origin_2027_batch(tmp_path):
    batch = jobs(tmp_path)
    out = oc.render_deck_charts_in_origin(batch, tmp_path / "数据.opju", tmp_path / "figures", tmp_path / "manifest.json")
    assert out.opju_path.stat().st_size
    manifest = json.loads(out.manifest_path.read_text(encoding="utf-8"))
    assert manifest["engine"] == "origin" and manifest["dpi"] == 600
    assert len(out.charts) == len(manifest["charts"]) == 5
    for job in batch:
        item = out.charts[job.key]
        row = manifest["charts"][job.key]
        assert row["data_sha256"] == item.data_sha256 == chart_data_fingerprint(job.spec)
        assert row["source_sha256"] == item.source_sha256 == job.spec.source_sha256
        assert row["source_file"] == job.spec.data_file
        assert item.book_name and item.sheet_name and item.graph_name
        with Image.open(item.png_path) as im:
            assert im.format == "PNG" and im.width == round(job.figsize_in[0]*600) >= 3000
            assert im.info["dpi"] == pytest.approx((600, 600), abs=.01)
            im.verify()
        assert ElementTree.parse(item.svg_path).getroot().tag.endswith("svg")
    # Origin must release its OS file handle on the saved .opju immediately (no WinError 32 lock).
    moved = tmp_path / "released.opju"
    out.opju_path.replace(moved)
    assert moved.is_file() and moved.stat().st_size > 0


@pytest.mark.parametrize("ext", ["csv", "tsv", "xlsx"])
def test_external_sources(tmp_path, ext):
    path = tmp_path / ("试验." + ext)
    rows = [["时间", "采样点", "功率"], [1, 3, 11], [2, 6, 10]]
    if ext == "xlsx":
        import xlsxwriter
        with xlsxwriter.Workbook(str(path)) as book:
            book.add_worksheet("说明").write(0, 0, "说明")
            sheet = book.add_worksheet("实测")
            for i, row in enumerate(rows):
                sheet.write_row(i, 0, row)
    else:
        sep = "," if ext == "csv" else "\t"
        path.write_text("\n".join(sep.join(map(str, row)) for row in rows), encoding="utf-8-sig")
    x, series, digest = load_chart_data_file(
        path, sheet="实测", x_col="时间", series_specs=[dict(x_col="采样点", y_col="功率")],
    )
    assert x == [1, 2]
    assert series[0]["x"] == [3, 6] and series[0]["y"] == [11, 10]
    assert series[0]["label"] == "功率"
    assert digest == hashlib.sha256(path.read_bytes()).hexdigest()
    spec = ChartSpec("scatter", x=x, series=series)
    sha = chart_data_fingerprint(spec)
    spec.series[0]["color"] = "#FFFFFF"
    assert sha == chart_data_fingerprint(spec)
    spec.series[0]["y"][0] += 1
    assert sha != chart_data_fingerprint(spec)
    if ext == "xlsx":
        with pytest.raises(ValueError, match="工作表"):
            load_chart_data_file(path, sheet="未知")


def test_source_errors(tmp_path):
    path = tmp_path / "input.csv"
    with pytest.raises(FileNotFoundError):
        load_chart_data_file(path)
    path.write_text("时间,功率\n1,未知\n", encoding="utf-8")
    for opts in ({"x_col": "无"}, {"series_specs": [{"x_col": "无"}]},
                 {"series_specs": [{"y_col": "无"}]}, {}):
        with pytest.raises(ValueError):
            load_chart_data_file(path, **opts)
    batch = jobs(tmp_path)
    Path(batch[0].spec.resolved_data_file).write_text("时间,负载\n1,3\n", encoding="utf-8")
    with pytest.raises(oc.OriginRenderError, match="数据源"):
        oc.build_origin_batch_python_script(batch, tmp_path / "p.opju", tmp_path)


@pytest.mark.parametrize("mode", ["auto", "origin", "native", "image"])
def test_routes(mode):
    spec = ChartSpec("bar", x=["A"], series=[dict(y=[1])], render_mode=mode)
    assert should_use_origin_chart(spec) == (mode in ("auto", "origin"))
    assert should_use_native_chart(spec) == (mode == "native")


def test_python_payload(tmp_path):
    batch = jobs(tmp_path)
    tricky = "中文 ' \" \\ θ/α/ρ/π\n"
    batch[0].spec.ylabel = tricky
    script = oc.build_origin_batch_python_script(batch, tmp_path / "p.opju", tmp_path)
    compile(script, "render.py", "exec")
    import ast
    payload = json.loads(ast.literal_eval(ast.parse(script).body[1].value.args[0]))
    assert payload["jobs"][0]["spec"]["ylabel"] == tricky
    assert {j["spec"]["kind"] for j in payload["jobs"]} == {"line", "scatter", "bar", "hist_fit", "multi_zone"}
    for token in ("doubley", "layer.x.label.type = 2", "layer.showframe = 0", "layer.unit = 0",
                  "set_fill_area", "Data-SHA256", "label.dataset$", "themeApply2g"):
        assert token in script
    render_body = script.split("def render(job):", 1)[1].split("try:", 1)[0]
    assert "op.new()" not in render_body
    assert script.index("op.new()") < script.index("op.save(config[\"project\"])") < script.rindex("op.new()")
    assert all(t not in script for t in ("gl.group", "-cf ", "layer.x.majorTicks", "layer.unit = 2"))
    batch[1].spec.series[0]["y"] = []
    with pytest.raises(oc.OriginRenderError, match="length mismatch"):
        oc.build_origin_batch_python_script(batch, tmp_path / "p.opju", tmp_path)


def test_theme_env(tmp_path, monkeypatch):
    theme = tmp_path / "Themes/Graph/Ticks All Out.oth"
    theme.parent.mkdir(parents=True)
    theme.touch()
    monkeypatch.setenv("ORIGIN_HOME", str(tmp_path))
    assert oc.find_origin_ticks_out_theme() == theme


def test_com_ownership(tmp_path):
    ps = oc.build_origin_com_powershell_script(tmp_path / "测'试.py", tmp_path / "before", tmp_path / "owned")
    assert ps.index("Get-Process") < ps.index("New-Object -ComObject Origin.ApplicationSI")
    assert ps.index("-notin $beforePids") < ps.index("$owned.Count -eq 1") < ps.index("owned'")
    assert "-Embedding|/Automation" in ps and "测''试.py" in ps
    assert ps.index("run -pyf") < ps.index("finally") < ps.index("FinalReleaseComObject")
    assert "Stop-Process" not in ps and ".Exit(" not in ps


def test_no_com(monkeypatch, tmp_path):
    monkeypatch.setattr(oc, "is_origin_available", lambda: False)
    with pytest.raises(oc.OriginRenderError, match="Origin.ApplicationSI"):
        oc.render_single_chart_in_origin(jobs(tmp_path)[1].spec, tmp_path / "test.png")


@pytest.mark.parametrize("mode", ["timeout", "unowned", "traceback", "com"])
def test_failure_cleanup(tmp_path, monkeypatch, mode):
    monkeypatch.setattr(oc, "is_origin_available", lambda: True)
    killed = []

    def runner(py, before, owned):
        if mode != "unowned":
            owned.write_text("5678\n", encoding="ascii")
        if mode == "traceback":
            py.with_name("result.json").write_text(json.dumps({"error": "Traceback: 数据错误"}), encoding="utf-8")
        return "runner"

    def run(cmd, **kwargs):
        if cmd[0] == "taskkill":
            killed.append(cmd)
        elif mode in ("timeout", "unowned"):
            raise subprocess.TimeoutExpired(cmd, 3)
        return subprocess.CompletedProcess(cmd, int(mode == "com"), "", "COM error")

    monkeypatch.setattr(oc, "build_origin_com_powershell_script", runner)
    monkeypatch.setattr(oc.subprocess, "run", run)
    expected = {"com": "COM error", "traceback": "数据错误"}.get(mode, "超时")
    with pytest.raises(oc.OriginRenderError, match=expected):
        oc.render_single_chart_in_origin(jobs(tmp_path)[1].spec, tmp_path / "test.png")
    assert killed == ([] if mode == "unowned" else [["taskkill", "/PID", "5678", "/F"]])
    assert not (tmp_path / "test.manifest.json").exists()


@pytest.mark.parametrize("empty", ["opju", "png", "svg"])
def test_incomplete_exports_never_get_manifest(tmp_path, monkeypatch, empty):
    monkeypatch.setattr(oc, "is_origin_available", lambda: True)
    spec = jobs(tmp_path)[1].spec

    def incomplete(script, timeout):
        for ext in ("png", "svg", "opju"):
            (tmp_path / f"chart.{ext}").write_bytes(b"" if ext == empty else b"data")
        return {"chart": dict(key="chart", slide_no=1, slot="primary",
                              png_path=str(tmp_path / "chart.png"), svg_path=str(tmp_path / "chart.svg"),
                              book_name="Book1", sheet_name="Sheet1", graph_name="Graph1",
                              data_sha256=chart_data_fingerprint(spec))}

    monkeypatch.setattr(oc, "_execute", incomplete)
    with pytest.raises(oc.OriginRenderError, match=f"chart.{empty}"):
        oc.render_single_chart_in_origin(spec, tmp_path / "chart.png")
    assert not (tmp_path / "chart.manifest.json").exists()


def test_data_file_row_pairing_dup_headers_inf_and_framework_mode(tmp_path):
    """Verify strict row pairing, duplicate header rejection, finite-number checks, and framework_render_mode scope."""
    from jlu_ppt.schema import DeckMeta, DeckSpec, SlideSpec

    # 1. Staggered missing cells [(1,10), (2,""), ("",30), (4,40)] MUST NOT fabricate (2,30)
    staggered = tmp_path / "staggered.csv"
    staggered.write_text("X,Y\n1,10\n2,\n,30\n4,40\n", encoding="utf-8")
    with pytest.raises(ValueError, match="缺失配对"):
        load_chart_data_file(staggered)

    # 2. Duplicate column headers x,y,y MUST be rejected instead of silently overwriting
    dup_hdr = tmp_path / "dup.csv"
    dup_hdr.write_text("x,y,y\n1,10,99\n2,20,88\n", encoding="utf-8")
    with pytest.raises(ValueError, match="重复表头"):
        load_chart_data_file(dup_hdr)

    # 3. Inf / -Inf / overflow 1e999 MUST be rejected
    for bad_val in ("inf", "-inf", "1e999", "NaN"):
        bad_num = tmp_path / f"bad_{bad_val}.csv"
        bad_num.write_text(f"x,y\n1,{bad_val}\n", encoding="utf-8")
        with pytest.raises(ValueError, match="有限数值"):
            load_chart_data_file(bad_num)

    # 4. Non-data framework_render_mode must NOT accept 'origin'
    bad_fw = DeckSpec(
        DeckMeta("测试"),
        ["一"],
        [SlideSpec("s1", "framework", title="路线", section_index=0, framework_render_mode="origin")],
    )
    assert any("framework_render_mode" in e for e in bad_fw.validate())


def test_categorical_line_alignment_by_category_name(tmp_path):
    """Verify categorical line/bar plots map strictly by category name rather than raw array position."""
    import ast

    swapped = ChartSpec(
        "line",
        xlabel="方案",
        ylabel="指标",
        x=["A", "B"],
        series=[{"label": "实测", "x": ["B", "A"], "y": [20, 10]}],
    )
    script = oc.build_origin_batch_python_script(
        [oc.OriginChartJob("cat_line", 1, "primary", swapped)],
        tmp_path / "p.opju",
        tmp_path,
    )
    payload = json.loads(ast.literal_eval(ast.parse(script).body[1].value.args[0]))
    job_payload = payload["jobs"][0]
    assert job_payload["categories"] == ["A", "B"]
    assert job_payload["spec"]["series"][0]["x"] == [1, 2]
    assert job_payload["spec"]["series"][0]["y"] == [10, 20]

    # Unknown category in series must be rejected before plotting
    unknown_cat = ChartSpec(
        "line",
        xlabel="方案",
        ylabel="指标",
        x=["A", "B"],
        series=[{"label": "错类", "x": ["A", "C"], "y": [10, 30]}],
    )
    with pytest.raises(oc.OriginRenderError, match="未出现在共享横轴中"):
        oc.build_origin_batch_python_script(
            [oc.OriginChartJob("bad_cat", 1, "primary", unknown_cat)],
            tmp_path / "p.opju",
            tmp_path,
        )

    # Duplicate category label must be rejected
    dup_cat = ChartSpec(
        "bar",
        xlabel="方案",
        ylabel="指标",
        x=["A", "A"],
        series=[{"label": "重名", "y": [10, 20]}],
    )
    with pytest.raises(oc.OriginRenderError, match="重复类别名"):
        oc.build_origin_batch_python_script(
            [oc.OriginChartJob("dup_cat", 1, "primary", dup_cat)],
            tmp_path / "p.opju",
            tmp_path,
        )
