"""Guard tests for staged CLI publishing, safe COM rendering, contact sheets, and bar charts."""

from __future__ import annotations

import pathlib
import subprocess
import textwrap

import matplotlib
import matplotlib.pyplot as plt
import pytest
from PIL import Image

from jlu_ppt import cli, renderer
from jlu_ppt.charts import render_chart
from jlu_ppt.schema import ChartSpec


def _make_dummy_png(path: pathlib.Path, color: tuple[int, int, int]) -> pathlib.Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    Image.new("RGB", (160, 90), color).save(path)
    return path


def test_render_failure_preserves_existing_and_unmanaged_files(tmp_path: pathlib.Path, monkeypatch) -> None:
    fake_pptx = tmp_path / "deck.pptx"
    fake_pptx.write_bytes(b"pptx-placeholder")
    out_dir = tmp_path / "rendered"
    existing_slide = _make_dummy_png(out_dir / "slide_01.png", (10, 20, 30))
    user_png = _make_dummy_png(out_dir / "slide_user_note.png", (40, 50, 60))
    old_bytes = existing_slide.read_bytes()
    user_bytes = user_png.read_bytes()

    def _fail_run(*_args, **_kwargs):
        return subprocess.CompletedProcess(args=[], returncode=1, stdout="", stderr="COM failed")

    monkeypatch.setattr(renderer.subprocess, "run", _fail_run)
    with pytest.raises(renderer.RenderError, match="COM render failed"):
        renderer.render_pptx_to_pngs(fake_pptx, out_dir)

    assert existing_slide.read_bytes() == old_bytes
    assert user_png.read_bytes() == user_bytes


def test_com_script_guards_quit_and_timeout_kills_owned_pids_only(tmp_path: pathlib.Path, monkeypatch) -> None:
    script = renderer._build_com_powershell_script(
        tmp_path / "a.pptx",
        tmp_path / "stage",
        tmp_path / "before_pids.txt",
        tmp_path / "pids.txt",
        width=1920,
        height=1080,
    )
    assert "GetWindowThreadProcessId" in script
    assert "$app.HWND" in script
    assert "$beforePids" in script
    assert "$hadExistingDocs" in script
    assert "/Automation|-Embedding|/Embedding" in script
    assert "if ($ownsInstance -and ($remaining -eq 0))" in script

    # Case 1: pid_file written after confirmed exclusive ownership -> kills ONLY that PID
    killed: list[list[str]] = []

    def _fake_run_confirmed(cmd, **_kwargs):
        if cmd[0] == "powershell":
            actual_pid_file = pathlib.Path(cmd[-1].split("$pidFile = '")[1].split("'")[0])
            actual_pid_file.write_text("42424\n", encoding="ascii")
            raise subprocess.TimeoutExpired(cmd=cmd, timeout=5)
        killed.append(list(cmd))
        return subprocess.CompletedProcess(args=cmd, returncode=0, stdout="", stderr="")

    monkeypatch.setattr(renderer.subprocess, "run", _fake_run_confirmed)
    fake_pptx = tmp_path / "deck.pptx"
    fake_pptx.write_bytes(b"dummy")
    with pytest.raises(renderer.RenderError, match="timed out"):
        renderer.render_pptx_to_pngs(fake_pptx, tmp_path / "out", timeout_sec=5)
    assert killed == [["taskkill", "/PID", "42424", "/T", "/F"]]

    # Case 2: startup-phase hang before pid_file written -> never guess-kills any external Office process
    killed.clear()

    def _fake_run_startup_hang(cmd, **_kwargs):
        if cmd[0] == "powershell" and "$beforeFile = '" in cmd[-1]:
            actual_before = pathlib.Path(cmd[-1].split("$beforeFile = '")[1].split("'")[0])
            actual_before.write_text("", encoding="ascii")
            raise subprocess.TimeoutExpired(cmd=cmd, timeout=5)
        killed.append(list(cmd))
        return subprocess.CompletedProcess(args=cmd, returncode=0, stdout="", stderr="")

    monkeypatch.setattr(renderer.subprocess, "run", _fake_run_startup_hang)
    with pytest.raises(renderer.RenderError, match="timed out"):
        renderer.render_pptx_to_pngs(fake_pptx, tmp_path / "out2", timeout_sec=5)
    assert killed == []

    # Case 3: startup-phase hang when user already had Office running -> NEVER kills any PID
    killed.clear()

    def _fake_run_existing_office(cmd, **_kwargs):
        if cmd[0] == "powershell" and "$beforeFile = '" in cmd[-1]:
            actual_before = pathlib.Path(cmd[-1].split("$beforeFile = '")[1].split("'")[0])
            actual_before.write_text("9999\n", encoding="ascii")
            raise subprocess.TimeoutExpired(cmd=cmd, timeout=5)
        killed.append(list(cmd))
        return subprocess.CompletedProcess(args=cmd, returncode=0, stdout="", stderr="")

    monkeypatch.setattr(renderer.subprocess, "run", _fake_run_existing_office)
    with pytest.raises(renderer.RenderError, match="timed out"):
        renderer.render_pptx_to_pngs(fake_pptx, tmp_path / "out3", timeout_sec=5)
    assert killed == []


def test_publish_managed_files_rejects_bad_manifest_names_and_does_not_follow_symlinks(
    tmp_path: pathlib.Path, monkeypatch
) -> None:
    dest = tmp_path / "dest"
    dest.mkdir()
    user_target = _make_dummy_png(dest / "user_photo.png", (10, 20, 30))
    fake_old_slide = _make_dummy_png(dest / "slide_02.png", (40, 50, 60))
    stage_dir = tmp_path / "stage"
    staged_slide1 = _make_dummy_png(stage_dir / "slide_01.png", (70, 80, 90))

    # Write a manifest with a legitimate stale slide AND malicious/non-matching entries
    (dest / renderer._SLIDE_MANIFEST_NAME).write_text(
        '{"files": ["slide_01.png", "slide_02.png", "user_photo.png", "../outside.png"]}\n',
        encoding="utf-8",
    )

    # Simulate slide_02.png resolving to user_photo.png (as a symlink would) without requiring admin symlink privilege
    orig_resolve = pathlib.Path.resolve

    def _spoof_resolve(self, *args, **kwargs):
        if self == fake_old_slide:
            return user_target
        return orig_resolve(self, *args, **kwargs)

    unlinked: list[pathlib.Path] = []
    orig_unlink = pathlib.Path.unlink

    def _spy_unlink(self, *args, **kwargs):
        unlinked.append(self)
        return orig_unlink(self, *args, **kwargs)

    monkeypatch.setattr(pathlib.Path, "resolve", _spoof_resolve)
    monkeypatch.setattr(pathlib.Path, "unlink", _spy_unlink)

    renderer._publish_managed_files(
        [staged_slide1], dest, renderer._SLIDE_MANIFEST_NAME, allowed_name_re=renderer._SLIDE_NUM_RE
    )
    assert user_target.is_file()
    assert unlinked == [fake_old_slide]
    assert not fake_old_slide.exists()


def test_contact_sheets_numeric_sort_and_stale_sheet_cleanup(tmp_path: pathlib.Path) -> None:
    slides_dir = tmp_path / "slides"
    sheets_dir = tmp_path / "sheets"
    user_file = _make_dummy_png(sheets_dir / "contact_sheet_keep_user.png", (1, 2, 3))

    ten_slides = [_make_dummy_png(slides_dir / f"slide_{i}.png", (i * 20 % 255, 100, 150)) for i in range(1, 11)]
    # Pass out of order to prove numeric sorting (slide_2 before slide_10)
    sheets_two = renderer.build_contact_sheets(list(reversed(ten_slides)), sheets_dir, per_sheet=6)
    assert [p.name for p in sheets_two] == ["contact_sheet_1.png", "contact_sheet_2.png"]

    # Shrink to 4 slides -> stale contact_sheet_2.png removed, user file preserved
    sheets_one = renderer.build_contact_sheets(ten_slides[:4], sheets_dir, per_sheet=6)
    assert [p.name for p in sheets_one] == ["contact_sheet_1.png"]
    assert not (sheets_dir / "contact_sheet_2.png").exists()
    assert user_file.is_file()


def test_build_qa_failure_preserves_prior_outputs_and_skips_render(tmp_path: pathlib.Path, monkeypatch) -> None:
    out_dir = tmp_path / "out"
    out_dir.mkdir()
    prior_pptx = out_dir / "bad_deck.pptx"
    prior_pptx.write_bytes(b"PRIOR-GOOD-PPTX")
    from jlu_ppt.inspect_diff import record_build_fingerprint
    record_build_fingerprint(prior_pptx)

    bad_yaml = tmp_path / "bad_deck.yaml"
    bad_yaml.write_text(
        textwrap.dedent(
            """\
            meta:
              title: "含未支持公式的演示"
              theme: "seminar"
              presenter: "汇报人"
            sections: ["模型"]
            slides:
              - id: "s01"
                layout: "theory_result"
                title: "坏公式测试"
                section_index: 0
                prose: "测试未支持命令拦截。"
                equations:
                  - "\\\\cancel{x}"
            """
        ),
        encoding="utf-8",
    )

    render_called = False

    def _boom_render(*_args, **_kwargs):
        nonlocal render_called
        render_called = True
        raise AssertionError("render should not run after QA gate failure")

    monkeypatch.setattr(cli, "render_pptx_to_pngs", _boom_render)
    rc = cli.main(["build", str(bad_yaml), "-o", str(out_dir), "--render", "--fail-on", "high"])
    assert rc == 1
    assert not render_called
    assert prior_pptx.read_bytes() == b"PRIOR-GOOD-PPTX"
    assert (out_dir / "bad_deck_qa.md").is_file()
    assert "unsupported_omml_syntax" in (out_dir / "bad_deck_qa.md").read_text(encoding="utf-8")


def test_bar_chart_negative_ylim_and_series_length_guard(tmp_path: pathlib.Path, monkeypatch) -> None:
    captured_ylim: list[tuple[float, float]] = []
    orig_savefig = matplotlib.figure.Figure.savefig

    def _spy_savefig(self, *args, **kwargs):
        captured_ylim.append(self.axes[0].get_ylim())
        return orig_savefig(self, *args, **kwargs)

    monkeypatch.setattr(matplotlib.figure.Figure, "savefig", _spy_savefig)

    neg_spec = ChartSpec(
        kind="bar",
        x=["方案A", "方案B"],
        series=[{"label": "变化率", "y": [-2.0, 4.0]}],
    )
    out = render_chart(neg_spec, tmp_path / "neg.png")
    assert out.is_file()
    assert captured_ylim and captured_ylim[0][0] < -2.0 and captured_ylim[0][1] > 4.0

    mismatch_spec = ChartSpec(
        kind="bar",
        x=["A", "B"],
        series=[{"label": "错误长度", "y": [7]}],
    )
    with pytest.raises(ValueError, match="length mismatch"):
        render_chart(mismatch_spec, tmp_path / "mismatch.png")

    mismatch_series_x = ChartSpec(
        kind="bar",
        x=["A", "B"],
        series=[{"label": "错误子横轴", "x": ["A"], "y": [7]}],
    )
    with pytest.raises(ValueError, match="length mismatch"):
        render_chart(mismatch_series_x, tmp_path / "mismatch_x.png")
