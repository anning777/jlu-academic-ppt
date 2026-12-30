"""Tests for JLU brand asset integrity and DeckSpec YAML schema."""

from __future__ import annotations

import pathlib
import textwrap

import pytest

from jlu_ppt.brand import BrandIntegrityError, BrandRegistry
from jlu_ppt.schema import load_deck_spec, parse_emphasis_runs, strip_emphasis_markup
from jlu_ppt.tokens import JLU_BLUE


def test_brand_registry_verifies_all_official_assets() -> None:
    reg = BrandRegistry()
    assert reg.official_blue_hex == JLU_BLUE == "#144399"
    errors = reg.verify_all()
    assert errors == [], f"Brand asset verification failed: {errors}"
    emblem = reg.get("emblem_blue")
    assert emblem.path.is_file()
    assert emblem.width == 1212 and emblem.height == 1212
    assert abs((emblem.aspect_ratio or 0.0) - 1.0) < 0.01


def test_brand_registry_detects_tampering(tmp_path: pathlib.Path) -> None:
    reg = BrandRegistry()
    # Copy manifest & corrupt one file in temp dir
    tmp_brand = tmp_path / "jlu"
    tmp_brand.mkdir()
    manifest_src = reg.brand_dir / "manifest.json"
    (tmp_brand / "manifest.json").write_text(manifest_src.read_text(encoding="utf-8"), encoding="utf-8")
    (tmp_brand / "jlu_emblem_blue.png").write_bytes(b"tampered-fake-logo")
    tampered = BrandRegistry(tmp_brand)
    with pytest.raises(BrandIntegrityError, match="SHA-256 mismatch"):
        tampered.get("emblem_blue")


def test_parse_emphasis_runs_red_and_blue() -> None:
    segs = parse_emphasis_runs("结合实验发现，==稳定相预测命中率 82.0%==，验证了**主动学习闭环**。")
    assert [(s.emphasis, s.text) for s in segs] == [
        ("normal", "结合实验发现，"),
        ("red", "稳定相预测命中率 82.0%"),
        ("normal", "，验证了"),
        ("blue", "主动学习闭环"),
        ("normal", "。"),
    ]
    assert strip_emphasis_markup("测试==重点==与**核心**") == "测试重点与核心"


def test_parse_emphasis_runs_allows_single_equals_and_asterisk_inside() -> None:
    segs = parse_emphasis_runs("基准取 ==E^{hull} = 11 meV, β = 1==，对应 **λ* 稳态值**。")
    assert [(s.emphasis, s.script, s.text) for s in segs] == [
        ("normal", "normal", "基准取 "),
        ("red", "normal", "E"),
        ("red", "sup", "hull"),
        ("red", "normal", " = 11 meV, β = 1"),
        ("normal", "normal", "，对应 "),
        ("blue", "normal", "λ* 稳态值"),
        ("normal", "normal", "。"),
    ]
    assert strip_emphasis_markup("==β = 1== 与 **λ* 稳态**") == "β = 1 与 λ* 稳态"
    # Multiline emphasis must also remain supported
    multi = parse_emphasis_runs("第一行\n==跨行\n重点==")
    assert [(s.emphasis, s.text) for s in multi] == [("normal", "第一行\n"), ("red", "跨行\n重点")]


def test_load_deck_spec_validation(tmp_path: pathlib.Path) -> None:
    yaml_file = tmp_path / "deck.yaml"
    yaml_file.write_text(
        textwrap.dedent(
            """\
            meta:
              title: "测试汇报"
              theme: "defense"
              presenter: "汇报人"
            sections:
              - "研究框架"
              - "实验结果"
            slides:
              - id: "s01"
                layout: "cover"
              - id: "s02"
                layout: "toc"
                section_index: 0
            """
        ),
        encoding="utf-8",
    )
    spec = load_deck_spec(yaml_file)
    assert spec.meta.theme == "defense"
    assert len(spec.slides) == 2

    bad_yaml = tmp_path / "bad.yaml"
    bad_yaml.write_text(
        textwrap.dedent(
            """\
            meta:
              title: "错误配置"
              theme: "unknown_theme"
            sections: []
            slides:
              - id: "s01"
                layout: "prose_table"
            """
        ),
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="Unsupported theme"):
        load_deck_spec(bad_yaml)


def test_brand_assets_lf_pinned_and_path_traversal_blocked(tmp_path: pathlib.Path) -> None:
    repo_root = pathlib.Path(__file__).resolve().parents[1]
    gitattributes = (repo_root / ".gitattributes").read_text(encoding="utf-8")
    assert "brand/** -text" in gitattributes

    reg = BrandRegistry()
    svg_bytes = reg.get("emblem_svg").path.read_bytes()
    assert b"\r\n" not in svg_bytes, "emblem_svg must remain LF-pinned to match committed git blob"

    # Reject path traversal outside brand_dir
    tmp_brand = tmp_path / "jlu"
    tmp_brand.mkdir()
    manifest = (reg.brand_dir / "manifest.json").read_text(encoding="utf-8")
    escaped = manifest.replace("jlu_emblem_blue.png", "../outside.png")
    (tmp_brand / "manifest.json").write_text(escaped, encoding="utf-8")
    with pytest.raises(BrandIntegrityError, match="escapes brand directory"):
        BrandRegistry(tmp_brand)


def test_table_and_chart_schema_validation_rejects_bad_dimensions(tmp_path: pathlib.Path) -> None:
    empty_hdr = tmp_path / "empty_hdr.yaml"
    empty_hdr.write_text(
        textwrap.dedent(
            """\
            meta:
              title: "空表头校验"
              theme: "defense"
            sections: ["一"]
            slides:
              - id: "tbl_bad"
                layout: "prose_table"
                title: "坏表"
                section_index: 0
                table:
                  headers: []
                  rows: [["a"]]
            """
        ),
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="tbl_bad.*table.headers must not be empty"):
        load_deck_spec(empty_hdr)

    bad_ratio = tmp_path / "bad_ratio.yaml"
    bad_ratio.write_text(
        textwrap.dedent(
            """\
            meta:
              title: "列宽校验"
              theme: "defense"
            sections: ["一"]
            slides:
              - id: "tbl_ratio"
                layout: "prose_table"
                title: "列宽错"
                section_index: 0
                table:
                  headers: ["A", "B"]
                  rows: [["1", "2"]]
                  col_widths_ratio: [1, 0]
            """
        ),
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="tbl_ratio.*col_widths_ratio"):
        load_deck_spec(bad_ratio)

    bad_chart = tmp_path / "bad_chart.yaml"
    bad_chart.write_text(
        textwrap.dedent(
            """\
            meta:
              title: "图长校验"
              theme: "seminar"
            sections: ["一"]
            slides:
              - id: "ch_bad"
                layout: "prose_figure"
                title: "序列长度错"
                section_index: 0
                chart:
                  kind: "bar"
                  x: ["A", "B"]
                  series:
                    - label: "指标"
                      y: [7]
            """
        ),
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="ch_bad.*length mismatch"):
        load_deck_spec(bad_chart)

    bad_bar_series_x = tmp_path / "bad_bar_x.yaml"
    bad_bar_series_x.write_text(
        textwrap.dedent(
            """\
            meta:
              title: "柱状图子系列x错配"
              theme: "seminar"
            sections: ["一"]
            slides:
              - id: "ch_bar_x"
                layout: "prose_figure"
                title: "系列x错配"
                section_index: 0
                chart:
                  kind: "bar"
                  x: ["A", "B"]
                  series:
                    - label: "指标"
                      x: ["A"]
                      y: [7]
            """
        ),
        encoding="utf-8",
    )
    with pytest.raises(ValueError, match="ch_bar_x.*bar length mismatch"):
        load_deck_spec(bad_bar_series_x)
