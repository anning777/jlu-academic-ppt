"""Command-line entry point for `jlu-ppt`."""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import sys
import tempfile
from pathlib import Path

from .brand import BrandRegistry
from .builder import DeckBuilder
from .editor import patch_pptx_inplace
from .inspect_diff import (
    BUILD_STATE_FILENAME,
    check_manual_edit_conflict,
    diff_pptx_decks,
    inspect_pptx,
    stage_build_fingerprint,
)
from .masters import export_master_template
from .qa import audit_deck_spec, audit_pptx_file, read_pptx_chart_channel
from .renderer import (
    _SHEET_MANIFEST_NAME,
    _SHEET_NUM_RE,
    _SLIDE_MANIFEST_NAME,
    _SLIDE_NUM_RE,
    _publish_managed_files,
    build_contact_sheets,
    export_pptx_to_pdf,
    render_pptx_to_pngs,
)
from .schema import load_deck_spec
from .script_gen import generate_companion_script

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8")


_ORIGIN_FIG_MANIFEST_NAME = ".jlu_ppt_origin_figures_manifest.json"
_ORIGIN_FIG_NAME_RE = re.compile(r"^slide_\d+(?:_right)?\.(?:png|svg)$", re.IGNORECASE)


def _rewrite_origin_manifest(
    staged_manifest: Path,
    out_manifest: Path,
    *,
    final_opju: Path,
    final_figs_dir: Path,
) -> Path:
    """Rewrite staged Origin manifest paths to their final published locations."""
    payload = json.loads(staged_manifest.read_text(encoding="utf-8"))
    payload["opju_path"] = str(final_opju)
    payload["figures_dir"] = str(final_figs_dir)
    for entry in payload.get("charts", {}).values():
        if entry.get("png_path"):
            entry["png_path"] = str(final_figs_dir / Path(entry["png_path"]).name)
        if entry.get("svg_path"):
            entry["svg_path"] = str(final_figs_dir / Path(entry["svg_path"]).name)
    out_manifest.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return out_manifest


def _atomic_copy(src: Path, dst: Path) -> Path:
    dst.parent.mkdir(parents=True, exist_ok=True)
    tmp = dst.parent / f".tmp_{os.getpid()}_{dst.name}"
    shutil.copy2(src, tmp)
    try:
        os.replace(tmp, dst)
    except BaseException:
        tmp.unlink(missing_ok=True)
        raise
    return dst


def _stage_managed_figure_transaction(
    staged_files: list[Path],
    dest_dir: Path,
    stage_dir: Path,
    manifest_name: str,
    allowed_name_re: re.Pattern[str],
) -> tuple[list[tuple[Path, Path]], list[Path]]:
    """Plan atomic copy pairs and stale deletions for a managed figure directory inside one bundle transaction."""
    new_names = sorted(f.name for f in staged_files)
    for name in new_names:
        if Path(name).name != name or not allowed_name_re.fullmatch(name):
            raise ValueError(f"受管文件名称不合法：{name!r}")

    pairs: list[tuple[Path, Path]] = [(f, dest_dir / f.name) for f in staged_files]
    staged_manifest = stage_dir / f".staged_{manifest_name}"
    staged_manifest.write_text(json.dumps({"files": new_names}, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    pairs.append((staged_manifest, dest_dir / manifest_name))

    stale_deletes: list[Path] = []
    old_manifest = dest_dir / manifest_name
    if old_manifest.is_file():
        try:
            old_data = json.loads(old_manifest.read_text(encoding="utf-8"))
            old_files = old_data.get("files", []) if isinstance(old_data, dict) else []
        except (OSError, ValueError):
            old_files = []
        keep = set(new_names)
        for old_name in old_files:
            if not isinstance(old_name, str) or old_name in keep:
                continue
            if Path(old_name).name != old_name or not allowed_name_re.fullmatch(old_name):
                continue
            candidate = dest_dir / old_name
            if candidate.exists() and not candidate.is_symlink() and candidate.is_file():
                stale_deletes.append(candidate)

    return pairs, stale_deletes


def _publish_atomic_bundle(
    pairs: list[tuple[Path, Path]],
    *,
    delete_paths: list[Path] | None = None,
) -> None:
    """Publish (staged_src, final_dst) replacements and stale deletions transactionally with full rollback."""
    pid = os.getpid()
    staged_tmps: list[tuple[Path, Path, Path | None]] = []  # (tmp, dst, backup_or_None)
    delete_baks: list[tuple[Path, Path]] = []  # (target, backup)
    replaced: list[tuple[Path, Path | None]] = []
    deleted: list[tuple[Path, Path]] = []

    try:
        # Phase 1: copy every staged artifact to a temp sibling and back up all existing targets & deletions
        for idx, (src, dst) in enumerate(pairs):
            dst.parent.mkdir(parents=True, exist_ok=True)
            tmp = dst.parent / f".tmp_{pid}_{idx}_{dst.name}"
            shutil.copy2(src, tmp)
            bak: Path | None = None
            if dst.is_file():
                bak = dst.parent / f".bak_{pid}_{idx}_{dst.name}"
                shutil.copy2(dst, bak)
            staged_tmps.append((tmp, dst, bak))

        for idx, target in enumerate(delete_paths or []):
            if target.is_file():
                bak = target.parent / f".bakdel_{pid}_{idx}_{target.name}"
                shutil.copy2(target, bak)
                delete_baks.append((target, bak))

        # Phase 2: commit all replacements and deletions; any failure rolls back every earlier commit
        for tmp, dst, bak in staged_tmps:
            os.replace(tmp, dst)
            replaced.append((dst, bak))
        for target, bak in delete_baks:
            target.unlink()
            deleted.append((target, bak))
    except BaseException:
        for target, bak in reversed(deleted):
            try:
                if bak.is_file():
                    os.replace(bak, target)
            except OSError:
                pass
        for dst, bak in reversed(replaced):
            try:
                if bak is not None and bak.is_file():
                    os.replace(bak, dst)
                else:
                    dst.unlink(missing_ok=True)
            except OSError:
                pass
        for tmp, _dst, bak in staged_tmps:
            tmp.unlink(missing_ok=True)
            if bak is not None:
                bak.unlink(missing_ok=True)
        for _target, bak in delete_baks:
            bak.unlink(missing_ok=True)
        raise
    else:
        for _tmp, _dst, bak in staged_tmps:
            if bak is not None:
                bak.unlink(missing_ok=True)
        for _target, bak in delete_baks:
            bak.unlink(missing_ok=True)


def cmd_verify_brand(_args: argparse.Namespace) -> int:
    reg = BrandRegistry()
    errors = reg.verify_all()
    if errors:
        for e in errors:
            print(f"[FAIL] {e}", file=sys.stderr)
        return 1
    print(f"[OK] Verified {len(reg.keys)} official JLU brand assets ({reg.official_blue_hex}).")
    return 0


def cmd_build(args: argparse.Namespace) -> int:
    spec = load_deck_spec(args.spec)
    out_dir = Path(args.out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    stem = Path(args.spec).stem
    final_pptx_precheck = out_dir / f"{stem}.pptx"
    final_opju_precheck = out_dir / f"{stem}_origin.opju"

    reg = BrandRegistry()
    no_origin = bool(getattr(args, "no_origin", False))
    builder = DeckBuilder(reg, allow_origin=(False if no_origin else None))
    will_write_origin = bool(builder._collect_origin_jobs(spec, origin_available=builder._resolve_origin_available()))

    if not getattr(args, "force", False):
        protected_targets = (final_pptx_precheck, final_opju_precheck) if will_write_origin else (final_pptx_precheck,)
        for protected in protected_targets:
            conflict = check_manual_edit_conflict(protected)
            if conflict is not None:
                print(f"[BLOCK] {conflict}", file=sys.stderr)
                return 2

    # Gate 1: pre-build content & anti-AI / math audit
    pre_findings = audit_deck_spec(spec)
    pre_high = [f for f in pre_findings if f.severity == "high"]
    if pre_findings:
        print(f"[Gate 1] {len(pre_findings)} content findings (high={len(pre_high)})")
        for f in pre_findings:
            print(f"  - [{f.severity}] slide={f.slide} {f.code}: {f.message}")

    with tempfile.TemporaryDirectory(dir=out_dir, prefix=".jlu_build_stage_") as stage_root:
        stage_dir = Path(stage_root)
        staged_pptx = stage_dir / f"{stem}.pptx"
        builder.build(spec, staged_pptx, origin_out_dir=stage_dir, origin_stem=stem)
        staged_origin = builder.last_origin_artifacts
        if builder.used_origin_fallback:
            print(
                "[CHART] OriginPro 未检测到或已启用 --no-origin，已自动切换至第二通道（PowerPoint 原生可编辑图表 + Matplotlib 300 DPI）"
            )

        staged_md: Path | None = None
        staged_docx: Path | None = None
        script_status = "skipped"
        if not args.no_script:
            md_target = stage_dir / f"{stem}_script.md"
            docx_target = None if args.no_docx else (stage_dir / f"{stem}_script.docx")
            staged_md, staged_docx, script_status = generate_companion_script(spec, md_target, docx_target)

        # Gate 2: OOXML, geometry, overlap, EA font, OMML, Origin provenance & brand audit BEFORE render/publish
        report = audit_pptx_file(
            staged_pptx,
            brand_registry=reg,
            expected_spec=spec,
            origin_manifest=staged_origin.manifest_path if staged_origin is not None else None,
            origin_available=(not builder.used_origin_fallback),
        )
        # Avoid duplicating identical (slide, code, message) findings from Gate 1 & Gate 2
        seen_keys = {(f.slide, f.code, f.message) for f in pre_findings}
        combined = list(pre_findings)
        for item in report.findings:
            key = (item.slide, item.code, item.message)
            if key not in seen_keys:
                combined.append(item)
                seen_keys.add(key)
        report.findings = combined

        final_pptx = out_dir / f"{stem}.pptx"
        report.deck_path = str(final_pptx)
        qa_md = out_dir / f"{stem}_qa.md"
        qa_json = out_dir / f"{stem}_qa.json"
        staged_qa_md = stage_dir / f"{stem}_qa.md"
        staged_qa_json = stage_dir / f"{stem}_qa.json"
        staged_qa_md.write_text(report.to_markdown(), encoding="utf-8")
        staged_qa_json.write_text(json.dumps(report.to_dict(), ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
        print(
            f"[Gate 2] QA counts: high={report.counts['high']} medium={report.counts['medium']} low={report.counts['low']} | OMML={report.omml_count}"
        )

        if not report.passed(fail_on=args.fail_on):
            # Publish diagnostics only; never overwrite existing deliverables or launch COM render on failure
            _atomic_copy(staged_qa_md, qa_md)
            _atomic_copy(staged_qa_json, qa_json)
            print(f"[FAIL] QA gate failed at threshold fail_on={args.fail_on}; see {qa_md}", file=sys.stderr)
            return 1

        # Gate 3: WPS COM silent PNG/PDF export + contact sheets in staging BEFORE publishing anything
        staged_pngs: list[Path] = []
        staged_sheets: list[Path] = []
        staged_pdf: Path | None = (stage_dir / f"{stem}.pdf") if args.pdf else None
        if args.render:
            staged_render_dir = stage_dir / f"{stem}_rendered"
            staged_pngs = render_pptx_to_pngs(
                staged_pptx,
                staged_render_dir,
                width=args.width,
                height=args.height,
                pdf_out=staged_pdf,
            )
            staged_sheets = build_contact_sheets(staged_pngs, staged_render_dir / "sheets")
        elif staged_pdf is not None:
            export_pptx_to_pdf(staged_pptx, staged_pdf)

        # All gates & rendering succeeded: transactionally publish deliverables (rollback on lock/IO error)
        publish_pairs: list[tuple[Path, Path]] = [(staged_pptx, final_pptx)]
        final_pdf = out_dir / f"{stem}.pdf"
        final_md = out_dir / f"{stem}_script.md"
        final_docx = out_dir / f"{stem}_script.docx"
        final_opju = out_dir / f"{stem}_origin.opju"
        final_origin_figs_dir = out_dir / f"{stem}_origin_figures"
        final_origin_manifest = out_dir / f"{stem}_origin_manifest.json"
        if staged_pdf is not None:
            publish_pairs.append((staged_pdf, final_pdf))
        if staged_md is not None:
            publish_pairs.append((staged_md, final_md))
        if staged_docx is not None:
            publish_pairs.append((staged_docx, final_docx))
        stale_deletes: list[Path] = []
        extra_fp_pairs: list[tuple[Path, Path]] = []
        if staged_origin is not None:
            rewritten_manifest = _rewrite_origin_manifest(
                staged_origin.manifest_path,
                stage_dir / f".published_{stem}_origin_manifest.json",
                final_opju=final_opju,
                final_figs_dir=final_origin_figs_dir,
            )
            publish_pairs.append((staged_origin.opju_path, final_opju))
            publish_pairs.append((rewritten_manifest, final_origin_manifest))
            extra_fp_pairs.append((final_opju, staged_origin.opju_path))
            staged_fig_files = [
                f
                for res in staged_origin.charts.values()
                for f in (res.png_path, res.svg_path)
                if f.is_file()
            ]
            fig_pairs, stale_deletes = _stage_managed_figure_transaction(
                staged_fig_files,
                final_origin_figs_dir,
                stage_dir,
                _ORIGIN_FIG_MANIFEST_NAME,
                _ORIGIN_FIG_NAME_RE,
            )
            publish_pairs.extend(fig_pairs)
        publish_pairs.extend([(staged_qa_md, qa_md), (staged_qa_json, qa_json)])

        # Re-check overwrite protection right before atomic commit and stage fingerprints inside the same transaction
        if not getattr(args, "force", False):
            protected_targets = [final_pptx] + ([final_opju] if staged_origin is not None else [])
            for protected in protected_targets:
                conflict_late = check_manual_edit_conflict(protected)
                if conflict_late is not None:
                    print(f"[BLOCK] {conflict_late}", file=sys.stderr)
                    return 2
        staged_state, final_state = stage_build_fingerprint(
            final_pptx, staged_pptx, stage_dir / BUILD_STATE_FILENAME, extra_pairs=extra_fp_pairs
        )
        publish_pairs.append((staged_state, final_state))

        _publish_atomic_bundle(publish_pairs, delete_paths=stale_deletes)

        print(f"[BUILD] Wrote editable PPTX: {final_pptx}")
        if staged_origin is not None:
            print(
                f"[ORIGIN] Project: {final_opju} ({len(staged_origin.charts)} charts, 600 DPI PNG + SVG -> {final_origin_figs_dir})"
            )
        if staged_pdf is not None:
            print(f"[PDF] Exported portable PDF: {final_pdf}")
        if staged_md is not None:
            print(f"[SCRIPT] Markdown: {final_md} | Word: {final_docx if staged_docx is not None else 'skipped'} ({script_status})")

        if args.render:
            render_dir = out_dir / f"{stem}_rendered"
            pub_pngs = _publish_managed_files(
                staged_pngs, render_dir, _SLIDE_MANIFEST_NAME, allowed_name_re=_SLIDE_NUM_RE
            )
            pub_sheets = _publish_managed_files(
                staged_sheets, render_dir / "sheets", _SHEET_MANIFEST_NAME, allowed_name_re=_SHEET_NUM_RE
            )
            print(f"[RENDER] Exported {len(pub_pngs)} slides and {len(pub_sheets)} contact sheet(s) under {render_dir}")

    return 0


def cmd_qa(args: argparse.Namespace) -> int:
    reg = BrandRegistry()
    spec = load_deck_spec(args.spec) if args.spec else None
    no_origin = bool(getattr(args, "no_origin", False))
    recorded_channel = read_pptx_chart_channel(args.pptx)
    manifest = args.origin_manifest
    if manifest is None and (recorded_channel == "origin" or (not no_origin and recorded_channel != "fallback")):
        sibling = args.pptx.resolve().with_name(f"{args.pptx.stem}_origin_manifest.json")
        if sibling.is_file():
            manifest = sibling
    report = audit_pptx_file(
        args.pptx,
        brand_registry=reg,
        expected_spec=spec,
        origin_manifest=manifest,
        origin_available=(False if (no_origin and recorded_channel != "origin") else None),
    )
    if spec is not None:
        pre = audit_deck_spec(spec)
        seen = {(f.slide, f.code, f.message) for f in pre}
        report.findings = pre + [f for f in report.findings if (f.slide, f.code, f.message) not in seen]
    md = report.to_markdown()
    if args.report:
        Path(args.report).write_text(md, encoding="utf-8")
    else:
        print(md)
    return 0 if report.passed(fail_on=args.fail_on) else 1


def cmd_render(args: argparse.Namespace) -> int:
    pdf_out = args.pdf if args.pdf else None
    pngs = render_pptx_to_pngs(args.pptx, args.out_dir, width=args.width, height=args.height, pdf_out=pdf_out)
    sheets = build_contact_sheets(pngs, Path(args.out_dir) / "sheets")
    suffix = f" + PDF -> {pdf_out}" if pdf_out else ""
    print(f"[RENDER] {len(pngs)} slides -> {args.out_dir} ({len(sheets)} contact sheets){suffix}")
    return 0


def cmd_inspect(args: argparse.Namespace) -> int:
    info = inspect_pptx(args.pptx)
    text = json.dumps(info, ensure_ascii=False, indent=2)
    if args.out:
        Path(args.out).write_text(text + "\n", encoding="utf-8")
    else:
        print(text)
    return 0


def cmd_diff(args: argparse.Namespace) -> int:
    allowed = None if args.allow is None else set(args.allow)
    res = diff_pptx_decks(
        args.old_pptx,
        args.new_pptx,
        allowed_slides=allowed,
        allow_coupled_chrome=not args.strict_chrome,
    )
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0 if res["passed"] else 1


def cmd_patch(args: argparse.Namespace) -> int:
    raw = json.loads(Path(args.ops_json).read_text(encoding="utf-8"))
    ops = raw["ops"] if isinstance(raw, dict) and "ops" in raw else raw
    if not isinstance(ops, list):
        raise ValueError("Patch file must be a JSON list of ops or {'ops': [...]}")
    out = args.out or args.pptx
    res = patch_pptx_inplace(args.pptx, ops, out)
    print(json.dumps(res, ensure_ascii=False, indent=2))
    return 0


def cmd_export_templates(args: argparse.Namespace) -> int:
    reg = BrandRegistry()
    out_dir = Path(args.out_dir).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    sections = args.sections or ["研究背景", "核心方法", "实验结果", "总结展望"]
    targets = [
        ("defense", out_dir / "jlu_defense_master.pptx", "学位论文答辩", True),
        ("seminar", out_dir / "jlu_seminar_master.pptx", "课题组学术汇报", True),
        ("academic", out_dir / "academic_master.pptx", "Academic Presentation", False),
    ]
    for theme, target, label, show_col in targets:
        export_master_template(theme, target, reg, sections=sections, event_label=label, show_college_brand=show_col)
        print(f"[TEMPLATE] Wrote {target}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="jlu-ppt", description="吉林大学蓝白学术 PPT 确定性编译与质检工具")
    sub = parser.add_subparsers(dest="cmd", required=True)

    p_vb = sub.add_parser("verify-brand", help="校验吉林大学官方校徽与学院资产 SHA-256 指纹")
    p_vb.set_defaults(func=cmd_verify_brand)

    p_build = sub.add_parser("build", help="从 YAML 结构稿编译可编辑 PPTX、配套讲稿并执行质量门禁")
    p_build.add_argument("spec", type=Path, help="结构稿 YAML 文件路径")
    p_build.add_argument("-o", "--out-dir", type=Path, default=Path("output"), help="输出目录")
    p_build.add_argument("--render", action="store_true", help="调用本机 WPS COM 逐页导出高清图与缩略拼图")
    p_build.add_argument("--pdf", action="store_true", help="同步经本机 WPS/PowerPoint 导出防跑版 PDF")
    p_build.add_argument("--width", type=int, default=1920)
    p_build.add_argument("--height", type=int, default=1080)
    p_build.add_argument("--no-script", action="store_true", help="跳过讲稿 Markdown/Word 生成")
    p_build.add_argument("--no-docx", action="store_true", help="仅生成讲稿 Markdown，不生成配套 Word 文档")
    p_build.add_argument("--fail-on", choices=["high", "medium", "low", "none"], default="high")
    p_build.add_argument("--force", action="store_true", help="忽略手工编辑冲突警告，强制覆盖已有 PPTX")
    p_build.add_argument("--no-origin", action="store_true", help="跳过本机 Origin，改用第二通道（PowerPoint 原生可编辑图表 + Matplotlib 300 DPI）")
    p_build.set_defaults(func=cmd_build)

    p_qa = sub.add_parser("qa", help="对已有 PPTX 运行机械质量门禁")
    p_qa.add_argument("pptx", type=Path)
    p_qa.add_argument("--spec", type=Path, default=None)
    p_qa.add_argument("--origin-manifest", type=Path, default=None)
    p_qa.add_argument("--report", type=Path, default=None)
    p_qa.add_argument("--fail-on", choices=["high", "medium", "low", "none"], default="high")
    p_qa.add_argument("--no-origin", action="store_true", help="按无 Origin 第二通道口径核验图表")
    p_qa.set_defaults(func=cmd_qa)

    p_ren = sub.add_parser("render", help="用本机 WPS COM 导出 PPTX 逐页 PNG 与缩略拼图")
    p_ren.add_argument("pptx", type=Path)
    p_ren.add_argument("-o", "--out-dir", type=Path, default=Path("output/rendered"))
    p_ren.add_argument("--width", type=int, default=1920)
    p_ren.add_argument("--height", type=int, default=1080)
    p_ren.add_argument("--pdf", type=Path, default=None, help="可选：同步导出便携 PDF 路径")
    p_ren.set_defaults(func=cmd_render)

    p_ins = sub.add_parser("inspect", help="检视已有 PPTX 的母版、版式、动画、图号与每页指纹")
    p_ins.add_argument("pptx", type=Path)
    p_ins.add_argument("-o", "--out", type=Path, default=None)
    p_ins.set_defaults(func=cmd_inspect)

    p_diff = sub.add_parser("diff", help="按页指纹比对新旧两版 PPTX，验证局部修改范围")
    p_diff.add_argument("old_pptx", type=Path)
    p_diff.add_argument("new_pptx", type=Path)
    p_diff.add_argument("--allow", type=int, nargs="*", default=None, help="允许改动的 1-based 页码列表")
    p_diff.add_argument("--strict-chrome", action="store_true", help="连带页码/导航变化也视为超出范围")
    p_diff.set_defaults(func=cmd_diff)

    p_pat = sub.add_parser("patch", help="原地安全修改已有 PPTX 指定页文字/表格/备注，原样保留母版与动画")
    p_pat.add_argument("pptx", type=Path)
    p_pat.add_argument("ops_json", type=Path, help="修改操作列表 JSON 文件")
    p_pat.add_argument("-o", "--out", type=Path, default=None, help="输出路径（省略则原子覆盖原文件）")
    p_pat.set_defaults(func=cmd_patch)

    p_tpl = sub.add_parser("export-templates", help="导出三套主题的独立可复用 PowerPoint 母版模板")
    p_tpl.add_argument("-o", "--out-dir", type=Path, default=Path("skill/assets/templates"))
    p_tpl.add_argument("--sections", nargs="*", default=None)
    p_tpl.set_defaults(func=cmd_export_templates)

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    return int(args.func(args))


if __name__ == "__main__":
    raise SystemExit(main())
