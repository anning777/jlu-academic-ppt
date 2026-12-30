"""Headless slide PNG renderer via local WPS Office / PowerPoint COM + contact-sheet builder."""

from __future__ import annotations

import json
import os
import re
import shutil
import subprocess
import tempfile
from pathlib import Path

from PIL import Image, ImageDraw

_SLIDE_NUM_RE = re.compile(r"^slide_(\d+)\.png$", re.IGNORECASE)
_SHEET_NUM_RE = re.compile(r"^contact_sheet_(\d+)\.png$", re.IGNORECASE)
_EXPORTED_RE = re.compile(r"EXPORTED:(\d+)")
_PDF_EXPORTED_RE = re.compile(r"PDF_EXPORTED:1")
_SLIDE_MANIFEST_NAME = ".jlu_ppt_slides_manifest.json"
_SHEET_MANIFEST_NAME = ".jlu_ppt_sheets_manifest.json"


class RenderError(RuntimeError):
    """Raised when COM slide export fails or times out."""


def _slide_sort_key(path: Path) -> tuple[int, int, str]:
    match = _SLIDE_NUM_RE.match(path.name)
    if match:
        return (0, int(match.group(1)), path.name)
    return (1, 0, path.name)


def _build_com_powershell_script(
    src: Path,
    stage_dir: Path,
    before_pids_file: Path,
    pid_file: Path,
    *,
    width: int,
    height: int,
    export_pngs: bool = True,
    pdf_stage: Path | None = None,
) -> str:
    """Build PowerShell COM automation script that binds ownership strictly to this instance.

    - Uses Win32 GetWindowThreadProcessId($app.HWND) when available so attaching to an existing
      PowerPoint instance can never misattribute another concurrently opened Office PID.
    - When HWND is absent (e.g. headless WPS KWPP), only claims ownership when no Office
      presentation process existed beforehand and exactly one new COM-automation process
      (/Automation or -Embedding) appeared.
    - Records pre-existing PIDs before COM activation so startup-phase timeout recovery never
      terminates user-opened interactive Office processes.
    """
    src_ps = str(src).replace("'", "''")
    dest_ps = str(stage_dir).replace("'", "''")
    before_ps = str(before_pids_file).replace("'", "''")
    pid_ps = str(pid_file).replace("'", "''")
    png_block = (
        f"""
    $cnt = $pres.Slides.Count
    for ($i = 1; $i -le $cnt; $i++) {{
        $outPng = Join-Path $dest ("slide_{{0:D2}}.png" -f $i)
        $pres.Slides.Item($i).Export($outPng, 'PNG', {int(width)}, {int(height)})
    }}
    Write-Output "EXPORTED:$cnt"
"""
        if export_pngs
        else ""
    )
    pdf_block = ""
    if pdf_stage is not None:
        pdf_ps = str(pdf_stage).replace("'", "''")
        pdf_block = f"""
    $pres.SaveAs('{pdf_ps}', 32)
    Write-Output "PDF_EXPORTED:1"
"""
    return f"""
$ErrorActionPreference = 'Stop'
Add-Type -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint pid);' -Name Win32Pid -Namespace JluPptRender -ErrorAction SilentlyContinue
$src = '{src_ps}'
$dest = '{dest_ps}'
$beforeFile = '{before_ps}'
$pidFile = '{pid_ps}'
$app = $null
$pres = $null
$ownsInstance = $false
$beforePids = @(Get-Process -Name wpp,POWERPNT -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
Set-Content -LiteralPath $beforeFile -Value ($beforePids -join "`n") -Encoding ASCII
$targetExe = 'wpp.exe'
try {{
    try {{
        $app = New-Object -ComObject KWPP.Application
        $targetExe = 'wpp.exe'
    }} catch {{
        $app = New-Object -ComObject PowerPoint.Application
        $targetExe = 'POWERPNT.EXE'
    }}
    $hadExistingDocs = $false
    try {{
        $hadExistingDocs = ($app.Presentations.Count -gt 0)
    }} catch {{
        $hadExistingDocs = $true
    }}
    $boundPid = [uint32]0
    try {{
        $hwnd = $app.HWND
        if ($null -ne $hwnd -and [int64]$hwnd -ne 0) {{
            [void][JluPptRender.Win32Pid]::GetWindowThreadProcessId([IntPtr][int64]$hwnd, [ref]$boundPid)
        }}
    }} catch {{
        $boundPid = [uint32]0
    }}
    $ownedPids = @()
    if ($boundPid -gt 0) {{
        if (($boundPid -notin $beforePids) -and (-not $hadExistingDocs)) {{
            $ownsInstance = $true
            $ownedPids = @([int]$boundPid)
        }}
    }} elseif (($beforePids.Count -eq 0) -and (-not $hadExistingDocs)) {{
        $autoPids = @(
            Get-CimInstance Win32_Process -Filter ("Name='" + $targetExe + "'") -ErrorAction SilentlyContinue |
            Where-Object {{
                ($_.ProcessId -notin $beforePids) -and
                ($_.CommandLine -match '(?i)(/Automation|-Embedding|/Embedding)')
            }} |
            Select-Object -ExpandProperty ProcessId
        )
        if ($autoPids.Count -eq 1) {{
            $ownsInstance = $true
            $ownedPids = @([int]$autoPids[0])
        }}
    }}
    if ($ownsInstance -and ($ownedPids.Count -gt 0)) {{
        Set-Content -LiteralPath $pidFile -Value ($ownedPids -join "`n") -Encoding ASCII
    }}
    $pres = $app.Presentations.Open($src, $true, $false, $false){png_block}{pdf_block}
}} finally {{
    if ($pres -ne $null) {{
        try {{ $pres.Close() }} catch {{}}
        try {{ [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) }} catch {{}}
    }}
    if ($app -ne $null) {{
        $remaining = -1
        try {{ $remaining = $app.Presentations.Count }} catch {{}}
        if ($ownsInstance -and ($remaining -eq 0)) {{
            try {{ $app.Quit() }} catch {{}}
        }}
        try {{ [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($app) }} catch {{}}
    }}
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}}
"""


def _read_pid_file(path: Path) -> list[int]:
    if not path.is_file():
        return []
    raw_lines = path.read_text(encoding="ascii", errors="ignore").splitlines()
    return [int(line.strip()) for line in raw_lines if line.strip().isdigit()]


def _terminate_owned_pids(pid_file: Path) -> None:
    """Terminate ONLY Office PIDs explicitly confirmed owned by this render call (never guess)."""
    for pid in _read_pid_file(pid_file):
        try:
            subprocess.run(
                ["taskkill", "/PID", str(pid), "/T", "/F"],
                capture_output=True,
                check=False,
                timeout=10,
            )
        except Exception:
            pass


def _publish_managed_files(
    staged_files: list[Path],
    dest: Path,
    manifest_name: str,
    *,
    allowed_name_re: re.Pattern[str] = _SLIDE_NUM_RE,
) -> list[Path]:
    """Atomically publish staged files into dest and remove only stale files from our prior manifest.

    Validates every manifest entry as a plain allowed basename and unlinks `dest / old_name`
    directly without `.resolve()`, so symlinks can never redirect deletion onto user files.
    """
    dest.mkdir(parents=True, exist_ok=True)
    manifest_path = dest / manifest_name
    prev_managed: list[str] = []
    if manifest_path.is_file():
        try:
            data = json.loads(manifest_path.read_text(encoding="utf-8"))
            if isinstance(data, dict) and isinstance(data.get("files"), list):
                prev_managed = [str(name) for name in data["files"]]
        except Exception:
            prev_managed = []

    new_names = [f.name for f in staged_files]
    new_name_set = set(new_names)
    published: list[Path] = []
    for staged in staged_files:
        tmp_target = dest / f".tmp_{os.getpid()}_{staged.name}"
        shutil.copy2(staged, tmp_target)
        final_target = dest / staged.name
        os.replace(tmp_target, final_target)
        published.append(final_target)

    for old_name in prev_managed:
        if old_name in new_name_set:
            continue
        if Path(old_name).name != old_name or not allowed_name_re.fullmatch(old_name):
            continue
        old_entry = dest / old_name
        if old_entry.is_symlink() or old_entry.is_file():
            old_entry.unlink(missing_ok=True)

    tmp_manifest = dest / f".tmp_{os.getpid()}_{manifest_name}"
    tmp_manifest.write_text(
        json.dumps({"files": new_names}, ensure_ascii=False, indent=2) + "\n",
        encoding="utf-8",
    )
    os.replace(tmp_manifest, manifest_path)
    return published


def _validate_pdf_target(src: Path, pdf_target: Path) -> None:
    """Reject non-.pdf outputs and any target resolving to the source PPTX."""
    if pdf_target.suffix.lower() != ".pdf":
        raise RenderError(f"PDF 输出路径必须使用 .pdf 扩展名：{pdf_target.name}")
    if pdf_target.resolve() == src.resolve():
        raise RenderError(f"PDF 输出路径不能指向源 PPTX 文件：{pdf_target}")
    if pdf_target.exists() and src.exists():
        try:
            if os.path.samefile(pdf_target, src):
                raise RenderError(f"PDF 输出路径不能与源 PPTX 指向同一文件：{pdf_target}")
        except OSError:
            pass


def _verify_staged_pdf(pdf_stage: Path, *, expected_pages: int | None = None) -> None:
    """Verify staged file is a real readable PDF before publishing."""
    if not pdf_stage.is_file() or pdf_stage.stat().st_size == 0:
        raise RenderError(f"COM 未生成有效的 PDF 文件：{pdf_stage.name}")
    with pdf_stage.open("rb") as fh:
        header = fh.read(5)
    if header != b"%PDF-":
        raise RenderError(f"COM 导出文件缺少有效的 PDF 文件头：{pdf_stage.name}")
    try:
        import pymupdf  # optional runtime verification when installed
    except ImportError:
        return
    try:
        with pymupdf.open(pdf_stage) as doc:
            page_count = len(doc)
    except Exception as exc:
        raise RenderError(f"暂存 PDF 无法正常打开（{exc}）") from exc
    if page_count <= 0:
        raise RenderError(f"暂存 PDF 页数为 0：{pdf_stage.name}")
    if expected_pages is not None and page_count != expected_pages:
        raise RenderError(f"暂存 PDF 页数（{page_count}）与导出幻灯片数（{expected_pages}）不一致")


def render_pptx_to_pngs(
    pptx_path: str | Path,
    out_dir: str | Path,
    *,
    width: int = 1920,
    height: int = 1080,
    timeout_sec: int = 90,
    pdf_out: str | Path | None = None,
) -> list[Path]:
    """Export every slide of a PPTX to PNG (and optionally PDF) silently via local WPS/PowerPoint COM.

    Stages all exports in a temporary directory first and only publishes to `out_dir` (and `pdf_out`)
    after every expected artifact is verified, so a failed or timed-out render never wipes existing files.
    """
    src = Path(pptx_path).resolve()
    if not src.is_file():
        raise RenderError(f"PPTX not found: {src}")
    dest = Path(out_dir).resolve()
    pdf_target = Path(pdf_out).resolve() if pdf_out is not None else None
    if pdf_target is not None:
        _validate_pdf_target(src, pdf_target)

    with tempfile.TemporaryDirectory(prefix="jlu_render_stage_") as stage_root:
        stage_path = Path(stage_root)
        slides_stage = stage_path / "slides"
        slides_stage.mkdir(parents=True, exist_ok=True)
        pdf_stage = (stage_path / f"{src.stem}.pdf") if pdf_target is not None else None
        before_pids_file = stage_path / "before_pids.txt"
        pid_file = stage_path / "owned_pids.txt"
        ps_script = _build_com_powershell_script(
            src,
            slides_stage,
            before_pids_file,
            pid_file,
            width=width,
            height=height,
            export_pngs=True,
            pdf_stage=pdf_stage,
        )

        try:
            proc = subprocess.run(
                ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_script],
                capture_output=True,
                text=True,
                timeout=timeout_sec,
                check=False,
            )
        except subprocess.TimeoutExpired as exc:
            _terminate_owned_pids(pid_file)
            raise RenderError(f"WPS/PowerPoint COM render timed out after {timeout_sec}s") from exc

        if proc.returncode != 0:
            raise RenderError(
                f"WPS/PowerPoint COM render failed (rc={proc.returncode}): {proc.stderr.strip() or proc.stdout.strip()}"
            )

        exported_match = _EXPORTED_RE.search(proc.stdout or "")
        if not exported_match:
            raise RenderError(f"COM render did not report exported slide count; stdout={proc.stdout.strip()}")
        expected_count = int(exported_match.group(1))
        if expected_count <= 0:
            raise RenderError(f"COM render exported 0 slides for {src}")

        staged_pngs: list[Path] = []
        for idx in range(1, expected_count + 1):
            candidate = slides_stage / f"slide_{idx:02d}.png"
            if not candidate.is_file() or candidate.stat().st_size == 0:
                raise RenderError(f"Missing or empty exported slide PNG: {candidate.name}")
            staged_pngs.append(candidate)

        if pdf_stage is not None and pdf_target is not None:
            if not _PDF_EXPORTED_RE.search(proc.stdout or ""):
                raise RenderError(f"COM render did not report PDF export for {src}")
            _verify_staged_pdf(pdf_stage, expected_pages=expected_count)
            pdf_target.parent.mkdir(parents=True, exist_ok=True)
            tmp_pdf = pdf_target.parent / f".tmp_{os.getpid()}_{pdf_target.name}"
            shutil.copy2(pdf_stage, tmp_pdf)
            try:
                os.replace(tmp_pdf, pdf_target)
            except BaseException:
                tmp_pdf.unlink(missing_ok=True)
                raise

        staged_pngs.sort(key=_slide_sort_key)
        return _publish_managed_files(
            staged_pngs, dest, _SLIDE_MANIFEST_NAME, allowed_name_re=_SLIDE_NUM_RE
        )


def export_pptx_to_pdf(
    pptx_path: str | Path,
    pdf_out: str | Path,
    *,
    timeout_sec: int = 90,
) -> Path:
    """Export a PPTX cleanly to a portable PDF via local WPS / PowerPoint COM with atomic staging."""
    src = Path(pptx_path).resolve()
    if not src.is_file():
        raise RenderError(f"PPTX not found: {src}")
    pdf_target = Path(pdf_out).resolve()
    _validate_pdf_target(src, pdf_target)

    with tempfile.TemporaryDirectory(prefix="jlu_pdf_stage_") as stage_root:
        stage_path = Path(stage_root)
        pdf_stage = stage_path / f"{src.stem}.pdf"
        before_pids_file = stage_path / "before_pids.txt"
        pid_file = stage_path / "owned_pids.txt"
        ps_script = _build_com_powershell_script(
            src,
            stage_path,
            before_pids_file,
            pid_file,
            width=1920,
            height=1080,
            export_pngs=False,
            pdf_stage=pdf_stage,
        )

        try:
            proc = subprocess.run(
                ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_script],
                capture_output=True,
                text=True,
                timeout=timeout_sec,
                check=False,
            )
        except subprocess.TimeoutExpired as exc:
            _terminate_owned_pids(pid_file)
            raise RenderError(f"WPS/PowerPoint COM PDF export timed out after {timeout_sec}s") from exc

        if proc.returncode != 0:
            raise RenderError(
                f"WPS/PowerPoint COM PDF export failed (rc={proc.returncode}): {proc.stderr.strip() or proc.stdout.strip()}"
            )
        if not _PDF_EXPORTED_RE.search(proc.stdout or ""):
            raise RenderError(f"COM PDF export did not report PDF export for {src}")
        _verify_staged_pdf(pdf_stage)

        pdf_target.parent.mkdir(parents=True, exist_ok=True)
        tmp_pdf = pdf_target.parent / f".tmp_{os.getpid()}_{pdf_target.name}"
        shutil.copy2(pdf_stage, tmp_pdf)
        try:
            os.replace(tmp_pdf, pdf_target)
        except BaseException:
            tmp_pdf.unlink(missing_ok=True)
            raise
        return pdf_target


def build_contact_sheets(
    slide_pngs: list[Path],
    out_dir: str | Path,
    *,
    cols: int = 2,
    per_sheet: int = 6,
    tile_w: int = 960,
    tile_h: int = 540,
) -> list[Path]:
    """Assemble rendered slide PNGs into high-resolution visual review contact sheets."""
    dest = Path(out_dir).resolve()
    ordered = sorted((Path(p) for p in slide_pngs), key=_slide_sort_key)
    pad = 22

    with tempfile.TemporaryDirectory(prefix="jlu_sheets_stage_") as stage_root:
        stage_dir = Path(stage_root)
        staged_sheets: list[Path] = []
        for batch_idx in range(0, len(ordered), per_sheet):
            batch = ordered[batch_idx : batch_idx + per_sheet]
            rows = (len(batch) + cols - 1) // cols
            canvas = Image.new(
                "RGB",
                (cols * tile_w + (cols + 1) * pad, rows * tile_h + (rows + 1) * pad),
                (235, 239, 245),
            )
            draw = ImageDraw.Draw(canvas)
            for i, png_path in enumerate(batch):
                r, c = divmod(i, cols)
                with Image.open(png_path) as raw_im:
                    im = raw_im.convert("RGB").resize((tile_w, tile_h), Image.Resampling.LANCZOS)
                x = pad + c * (tile_w + pad)
                y = pad + r * (tile_h + pad)
                canvas.paste(im, (x, y))
                draw.rectangle([x - 1, y - 1, x + tile_w, y + tile_h], outline=(165, 178, 196), width=2)
                draw.rectangle([x, y, x + 78, y + 26], fill=(20, 67, 153))
                draw.text((x + 10, y + 6), png_path.stem, fill=(255, 255, 255))
            out_path = stage_dir / f"contact_sheet_{batch_idx // per_sheet + 1}.png"
            canvas.save(out_path)
            staged_sheets.append(out_path)

        return _publish_managed_files(
            staged_sheets, dest, _SHEET_MANIFEST_NAME, allowed_name_re=_SHEET_NUM_RE
        )
