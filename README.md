<div align="center">
  <img src="assets/icon.svg" alt="jlu-academic-ppt icon" width="64" height="64" />
  <h1>jlu-academic-ppt</h1>
  <p>A deterministic academic PowerPoint compiler and agent skill for thesis defenses, lab seminars, and conference talks — with real SlideMasters, dual-channel scientific plotting (Origin + automatic no-Origin fallback), native OMML equations, and automated QA gates.</p>
  <p>
    <strong>English</strong> | <a href="README.zh-CN.md">中文</a>
  </p>
  <p>
    <a href="https://github.com/anning777/jlu-academic-ppt/actions/workflows/ci.yml"><img src="https://github.com/anning777/jlu-academic-ppt/actions/workflows/ci.yml/badge.svg" alt="CI" /></a>
    <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-blue.svg" alt="License: MIT" /></a>
    <img src="https://img.shields.io/badge/python-%3E%3D3.10-3776AB.svg" alt="Python 3.10+" />
    <img src="https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-4A72B8.svg" alt="Cross-platform" />
  </p>
</div>

<p align="center">
  <img src="docs/previews/showcase_layouts.png" alt="JLU Academic PPT layout showcase: cover, key claim, timeline, and native editable roadmap" width="96%" />
</p>

Turn a structured YAML deck specification (or a research paper via the bundled AI agent skill) into a clean, editable `.pptx` presentation, a synchronized Word speaker script (`.docx`) with mathematical derivations and Q&A preparation, publication-grade data figures, and an automated quality report — without fighting fragile templates or generic AI-looking slides.

## Features

- **Real PowerPoint SlideMasters & 3 Built-In Themes**: Generates native `slideMaster` and chapter-specific `slideLayout` definitions (`defense` for Jilin University thesis/proposal defenses, `seminar` for clean lab meetings, and `academic` for school-neutral conference talks) with brand SHA-256 verification and locked aspect ratios.
- **18 Content-Driven Academic Layouts**: Covers `cover`, `toc`, `key_claim`, `lit_matrix`, `timeline`, `framework`, `theory_result`, `top_bottom`, `hero_figure` (with `inset_zoom`), `dual_figure`, `prose_figure`, `figure_table`, `prose_table`, `metrics_grid`, `zones_analysis`, `gantt`, `achievements`, and `closing`. Cards and text panes size tightly to actual content and center vertically to prevent hollow whitespace.
- **6 Paper-Type Narrative Arcs & Cross-Slide Terminology Ledger**: Supports classifying papers (`methods`, `engineering`, `discovery`, `resource`, `empirical`, `review`) in `meta.storyline.paper_type` and locking canonical terms plus banned variants in `meta.storyline.terminology` — exported as a three-line reference table in the Word script and mechanically enforced across every slide, table, caption, and speaker note.
- **Dual-Channel Scientific Plotting (Origin + Automatic No-Origin Fallback)**: Binds directly to raw `.csv`, `.tsv`, or `.xlsx` datasets via `data_file` with SHA-256 provenance. Uses local **OriginPro** automatically on Windows when installed (600 DPI PNG + vector SVG + unified editable `.opju` project), and seamlessly switches to **Channel 2** (PowerPoint native editable Excel-backed charts + Matplotlib 300 DPI for complex multi-zone/dual-axis/histogram-fit plots) when Origin is absent or `--no-origin` is set.
- **Native Editable Diagrams, OMML Equations & Role-Based Typography**: Compiles technical roadmaps, dual-domain closed loops, and multi-step block flows as native editable PPTX shapes and connectors; converts LaTeX equations into native editable OMML (`<a14:m>` in PPTX and `<m:oMathPara>` in Word); locks `Noto Serif SC` / `Noto Sans SC` + `IBM Plex Sans` + `Times New Roman` + `Cambria Math` with explicit `<a:ea>` tags to prevent silent font fallback.
- **Animation-Preserving In-Place Editing & Overwrite Protection**: `build` tracks `.pptx` and `.opju` fingerprints to stop accidental overwrites of manual edits unless `--force` is passed; `inspect`, `diff`, and `patch` let you revise text, titles, table cells, or notes on existing or externally animated decks while preserving slide masters and `<p:timing>` animations byte-for-byte.
- **Two-Layer Automated QA Gates + Semantic Visual Discipline**: Gate 1 checks narrative hygiene, terminology drift, figure/table numbering, chapter transitions, duplicate TOCs, repetitive split streaks, and structural color discipline (timelines, roadmaps, and default cards stay uniformly JLU Blue, while inline red emphasis is reserved for concise key numbers/terms without imposing a rigid page-count quota); Gate 2 audits OOXML integrity, brand hashes, Chinese `<a:ea>` font locks, overlaps, footer overflow, hollow oversized cards, native Excel workbook/category consistency, and Origin provenance. On Windows with WPS Presentation installed, `--render` and `--pdf` export 1920×1080 previews, contact sheets, and portable PDFs.
- **Ready-to-Use AI Agent Skill (`skill/`)**: Ships with a modular, progressive-disclosure skill (`skill/SKILL.md`, 9 topic references, 3 style cards, 4 thin wrapper scripts, and 3 pre-exported `.pptx` master templates) compatible with Antigravity, Claude Code, Codex, and Cursor.

<p align="center">
  <img src="docs/previews/showcase_charts.png" alt="JLU Academic PPT scientific charts, native equations, dual-domain closed loop, and scaling-law analysis" width="96%" />
</p>

## Quick Start

### Prerequisites

- **Python 3.10+** and **[uv](https://docs.astral.sh/uv/)** (Windows, macOS, or Linux).
- **Recommended fonts** (for faithful CJK + Latin projection rendering and Chinese Matplotlib fallback figures): `Noto Serif SC`, `Noto Sans SC`, `IBM Plex Sans`, and `Cambria Math`. On Ubuntu/Debian Linux, install CJK fonts via `sudo apt install fonts-noto-cjk` so Matplotlib renders Chinese labels cleanly instead of fallback boxes.
- **Optional (Windows only)**:
  - **OriginPro** (2024–2027) for Channel 1 batch `.opju` + 600 DPI PNG + vector SVG output. Without Origin, `jlu-ppt` automatically uses Channel 2 (native PowerPoint charts + Matplotlib 300 DPI) with zero configuration.
  - **WPS Presentation** (or Microsoft PowerPoint) only if you pass `--render` or `--pdf`.

### 1. Clone and install

```bash
git clone https://github.com/anning777/jlu-academic-ppt.git
cd jlu-academic-ppt
uv sync --extra dev
```

### 2. Verify brand assets

```bash
uv run jlu-ppt verify-brand
```

### 3. Build the 18-layout showcase deck

```bash
# Works on Windows, macOS, and Linux (uses Origin if installed, otherwise auto-falls back to Channel 2)
uv run jlu-ppt build examples/layout_catalog.yaml -o output/layout_catalog --fail-on medium

# Force the no-Origin second channel explicitly on any machine
uv run jlu-ppt build examples/layout_catalog.yaml -o output/layout_catalog_fallback --no-origin --fail-on medium

# Windows with WPS installed: also export 1920x1080 PNGs, contact sheets, and portable PDF
uv run jlu-ppt build examples/layout_catalog.yaml -o output/layout_catalog --render --pdf --fail-on medium
```

Other built-in examples:

```bash
uv run jlu-ppt build examples/defense_demo.yaml -o output/defense_demo --fail-on medium
uv run jlu-ppt build examples/seminar_demo.yaml -o output/seminar_demo --fail-on medium
```

### 4. Install as an AI coding agent skill

Copy or symlink the `skill/` directory into your agent's global skills folder (for example `~/.gemini/config/skills/jlu-academic-ppt`, `~/.claude/skills/jlu-academic-ppt`, or `~/.codex/skills/jlu-academic-ppt`), and run commands from the cloned `jlu-academic-ppt` repository directory:

```powershell
# Windows (PowerShell): create parent directory if needed and link directly to the repository skill folder
New-Item -ItemType Directory -Force -Path "$HOME\.gemini\config\skills" | Out-Null
New-Item -ItemType Junction -Path "$HOME\.gemini\config\skills\jlu-academic-ppt" -Target "$PWD\skill"
```

```bash
# macOS / Linux: create parent directory if needed and symlink directly to the repository skill folder
mkdir -p "$HOME/.claude/skills"
ln -s "$PWD/skill" "$HOME/.claude/skills/jlu-academic-ppt"
```

## Dual-Channel Scientific Charts

All declarative `chart:` blocks follow a unified IEEE + Nature visual standard (left/bottom L-spines, outward ticks, subtle dashed horizontal gridlines, frameless legends, axis quantities with units, and color + linestyle + marker dual encoding).

| `render_mode` | Host with OriginPro (Channel 1) | Host without OriginPro or `--no-origin` / `JLU_PPT_NO_ORIGIN=1` (Channel 2) |
|---|---|---|
| `"auto"` *(default)* | Batch **OriginPro** export (600 DPI PNG + vector SVG + unified editable `.opju` + SHA-256 provenance manifest) | Automatic fallback: single-axis `bar` / `line` / `scatter` → **PowerPoint native editable chart** (embedded Excel); dual-axis, zones, annotations, `multi_zone`, `hist_fit`, or non-uniform numeric X on line charts → **Matplotlib 300 DPI PNG** |
| `"origin"` | Batch **OriginPro** export | Raises `OriginRenderError` (explicit `.opju` requirement is never silently downgraded) |
| `"native"` | PowerPoint native editable chart (validates supported features up front) | Same |
| `"image"` | Matplotlib 300 DPI PNG (supports all 5 chart kinds including `scatter` and dual Y-axes) | Same |

> **Note for Origin users**: Origin's COM server (`Origin.ApplicationSI`) runs as a single instance per machine — finish one `build` command before starting another.

## Usage & Customization

### Bind raw CSV / TSV / Excel data

```yaml
chart:
  kind: "bar"
  xlabel: "Active Learning Round"
  ylabel: "Discovery Precision (%)"
  data_file: "data/gnome_hit_rate.csv"   # supports .csv, .tsv, .xlsx (optional sheet:)
  x_col: "round"
  series:
    - { label: "Static Baseline", y_col: "baseline", color: "#5B6770" }
    - { label: "GNoME Structural", y_col: "structural", color: "#144399" }
```

### Replace the placeholder college emblem & name

The `defense` and `seminar` themes ship with a clean neutral footer placeholder (**`吉林大学 XX 学院`**) in `brand/jlu/college_emblem_placeholder.png` and `brand/jlu/college_wordmark_placeholder.png`. Before your real talk:

1. Replace those two transparent PNGs with your own college's emblem and wordmark, update `sha256`, `bytes`, `width`, `height`, and `aspect_ratio` for `college_emblem` and `college_wordmark` in `brand/jlu/manifest.json`, and update `meta.college` in your YAML (so the companion Word and Markdown scripts also show your college name), then run `uv run jlu-ppt verify-brand`.
2. Or hide the college footer by setting `show_college_brand: false` (or `theme: "academic"` for school-neutral decks) and updating or clearing `meta.college` in your YAML `meta:`.

### Switch themes and export standalone SlideMaster templates

Set `meta.theme` in your YAML to `"defense"`, `"seminar"`, or `"academic"` (school-neutral blue-white). To export standalone `.pptx` master templates into a fresh folder (existing files with the same names in the target folder will be overwritten):

```bash
uv run jlu-ppt export-templates -o output/templates
```

### Inspect, patch, and diff existing PPTX files

```bash
# Inspect slide masters, layouts, animations, and per-slide content hashes
uv run jlu-ppt inspect output/layout_catalog/layout_catalog.pptx

# Verify that only intended slides changed between two revisions
uv run jlu-ppt diff <old.pptx> <new.pptx> --allow 3 5

# Patch text/title/table cells/notes in place while keeping masters and <p:timing> animations intact
uv run jlu-ppt patch <deck.pptx> <ops.json> -o <patched.pptx>
```

### Run the automated test suite

```bash
# Standard run (uses Channel 2 automatically if Origin is absent)
uv run pytest -q
```

```powershell
# Explicitly test the no-Origin second channel on a Windows machine with Origin installed (PowerShell)
$env:JLU_PPT_NO_ORIGIN="1"; uv run pytest -q; Remove-Item Env:JLU_PPT_NO_ORIGIN
```

## Project Structure

```text
jlu-academic-ppt/
├── src/jlu_ppt/              # Deterministic compiler, SlideMasters, charts, diagrams, OMML, QA, CLI
│   ├── builder.py            # 18-layout slide compiler & channel provenance tagging
│   ├── masters.py            # Real PowerPoint SlideMaster & chapter layout generator
│   ├── origin_charts.py      # Channel 1: OriginPro batch engine (.opju + 600 DPI PNG + SVG)
│   ├── native_charts.py      # Channel 2a: PowerPoint native editable charts (embedded Excel)
│   ├── charts.py             # Channel 2b: Matplotlib 300 DPI dual-axis scientific plots
│   ├── native_diagrams.py    # Editable native roadmaps, block flows, dual loops & inset zoom
│   ├── ooxml.py              # Native OMML math compiler, rich text & three-line tables
│   ├── qa.py                 # Gate 1 (content/terminology/rhythm) & Gate 2 (OOXML/data/brand)
│   ├── inspect_diff.py       # Slide inspection, per-slide hash diff & manual-edit protection
│   ├── editor.py             # Animation-preserving in-place PPTX patcher
│   └── script_gen.py         # Companion Markdown & Word (.docx) speaker script compiler
├── skill/                    # Modular AI agent skill (SKILL.md + 9 references + 3 styles + templates)
├── brand/jlu/                # Official JLU visual assets & SHA-256 manifest
├── examples/                 # layout_catalog.yaml (all 18 layouts), defense_demo.yaml, seminar_demo.yaml
├── docs/previews/            # Rendered showcase previews
└── tests/                    # Automated schema, OOXML, chart, QA, editing, and docs guard tests
```

## FAQ

- **Can I use this without OriginPro or on macOS / Linux?**
  Yes. By default (`render_mode: "auto"`), `jlu-ppt` detects whether OriginPro COM is available and automatically switches to Channel 2 (PowerPoint native editable charts + Matplotlib 300 DPI). You can also force Channel 2 anywhere via `--no-origin` or `JLU_PPT_NO_ORIGIN=1`.
- **Can I use this for non-Jilin University talks?**
  Yes. Set `meta.theme: "academic"` in your YAML to use the clean blue-white academic layout without any university logos or campus imagery.
- **Does `--render` or `--pdf` work on macOS / Linux?**
  No — `--render` and `--pdf` automate local Windows WPS Presentation / PowerPoint via COM. Building `.pptx`, `.docx`, Markdown scripts, QA reports, and Channel 2 charts works on all platforms without Office or WPS installed.
- **Why did `build` stop with an overwrite warning?**
  If the output `.pptx` (or `.opju` during an Origin build) was manually edited after the last build or lacks a build fingerprint, `build` stops to protect your manual edits. Back up your file or pass `--force` to overwrite intentionally.

## Contributing & Feedback

Bug reports, layout suggestions, and pull requests are welcome via [GitHub Issues](https://github.com/anning777/jlu-academic-ppt/issues) and [Pull Requests](https://github.com/anning777/jlu-academic-ppt/pulls).

## Credits & Brand Notice

- **Jilin University Brand Assets**: Official emblems, calligraphy wordmarks, mottos, and campus imagery under `brand/jlu/` originate from the Jilin University Publicity Department (`xcb.jlu.edu.cn`). They remain the property of Jilin University, are **not** covered by the MIT license, and are bundled solely for non-commercial academic presentations. The bottom-right college emblem/wordmark ships as a neutral placeholder (`吉林大学 XX 学院`) for users to replace with their own college assets.
- **Showcase Example Adaptation**: Built-in example YAML decks (`examples/*.yaml`) and preview figures adapt publicly published results from Merchant et al., *"Scaling deep learning for materials discovery"*, *Nature* 624, 80–85 (2023), DOI: `10.1038/s41586-023-06735-9`, solely to demonstrate the 18 layouts and scientific chart engines.
- **Open-Source Fonts**: Built around Google/Adobe `Noto Serif SC`, `Noto Sans SC`, and IBM `IBM Plex Sans`.

## License

All source code, schemas, scripts, tests, and documentation are released under the [MIT License](LICENSE). See the Brand Asset Notice in `LICENSE` for `brand/jlu/`.
