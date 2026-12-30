<div align="center">
  <img src="assets/icon.svg" alt="jlu-academic-ppt 图标" width="64" height="64" />
  <h1>jlu-academic-ppt</h1>
  <p>面向开题、中期、学位答辩与课题组会的确定性学术 PPT 编译引擎与智能体技能包——内置真实母版、双通道科研绘图（Origin 优先 + 无 Origin 自动降级）、原生可编辑公式与流程图，以及两层自动质量门禁。</p>
  <p>
    <a href="README.md">English</a> | <strong>中文</strong>
  </p>
  <p>
    <a href="https://github.com/anning777/jlu-academic-ppt/actions/workflows/ci.yml"><img src="https://github.com/anning777/jlu-academic-ppt/actions/workflows/ci.yml/badge.svg" alt="CI" /></a>
    <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-blue.svg" alt="License: MIT" /></a>
    <img src="https://img.shields.io/badge/python-%3E%3D3.10-3776AB.svg" alt="Python 3.10+" />
    <img src="https://img.shields.io/badge/platform-Windows%20%7C%20macOS%20%7C%20Linux-4A72B8.svg" alt="跨平台" />
  </p>
</div>

<p align="center">
  <img src="docs/previews/showcase_layouts.png" alt="版式预览：封面、核心观点页、演进时间轴与原生可编辑技术路线图" width="96%" />
</p>

只需编写一份声明式 YAML 结构稿（或通过内置智能体技能直接从论文生成），即可一次编译出清爽可编辑的 `.pptx`、配套逐页 Word 讲稿（`.docx`，含公式推导与问答准备）、符合期刊规范的科研配图及自动化质检报告，告别易跑版模板与千篇一律的 AI 套话排版。

## 核心功能

- **真实 PowerPoint 母版与三套主题**：自动构建原生 `slideMaster` 与分章 `slideLayout`（`defense` 吉林大学正式答辩版、`seminar` 清爽课题组会版、`academic` 不挂校徽的通用蓝白会议版），编译时自动校验 `brand/jlu/` 资产 SHA-256 指纹并锁定原图长宽比。
- **18 种内容驱动学术版式**：覆盖封面封底（`cover` / `closing`）、章间过渡（`toc`）、核心观点（`key_claim`）、文献分类矩阵（`lit_matrix`）、演进时间轴（`timeline`）、技术路线图（`framework`）、理论公式与结果（`theory_result`）、宽图上下分栏（`top_bottom`）、整幅大图与局部放大（`hero_figure` + `inset_zoom`）、双大图并列（`dual_figure`）、自适应图文（`prose_figure`）、图表对照（`figure_table`）、文表对照（`prose_table`）、指标网格（`metrics_grid`）、分区压力分析（`zones_analysis`）、进度甘特图（`gantt`）与成果清单（`achievements`）。卡片与面板按实际内容紧致计算高度并垂直居中，避免空旷大框。
- **6 类论文体裁叙事骨架与跨页术语台账**：支持在 `meta.storyline.paper_type` 中指定论文体裁（`methods` / `engineering` / `discovery` / `resource` / `empirical` / `review`），在 `meta.storyline.terminology` 中锁定标准术语与禁用变体——自动生成 Word 讲稿开头的「统一术语台账」三线表，并由门禁在全稿标题、正文、表格、图注与讲稿中拦截术语漂移。
- **双通道科研绘图（Origin 优先 + 无 Origin 自动降级）**：支持通过 `data_file` 直连 `.csv` / `.tsv` / `.xlsx` 原始实验数据并计算 SHA-256 溯源。Windows 本机已装 **OriginPro** 时自动走第一通道（600 DPI PNG + 矢量 SVG + 统一可编辑 `.opju` 工程）；未安装 Origin（macOS / Linux / 普通 Windows）或传入 `--no-origin` 时自动无缝切换至**第二通道**（PowerPoint 原生可编辑 Excel 图表 + Matplotlib 300 DPI 高清图），跨平台自动适配、无需安装 Origin。
- **原生可编辑图形、OMML 公式与分角色字体**：技术路线图、双域交互闭环与横向多步流程图默认编译为可双击修改的原生形状与连接箭头；LaTeX 公式自动编译为原生可编辑 OMML（PPTX `<a14:m>` 与 Word `<m:oMathPara>`）；锁定 `Noto Serif SC` / `Noto Sans SC` + `IBM Plex Sans` + `Times New Roman` + `Cambria Math` 并全量写入 `<a:ea>` 防止回退。
- **保留动画的原地改稿与防覆盖保护**：`build` 自动记录 `.pptx` 与 `.opju` 指纹，检测到手工修改时阻止覆盖（确认后传 `--force`）；`inspect` / `diff` / `patch` 支持原地修改已有或带自定义动画的 `.pptx`，逐字节保留原母版与 `<p:timing>` 动画树。
- **两层自动质量门禁 + 按语境克制配色**：Gate 1 拦截 AI 套话、术语变体、图号/表号跳号、缺章间过渡、连续双目录、连续 3 页同向左右分栏、过长整句标红及演进时间轴/技术路线图的无必要染红（要点卡片默认纯蓝，正文标红按内容重点精准使用而不做一刀切页数限制，`zones_analysis` 默认纯蓝白编号解析卡）；Gate 2 核验 OOXML 包结构、校徽指纹、中文 `<a:ea>` 锁定、元素重叠、正文越过页脚线、空旷超大卡片、原生工作簿与横轴分类三方一致，以及 Origin 溯源。Windows 且安装 WPS 时可追加 `--render` / `--pdf` 导出 1920×1080 逐页图、缩略拼图与便携 PDF。
- **开箱即用的智能体技能包（`skill/`）**：提供按需渐进加载的完整技能目录（`skill/SKILL.md`、9 份专项参考、3 套风格卡、4 个薄脚本入口及 3 套独立 `.pptx` 母版模板），可直接挂载到 Antigravity、Claude Code、Codex 或 Cursor。

<p align="center">
  <img src="docs/previews/showcase_charts.png" alt="科研图表预览：原生公式配折线、双域求解闭环、柱图三线表对照与蓝白缩放规律解析" width="96%" />
</p>

## 快速开始

### 运行前提

- **Python 3.10+** 与 **[uv](https://docs.astral.sh/uv/)**（支持 Windows、macOS、Linux）。
- **推荐字体**（用于高还原中英混排投影效果及中文 Matplotlib 降级图）：`Noto Serif SC`（思源宋体）、`Noto Sans SC`（思源黑体）、`IBM Plex Sans` 与 `Cambria Math`。在 Ubuntu / Debian Linux 上绘制中文降级图时，建议先运行 `sudo apt install fonts-noto-cjk` 安装中文字体，避免中文标签显示为方框。
- **可选依赖（仅 Windows）**：
  - **OriginPro**（2024–2027）：启用第一通道批量产出 `.opju` + 600 DPI PNG + 矢量 SVG。没有 Origin 时无需任何配置，自动走第二通道。
  - **WPS 演示**（或 Microsoft PowerPoint）：仅在传入 `--render` 或 `--pdf` 时需要。

### 1. 克隆并安装依赖

```bash
git clone https://github.com/anning777/jlu-academic-ppt.git
cd jlu-academic-ppt
uv sync --extra dev
```

### 2. 校验品牌资产指纹

```bash
uv run jlu-ppt verify-brand
```

### 3. 编译全 18 版式样板集

```bash
# Windows / macOS / Linux 通用（有 Origin 自动走第一通道，无 Origin 自动降级第二通道）
uv run jlu-ppt build examples/layout_catalog.yaml -o output/layout_catalog --fail-on medium

# 显式强制走无 Origin 第二通道
uv run jlu-ppt build examples/layout_catalog.yaml -o output/layout_catalog_fallback --no-origin --fail-on medium

# Windows 且已装 WPS：同步导出 1920x1080 逐页图、缩略拼图与防跑版 PDF
uv run jlu-ppt build examples/layout_catalog.yaml -o output/layout_catalog --render --pdf --fail-on medium
```

也可直接体验内置答辩与组会示例：

```bash
uv run jlu-ppt build examples/defense_demo.yaml -o output/defense_demo --fail-on medium
uv run jlu-ppt build examples/seminar_demo.yaml -o output/seminar_demo --fail-on medium
```

### 4. 作为智能体技能安装

将仓库中的 `skill/` 目录复制或软链接到你的智能体全局技能目录（如 `~/.gemini/config/skills/jlu-academic-ppt`、`~/.claude/skills/jlu-academic-ppt` 或 `~/.codex/skills/jlu-academic-ppt`），并在已克隆的 `jlu-academic-ppt` 仓库目录下执行编译命令：

```powershell
# Windows (PowerShell)：若父目录不存在先创建，再通过目录联接直连仓库 skill 目录
New-Item -ItemType Directory -Force -Path "$HOME\.gemini\config\skills" | Out-Null
New-Item -ItemType Junction -Path "$HOME\.gemini\config\skills\jlu-academic-ppt" -Target "$PWD\skill"
```

```bash
# macOS / Linux：若父目录不存在先创建，再通过符号链接直连仓库 skill 目录
mkdir -p "$HOME/.claude/skills"
ln -s "$PWD/skill" "$HOME/.claude/skills/jlu-academic-ppt"
```

## 双通道科研绘图说明

全部声明式 `chart:` 统一遵守 IEEE + Nature 融合绘图标准（左/下 L 型双脊柱、向外刻度、浅灰水平虚线微网格、无边框图例、坐标轴物理量+单位、颜色+线型+标记双通道区分）。

| `render_mode` | 已安装 OriginPro 的主机（第一通道） | 未安装 OriginPro 或 `--no-origin` / `JLU_PPT_NO_ORIGIN=1`（第二通道） |
|---|---|---|
| `"auto"` *（默认）* | **OriginPro 批量出图**（600 DPI PNG + 矢量 SVG + 统一可编辑 `.opju` 工程 + SHA-256 溯源清单） | **自动无缝降级**：简单单轴 `bar` / `line` / `scatter` → **PowerPoint 原生可编辑图表**（内嵌 Excel）；双纵轴、分区色带、标注、`multi_zone`、`hist_fit` 或折线图非等距数值横轴 → **Matplotlib 300 DPI 高清图** |
| `"origin"` | **OriginPro 批量出图** | 明确抛出 `OriginRenderError`（绝不静默降级显式要求的 `.opju` 交付） |
| `"native"` | PowerPoint 原生可编辑图表（提前校验不支持特性） | 同左 |
| `"image"` | Matplotlib 300 DPI 高清图（全支持 5 类图表，含 `scatter` 与双纵轴） | 同左 |

> **Origin 单实例提示**：Origin COM 服务（`Origin.ApplicationSI`）在同一台机器上为单实例，请等上一条 `build` 命令结束后再启动下一条。

## 用法与定制

### 直连 CSV / TSV / Excel 原始实验数据

```yaml
chart:
  kind: "bar"
  xlabel: "主动学习轮次"
  ylabel: "稳定晶体命中率 (%)"
  data_file: "data/gnome_hit_rate.csv"   # 支持 .csv / .tsv / .xlsx（可配 sheet:）
  x_col: "round"
  series:
    - { label: "静态基线", y_col: "baseline", color: "#5B6770" }
    - { label: "GNoME 结构通道", y_col: "structural", color: "#144399" }
```

### 替换右下角学院占位徽标与院名

`defense` 与 `seminar` 主题在右下角默认内置中性占位资产（**「吉林大学 XX 学院」**，位于 `brand/jlu/college_emblem_placeholder.png` 与 `brand/jlu/college_wordmark_placeholder.png`）。正式汇报前请按需替换：

1. 将上述两张透明底 PNG 替换为本学院官方院徽与院名，同步更新 `brand/jlu/manifest.json` 中 `college_emblem`、`college_wordmark` 的 `sha256`、`bytes`、`width`、`height` 与 `aspect_ratio`，并修改 YAML 中的 `meta.college`（使配套 Word 与 Markdown 讲稿同步显示本学院名称），随后运行 `uv run jlu-ppt verify-brand` 校验通过。
2. 如无需显示学院落款，可在 YAML 的 `meta:` 中设置 `show_college_brand: false`（或直接使用无校徽通用主题 `theme: "academic"`），并按需更新或清空 `meta.college`。

### 切换主题与导出独立母版模板

在 YAML 的 `meta.theme` 中切换 `"defense"`、`"seminar"` 或 `"academic"`（无校徽通用蓝白风）。如需将三套可复用母版模板导出至独立目录（注意：目标目录中同名文件会被直接覆盖）：

```bash
uv run jlu-ppt export-templates -o output/templates
```

### 检视、比对与原地修改已有 PPTX

```bash
# 检视母版、版式、动画与每页指纹
uv run jlu-ppt inspect output/layout_catalog/layout_catalog.pptx

# 按页比对两份自备 PPTX，确认未涉及页面零改动（请替换为实际路径）
uv run jlu-ppt diff <旧版.pptx> <新版.pptx> --allow 3 5

# 原地修改文字/标题/表格/备注，逐字节保留母版与 <p:timing> 动画
uv run jlu-ppt patch <deck.pptx> <ops.json> -o <patched.pptx>
```

### 运行自动化测试

```bash
# 常规运行（无 Origin 环境自动走第二通道）
uv run pytest -q
```

```powershell
# 在已安装 Origin 的 Windows 上显式测试无 Origin 第二通道（PowerShell）
$env:JLU_PPT_NO_ORIGIN="1"; uv run pytest -q; Remove-Item Env:JLU_PPT_NO_ORIGIN
```

## 项目结构

```text
jlu-academic-ppt/
├── src/jlu_ppt/              # 确定性编译器、真母版、双通道绘图、原生流程图、OMML、质检与 CLI
│   ├── builder.py            # 18 种版式编译与 PPTX 绘图通道身份写入
│   ├── masters.py            # 真实 PowerPoint SlideMaster 与分章版式构建
│   ├── origin_charts.py      # 第一通道：OriginPro 批量引擎（.opju + 600 DPI PNG + SVG）
│   ├── native_charts.py      # 第二通道 a：PowerPoint 原生可编辑图表（内嵌 Excel）
│   ├── charts.py             # 第二通道 b：Matplotlib 300 DPI 双纵轴科研绘图
│   ├── native_diagrams.py    # 原生可编辑技术路线图、多步流程图、双域闭环与局部放大
│   ├── ooxml.py              # 原生 OMML 数学公式、富文本与三线表编译
│   ├── qa.py                 # Gate 1（内容/术语/节奏）与 Gate 2（OOXML/数据/品牌）门禁
│   ├── inspect_diff.py       # 结构检视、按页哈希比对与手改防覆盖守卫
│   ├── editor.py             # 保留动画的原地 PPTX 补丁器
│   └── script_gen.py         # 配套 Markdown 与 Word (.docx) 逐页讲稿生成器
├── skill/                    # 模块化智能体技能包（SKILL.md + 9 份参考 + 3 套风格 + 母版模板）
├── brand/jlu/                # 吉林大学官方标识资产与 SHA-256 清单
├── examples/                 # layout_catalog.yaml（全 18 版式）、defense_demo.yaml、seminar_demo.yaml
├── docs/previews/            # 渲染效果预览图
└── tests/                    # 自动化结构校验、OOXML、图表、门禁、编辑与文档守卫测试
```

## 常见问题

- **没有安装 OriginPro，或者使用 macOS / Linux 能正常运行吗？**
  可以。默认 `render_mode: "auto"` 会自动检测主机是否安装 OriginPro；未检测到时自动切换到第二通道（PowerPoint 原生可编辑图表 + Matplotlib 300 DPI），也可随时通过 `--no-origin` 或 `JLU_PPT_NO_ORIGIN=1` 手动启用第二通道。
- **不是吉林大学的汇报可以用吗？**
  可以。在 YAML 中设置 `meta.theme: "academic"` 即可使用无校徽、无校园背景的通用蓝白学术风格，其余 18 种版式、公式、图表与质检能力完全一致。
- **macOS / Linux 支持 `--render` 和 `--pdf` 吗？**
  不支持。`--render` 与 `--pdf` 依赖 Windows 本机 WPS 演示或 PowerPoint 的 COM 接口；其余全部功能（编译 `.pptx`、生成 `.docx`/Markdown 讲稿、第二通道科研绘图、Gate 1/2 质检及 `inspect`/`diff`/`patch`）均跨平台零 Office 依赖。
- **为什么重新 `build` 时提示存在手工编辑冲突？**
  如果目标 `.pptx`（或 Origin 构建时的 `.opju`）在上次编译后被手工改过，或缺少构建指纹记录，`build` 会主动阻止覆盖以保护手工修改。确认需要覆盖时先备份再追加 `--force`。

## 参与贡献与反馈

欢迎通过 [GitHub Issues](https://github.com/anning777/jlu-academic-ppt/issues) 提交问题和建议，或通过 [Pull Requests](https://github.com/anning777/jlu-academic-ppt/pulls) 贡献新功能与修复。

## 致谢与品牌声明

- **吉林大学标识资产**：`brand/jlu/` 目录下的校徽、郭沫若体校名、校训与校园实景源自吉林大学党委宣传部（`xcb.jlu.edu.cn`），其知识产权归属吉林大学，**不包含在 MIT 开源许可范围内**，仅限校内非商业学术交流与汇报使用；右下角学院徽标与院名默认采用中性占位图（`吉林大学 XX 学院`），请使用者自行替换为本学院资产。
- **示例样板改编来源**：仓库内置示例（`examples/*.yaml`）与效果预览图改编自公开论文 Merchant et al., *"Scaling deep learning for materials discovery"*, *Nature* 624, 80–85 (2023)（DOI: `10.1038/s41586-023-06735-9`），仅用于展示 18 种版式与科研绘图效果。
- **开源字体**：排版规范基于 Google / Adobe 思源宋体（`Noto Serif SC`）、思源黑体（`Noto Sans SC`）与 IBM `IBM Plex Sans`。

## 许可证

本仓库全部源代码、脚本、结构规范、测试与文档均采用 [MIT License](LICENSE) 开源许可；`brand/jlu/` 标识资产的适用边界详见 `LICENSE` 末尾的品牌声明。
