# 字体、中文排版与数学公式规范（Typography）

## 1. 分角色学术字体体系（国自然宋黑标杆）

所有主题在母版 `a:fontScheme` 与每个文本 run 中同时锁定东亚字体 `<a:ea>` 与拉丁字体 `<a:latin>`，防止在 WPS 或 PowerPoint 上静默回退到宋体或 Calibri：
- **大标题 / 章节名 / 封面主标题**：`Noto Serif SC`（思源宋体 Bold）+ `IBM Plex Sans`；
- **正文 / 表格 / 卡片 / 原生图表 / 流程图**：`Noto Sans SC`（思源黑体）+ `IBM Plex Sans`；
- **学术引文（英文文献）**：`Times New Roman`；
- **数学公式**：`Cambria Math`（原生可编辑 OMML）。

跨机答辩汇报时建议附加 `--pdf` 同步导出便携 PDF 作为现场兜底。

## 2. 克制标红与行内上下标

- **标红语法 `==关键词==`**：只落最关键的**核心术语、参数阈值或核心数值**，单处不超过 12 字、不含逗号/句号等句内停顿标点、单段标红占比不超过 28%（由 `qa.py:overlong_red_emphasis` 拦截），绝不整句标红；
- **蓝色强调 `**术语**`**：用于二级概念高亮；在深蓝底色（如封面、章节过渡左侧栏）上引擎会自动将强调墨色护底为纯白粗体，避免蓝底蓝字失效；
- **行内上下标 `_{下标}` / `^{上标}`**：如 `P_{t}^{shed}`、`s_{i}^{arr}`、`θ = 10^{-2}`，引擎自动转换为 PowerPoint 与 Word 原生基线上下标，切勿手写压平的 `Pt` 或 `10-2`。

## 3. 原生可编辑 OMML 公式

- 在 YAML 的 `equations` 列表中统一写标准 LaTeX（无需包裹 `$`），例如 `\min \sum_{t \in \mathcal{T}} c_t^{\mathrm{shed}} P_t^{\mathrm{shed}}`；
- 引擎经 `ooxml.py` 转为原生 `<a14:m>`（PPTX）与 `<m:oMathPara>`（Word `.docx`），在 WPS 与 PowerPoint 中均可双击直接编辑；
- 若使用了暂不支持的 LaTeX 宏命令导致降级，Gate 1 & Gate 2 会立即报 `high` 级 `unsupported_omml_syntax` 拦下，避免公式静默乱码。

## 4. 投影可读字号下限

- 正文区最小可读字号 **11 pt**（由 `qa.py:font_too_small` 守卫，低于 9 pt 报 `high`）；
- 图注与表题统一采用 `11.5 pt` 深灰（`#374151`），表注 `11 pt`；
- 光栅化科研配图放到幻灯片上后，按缩放比例折算的等效投屏字号不得低于 **8.5 pt**（由 `qa.py:raster_text_too_small` 守卫）。
