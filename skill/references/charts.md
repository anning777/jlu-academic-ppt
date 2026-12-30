# 科研统计图表规范（Charts — Origin 优先 + 无 Origin 自动第二通道）

数据真实性与科研级可编辑性是核心验收标准：全部声明式统计图默认采用**双通道自动路由**——在已安装本机 **Origin 2027**（Windows）的环境中优先走第一通道（`origin_charts.py` 批量出图，导出 **600 DPI 高清 PNG** + **矢量 SVG** + 可双击修改数据与拟合的 **`<stem>_origin.opju` 工程** + **`<stem>_origin_manifest.json` 溯源清单**）；在未安装 Origin 的环境（macOS、Linux 或普通 Windows）或传入 `--no-origin` / `JLU_PPT_NO_ORIGIN=1` 时，自动无缝切换至**第二通道**，绝不因缺少 Origin 报错。

## 1. 双通道引擎路由与真实数据绑定

`ChartSpec.render_mode` 默认 `"auto"`（由 `schema.py:should_use_origin_chart` 与 `should_use_native_chart` 统一判定）：

| 模式 | 有 Origin 环境（第一通道） | 无 Origin 或 `--no-origin`（第二通道） |
|---|---|---|
| `"auto"`（默认） | **Origin 2027 批量出图**（全部 5 类图表，输出 600 DPI PNG + SVG + `.opju` + SHA-256 溯源清单） | **自动无缝降级**：简单单轴 `bar` / `line` / `scatter` → **PowerPoint 原生可编辑图表**（内嵌 Excel 数据表）；含双纵轴/分区色带/箭头标注/非等距横轴或 `multi_zone`/`hist_fit` → **Matplotlib 300 DPI 科研高清图** |
| `"origin"`（显式强制） | **Origin 2027 批量出图** | 明确报错（`OriginRenderError`），绝不静默降级用户强制要求的 `.opju` 交付 |
| `"native"`（显式指定） | PowerPoint 原生可编辑图表（含双轴/色带/标注等不支持特性时直接校验拦截） | 同左 |
| `"image"`（显式指定） | Matplotlib 300 DPI 科研高清图（支持全部 5 类图表，含 `scatter`） | 同左 |

**原始数据直连（推荐）**：在 `chart:` 下通过 `data_file` 绑定真实实验数据文件（`.csv` / `.tsv` / `.xlsx`，可配 `sheet`、`x_col` 与系列级 `y_col` / `x_col`），加载阶段自动计算文件 SHA-256 并写入 Origin 工作表注释与溯源清单，保证论文与 PPT 同源可核查。

## 2. 统一 IEEE + Nature 投影融合样式

无论 Origin 还是显式指定的其他后端，均严格对齐 `tokens.py:FIGURE_STYLE`：
- **坐标系**：L 型左/下双脊柱（隐藏上/右外框，双纵轴保留右轴），刻度向外（`out`），仅纵轴保留浅灰虚线微网格（`#E2E8F0`），图外无框；
- **物理量与单位**：`xlabel`、`ylabel`（及双轴的 `ylabel_right`）必须标明物理量与单位（由 `qa.py:chart_missing_axis_label` 守卫）；
- **色盲与灰度双通道**：多条曲线必须同时区分颜色、线型与数据点标记（由 `qa.py:chart_missing_dual_encoding` 守卫）；
- **无边框图例与字体锁定**：图例去外框，中文使用 `Noto Sans SC`（思源黑体）、英文与数字使用 `IBM Plex Sans`；
- **数据一致性校验**：Origin 模式下 Gate 2 自动校验 `.opju` 工程、600 DPI PNG/SVG 产物与每幅图的数据 SHA-256 / 原始文件 SHA-256 一致（`origin_provenance_mismatch`）；原生图表模式下自动校验内嵌 `<c:numCache>` 与 Excel 工作簿三方一致（`chart_data_mismatch`）。

## 3. 图注与数据来源

图注必须是简洁客观的学术名词短语（≤ 26 字，如 `图 7  不同训练规模下的形成能误差对比`），严禁写入「自绘」「据原文……绘制」「原文 Fig.」「精确值绘制」等自述元说明（由 `qa.py:ai_caption_style` 与 `caption_too_long` 拦截）；原始出处请写入 `data_file`、`source_note` 或 `evidence` 字段。
