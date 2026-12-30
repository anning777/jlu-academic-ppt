---
name: jlu-academic-ppt
description: 使用吉林大学蓝白学术 PPT 确定性范式（jlu-academic-ppt）制作或局部修改学术组会、开题、中期与学位答辩 PPT。支持按 6 类论文体裁选定叙事弧线、建立跨页术语台账（含 Gate 1 一致性自动拦截与 Word 台账输出）、真实 PowerPoint 母版与分章版式、双通道科研绘图（本机已安装 Origin 时优先批量交付可编辑 .opju + 600 DPI PNG + SVG；无 Origin 环境自动无缝降级为 PowerPoint 原生可编辑图表 + Matplotlib 300 DPI，支持 CSV/Excel 原始数据溯源）、原生可改流程图/路线图、原生 OMML 公式、三线表、配套逐页 Word 讲稿，以及两层自动与可选 WPS 实机看图审查；凡需要制作、改版、局部修改或质检高质量学术 PPT（组会PPT、论文汇报、开题答辩、中期考核、毕业答辩）时都应触发本技能。
---

# 吉林大学学术 PPT 确定性范式（主入口）

本技能采用**模块化按需加载**设计：先判断当前任务属于哪一类，只读取对应参考模块，避免一次加载全部规则造成上下文稀释。请在已克隆并安装好依赖的 `jlu-academic-ppt` 仓库根目录（`<repo-root>`）下执行 `uv run jlu-ppt ...`。

## 第 1 步：任务判断与模块路由

| 任务类型 | 必读模块 | 可选模块 |
|---|---|---|
| **从零制作新汇报**（论文精读组会 / 开题 / 中期 / 学位答辩） | `references/storytelling.md` → `references/layouts.md` → `references/quality.md` + 对应 `styles/*.md` | 含数据图读 `references/charts.md`；含路线图/流程图读 `references/diagrams.md`；含论文原图/局部放大读 `references/images.md`；需要字体/公式细节读 `references/typography.md` |
| **局部修改已有汇报**（重排单页 / 拆页 / 换风格 / 改结论标题 / 保留动画改文字） | `references/editing.md` → `references/quality.md` | 涉及换版式补读 `references/layouts.md`；换风格补读目标 `styles/*.md` |
| **仅做视觉规范核查或质检** | `references/design.md` → `references/quality.md` | 涉及排版或图表问题补读 `references/typography.md` / `references/charts.md` |

风格选择（`styles/`）：
- 正式开题 / 中期 / 学位答辩 → `styles/jlu-defense.md`（`theme: "defense"`）
- 日常课题组汇报 / 文献精读 → `styles/jlu-seminar.md`（`theme: "seminar"`）
- 校外学术会议 / 不挂校徽的通用蓝白学术汇报 → `styles/academic-neutral.md`（`theme: "academic"`）

## 第 2 步：标准四阶段工作流（新建汇报）

1. **体裁判定、术语台账与叙事策划（先立逻辑，不急着排页）**：按 `references/storytelling.md` 先判定论文体裁（`storyline.paper_type`: `methods` / `engineering` / `discovery` / `resource` / `empirical` / `review`）并一句话告知用户；抽出核心方法名、模型缩写、指标与符号写入 `storyline.terminology` 锁定统一写法；再定 `core_thesis`、`chapter_logic` 与每页 `message` / `evidence`，划清「上页面的视觉与要点」与「进 Word 讲稿的推导、术语台账与问答」。
2. **编写声明式结构稿 `deck.yaml`**：按 `references/layouts.md` 由内容与体裁选定 18 种版式之一；封面后直达 `PART 01`（不叠双目录），多章切换间放章节过渡页（`layout: toc` + `section_index`），错开连续同向左右分栏；数据图默认 `"auto"` 走双通道路由——本机已装 **Origin**（Windows）时优先批量输出 600 DPI PNG + 矢量 SVG + 统一 `.opju` 工程（支持 `data_file` 绑定 CSV/Excel 原始数据），无 Origin 环境或传入 `--no-origin` 时自动无缝降级为「PowerPoint 原生可编辑图表 + Matplotlib 300 DPI 高清图」；技术路线图与流程图默认走 PowerPoint 原生可编辑形状。
3. **编译 + 第一层程序门禁 + 可选渲染**：
   ```bash
   # 在 <repo-root> 下运行（Windows 若已装 WPS 可追加 --render --pdf）
   uv run jlu-ppt build path/to/deck.yaml -o output/run_name --fail-on medium
   ```
   引擎会自动校验品牌资产 SHA-256 指纹、生成真实母版与分章版式、按当前环境自动选择 Origin 或无 Origin 第二通道绘制全部数据图、跑完 Gate 1（含术语一致性与防刻板节奏检查）与 Gate 2（含防空旷大框、页脚不越线与数据一致性检查），并同步产出含统一术语台账的配套逐页 Word 讲稿；Windows + WPS 环境下追加 `--render --pdf` 即可静默导出 1920×1080 逐页图与便携 PDF。
4. **第二层逐页视觉复审与交付**：按 `references/quality.md` 的 6 项视觉核验清单逐页检查缩略拼图与关键单页，零瑕疵后交付 `.pptx`、配套 `_script.docx`、以及按通道产出的 `_origin.opju`（含 600 DPI PNG/SVG）或 `.pdf`。

## 第 3 步：局部修改快捷路由

- **改本范式生成的稿件**：只改 `deck.yaml` 目标页 → 重编（`build` 自动检测 `.pptx` 与 `.opju` 是否被手工改过，防止静默覆盖）→ 用 `uv run jlu-ppt diff <旧版.pptx> <新版.pptx> --allow <页码>` 证明未涉及页面零改动。
- **改外部或已手工加动画的 `.pptx`**：先用 `uv run jlu-ppt inspect deck.pptx` 查清母版、动画与页号 → 用 `uv run jlu-ppt patch deck.pptx ops.json -o out.pptx` 原地只改目标页文字/表格/备注，原封保留母版、动画与其余页面。

## 核心脚本与资产位置

- 命令行工具：`uv run jlu-ppt build / qa / render / inspect / diff / patch / export-templates / verify-brand`
- 薄封装脚本入口：`scripts/build.py`、`scripts/inspect_pptx.py`、`scripts/render.py`、`scripts/audit.py`
- 真实母版模板：`assets/templates/`（`jlu_defense_master.pptx`、`jlu_seminar_master.pptx`、`academic_master.pptx`）
- 标杆案例与全版式目录：`assets/examples/README.md`（指向仓库 `examples/` 下的全 18 版式样板集与答辩/组会示例）
