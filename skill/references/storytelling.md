# 内容策划与叙事规范（Storytelling）

写结构稿前必须先完成叙事策划。PPT 的核心价值不是把论文段落搬上屏幕，而是让听众在 10–25 分钟内跟紧一条清晰的学术论证主线，且全稿术语前后完全一致。

## 1. 先判论文体裁，再定叙事弧线（`storyline.paper_type`）

从论文、开题或实验笔记起草 PPT 时，先按主导论证方式归入以下 6 类之一，向用户一句话确认体裁后再落章节与版式（切勿千篇一律硬套同一顺序）：

| `paper_type` | 适用论文 / 汇报类型 | 推荐章间叙事弧线 | 高频推荐版式组合 |
|---|---|---|---|
| `methods` | 方法 / 算法 / 建模 / 博弈与优化 | 问题痛点 → 建模与求解机理 → 对比与消融实验 → 边界与泛化 | `key_claim` / `framework` / `theory_result` / `top_bottom` / `figure_table` / `prose_figure` |
| `engineering` | 工程设计 / 材料 / 能源与系统控制 | 工况瓶颈 → 结构或控制方案 → 多工况表征与实证 → 工程落地与局限 | `key_claim` / `hero_figure` / `dual_figure` / `zones_analysis` / `prose_table` |
| `discovery` | 机理发现 / 基础规律 / 现象解释 | 核心科学问题与假设 → 直接观察证据 → 机理验证与反例排除 → 理论边界 | `key_claim` / `prose_figure` / `dual_figure` / `hero_figure` / `zones_analysis` |
| `resource` | 数据集 / 基准评测 / 开源工具平台 | 领域缺口 → 构建流程与质控标准 → 基准评测与典型用例 → 开放共享与维护 | `lit_matrix` / `framework` / `hero_figure` / `metrics_grid` / `prose_table` |
| `empirical` | 实证分析 / 群体观察 / 政策与干预评估 | 研究对象与设计 → 样本变量与统计策略 → 主效应与稳健性检验 → 外推边界与启示 | `key_claim` / `prose_table` / `figure_table` / `zones_analysis` / `prose_figure` |
| `review` | 文献综述 / 领域进展 / 博士开题文献 | 综述边界与分类维度 → 演进脉络与分类矩阵 → 核心共识与未解缺口 → 本文切入点 | `timeline` / `lit_matrix` / `framework` / `metrics_grid` / `gantt` |

若课题跨学科，按**主导论证目标**选弧线（例如大规模图网络筛选算法属 `methods`，晶体稳定相规律发现属 `discovery`），并将其写入 `meta.storyline.paper_type`，引擎会自动写入配套 Word 讲稿「整场论证提纲」。

## 2. 先立跨页术语台账（`storyline.terminology`）

写任何一页正文前，先从源论文或笔记中抽出高频方法名、模型/算法缩写、数据集/算例名、核心评价指标与物理符号，锁进 `meta.storyline.terminology`：

```yaml
meta:
  storyline:
    paper_type: "discovery"
    terminology:
      - canonical: "GNoME"
        definition: "材料探索图神经网络（Graph Networks for Materials Exploration）"
        banned_variants: ["GNOME模型", "gnome"]
      - canonical: "凸包能"
        definition: "高于热力学相图凸包的分解能 E_hull（单位 meV/atom）"
        banned_variants: ["凸壳能", "相图凸包距离"]
```

- **一物一名，不换词炫技**：学术汇报里术语一致远重要于修辞变化；同一模型、指标、单位和符号在封面、正文、图注、三线表与 Word 讲稿中必须保持完全一致，且不得替作者生造新词；
- **机械守卫 + 自动入讲稿**：Gate 1 的 `qa.py:inconsistent_terminology` 会自动扫描全稿标题、正文、图注、表单元格与讲稿，一旦出现 `banned_variants` 中的非规范变体即拦截报错；同时引擎会把整张「统一术语台账」三线表自动编进配套 Word 讲稿开头供答辩核对。

## 3. 立稳整场主线与一页一观点（`storyline` / `message` / `evidence`）

在 `meta.storyline` 中同步补齐：
- `audience`：面向谁讲（如「计算材料与人工智能交叉课题组」「学位论文开题评审专家」）；
- `core_thesis`：整场汇报一句话核心论点；
- `chapter_logic`：3–5 条章节衔接逻辑，明确各章推进关系。

每张正文页显式写清两个字段：
- `message`：本页唯一核心结论（15–35 字，含主语与因果/量化判断）；
- `evidence`：支撑该结论的硬证据出处（如「表 3 多元体系统计」「Nature 2023 主动学习实验」）。

标题口径（`meta.title_style`）：
- 默认 `title_style: "topic"`：页面右上采用简短干练的主题大标题（6–18 字，上限 26 字），`message` 与 `evidence` 写入配套 Word 讲稿（普通正文页顶部不额外叠放浅蓝结论横条，保持清爽留白；`key_claim` 可将其作为核心论断兜底）；
- 按需切换 `title_style: "conclusion"`：全套采用结论式标题（上限 36 字），适合快节奏组会与评审快速抓观点。

## 4. 页面 vs 讲稿的严格分工

| 放上 PPT 页面（看一眼即懂） | 放进 Word 讲稿（口头讲透 + 备答辩追问） |
|---|---|
| 一句核心论点、1–3 条精炼对比发现 | 完整段落论述、术语台账与过渡串联词（`speaker_notes`） |
| 核心方程（每页 ≤ 3 条）与关键符号说明 | 完整数学推导过程、定理假设、直觉类比（`word_detail`） |
| 直观图表、精简对比三线表（≤ 5 列 6 行） | 大体量原始数据表、参数设定细节、消融补充 |
| 关键量化结论（如「误差降至 11 meV/atom」「命中率 80%+」） | 评审老师可能提出的尖锐质疑与结构化应答（`qa_prep`） |

## 5. 章节节奏与过渡单页

封面后直达 `PART 01` 章节过渡页，不再叠放泛总目录（由 `qa.py:duplicate_toc_slide` 守卫）；多章汇报在每两章切换之间紧邻插入一张章节过渡单页（`layout: toc` + 目标 `section_index`），并在 `prose` 中写一句 ≤ 60 字的本章导语（由 `qa.py:missing_chapter_transition` 与 `toc_prose_too_long` 机械守卫）。
