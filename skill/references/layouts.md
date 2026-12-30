# 内容驱动版式库（18 种内置原型）

由内容和证据形态决定页面版式，绝不为追求统一而把所有页面塞进左右分栏。

## 内容类型 → 推荐版式对照表

| 内容类型 | 推荐版式（`layout`） | 核心视觉与适用场景 |
|---|---|---|
| **封面与封底** | `cover` / `closing` | 官方双徽封面与致谢封底，继承对应主题母版 |
| **目录与章间过渡** | `toc` | `section_index: null` 为总目录；指定 `section_index` 为章间单页过渡（左蓝底 `PART 0N` + 导语，右三态全章进度） |
| **核心观点 / 大结论** | `key_claim` | 大号居中/左重核心论断（`claim`）+ 1–3 个硬指标卡片（`metrics` / `takeaways`），适合开场定调或章节收束 |
| **研究背景 / 痛点引入** | `prose_figure` / `top_bottom` | 场景图或数据图 + 精炼痛点；宽横幅图（宽高比 ≥ 2.0）必用 `top_bottom` |
| **文献综述：分类对比** | `lit_matrix` | 面向文献对比的原生三线矩阵表，自动高亮 `✓` / `✗` / `◐` 与末行「本文研究」 |
| **文献综述：研究演进** | `timeline` | 2–6 个阶段原生可编辑水平时间轴，各阶段保持统一吉大蓝白主线（不刻意染红末项） |
| **研究框架 / 技术路线** | `framework` | 左阶段脊柱 + 中虚线分组树 + 右研究方法汇入，默认**原生可编辑形状**且全程统一吉大蓝连贯呈现 |
| **数学模型与机理** | `theory_result` / `top_bottom` | 左公式+符号说明、右机制/结果图；或上宽图下公式，OMML 原生可编辑 |
| **实验结果：单大图主导** | `hero_figure` | 高密度拓扑图、复杂仿真大图或带 `inset_zoom` 局部放大的主图独占视觉中心 |
| **实验结果：图文并重** | `prose_figure` | 支持 `figure_position` 与 `figure_ratio`（0.35–0.78）按图幅动态分配宽窄，配合 `takeaways` 对比卡消除大片留白 |
| **实验结果：双大图并列** | `dual_figure` | 两张同等重要的拓扑图或对照图（如左机制图 + 右势函数图）并排展示 |
| **方案比较 / 消融对比** | `prose_table` / `figure_table` | 原生三线对比表 + 关键量化解读，或「Origin 2027 统计图 + 精确数值表」双证 |
| **多维度指标体系** | `metrics_grid` | 2–6 块蓝白分组指标卡片（直角细框），用于多维性能评价指标体系 |
| **研究总结 / 启示分区** | `zones_analysis` | 默认纯吉大蓝白编号卡片（`zone_palette: "blue"`）；仅当左图含多区间压力带时启用 `zone_palette: "pressure"` |
| **研究进度计划** | `gantt` | 开题/中期答辩必备原生可编辑阶段甘特图（2–12 时间周期 × 1–8 任务条 + 里程碑高亮） |
| **研究成果清单** | `achievements` | 学位/中期答辩原生学术成果列表（论文/专利/项目分类徽章 + 引文 + 发表状态） |

## 选型防呆与节奏标准

1. **封面直达第一章，不叠双目录**：封面后直接进入 `PART 01` 章节过渡页，不再另插一页泛总目录，由 `qa.py` 的 `duplicate_toc_slide` 守卫；
2. **看配图宽高比**：横幅宽图（≥ 2.0）严禁塞进 `prose_figure` 窄栏，直接选 `top_bottom` 或 `hero_figure`（由 `figure_aspect_layout_mismatch` 守卫）；
3. **破除刻板左右分栏**：禁止连续 3 页使用同一版式（`repeated_layout_streak`）或连续 3 页同向左右分栏（`consecutive_same_side_splits`），须穿插 `hero_figure`、`top_bottom`、`dual_figure`、`metrics_grid` 等结构或翻转 `figure_position`，且整套两栏占比不超上限（`monotonous_split_ratio`）；
4. **拒绝空旷框体与过度撑高**：卡片、流程图框与文字面板高度由实际内容决定并垂直居中，避免少数文字塞进 3–5 英寸高框体，并保持三线表、要点卡与图示信息量对等（由 `hollow_oversized_card` 守卫）；
5. **正文页保持清爽骨架与克制用红**：除 `key_claim` 外，正文页顶部不叠放额外结论横幅（`message` 写入 Word 讲稿），正文元素底边绝不越过页脚分界线（由 `body_footer_overflow` 守卫）；演进时间轴与技术路线图全程保持统一吉大蓝，且全稿正文含红页 ≤ 50%、不连续超 3 页（由 `unnecessary_structural_red` 与 `excessive_red_accent_pages` 守卫）；
6. **直观查阅全部版式**：可随时参考仓库 `examples/layout_catalog.yaml` 及其渲染预览图。
