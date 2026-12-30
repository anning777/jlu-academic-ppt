# 两层质量审查机制（Quality）

任何 PPT 交付前都必须完整走过**程序自动检查（第一层）+ 渲染后逐页视觉审查（第二层）**，绝不盲交未看图复审的成品。

## 第一层：程序自动检查（Gate 1 + Gate 2）

通过 `uv run jlu-ppt build ... --fail-on medium` 或 `uv run jlu-ppt qa deck.pptx --spec deck.yaml --fail-on medium` 自动执行 8 大类检查：

1. **文本溢出与术语一致**：估算文本框渲染高度超框高 120%（`likely_text_overflow`），章节过渡导语超 60 字（`toc_prose_too_long`），正文超 260 字（`text_budget_exceeded`）或纯文字堆砌（`text_only_wall`），以及违反 `storyline.terminology` 术语台账的非规范变体（`inconsistent_terminology`）；
2. **元素重叠**：检查正文形状之间、以及正文形状与母版/版式静态元素之间的重叠（`shape_overlap`）；
3. **页面越界、底栏越线与非法尺寸**：拦截越出 16:9 画布边界（`shape_out_of_bounds`）、正文形状越过页脚分界线（`body_footer_overflow`）或非正尺寸形状（`non_positive_shape_size`）；
4. **图片变形与清晰度**：校验官方校徽 SHA-256 指纹与比例（`brand_tampered`/`brand_aspect_distorted`）、普通插图拉伸变形（`image_aspect_distorted`）、投屏有效分辨率 < 150 DPI（`image_low_resolution`）及光栅图内等效字号 < 8.5 pt（`raster_text_too_small`）；
5. **字体、字号、配色与去 AI 规范**：校验页面与母版中文 `<a:ea>` 锁定（`missing_ea_font`）、原生图表内中文 `<a:ea>` 锁定（`missing_chart_ea_font`）、最小字号 ≥ 11 pt（`font_too_small`）、禁用荧光色/渐变阴影发光/圆角三卡片/深蓝满底超标/单一分栏超标/连续同向左右分栏（`consecutive_same_side_splits`）/空旷超大卡片（`hollow_oversized_card`）/过长标红/无必要结构染红（`unnecessary_structural_red`）/全稿含红过密（`excessive_red_accent_pages`）/套话排比/AI 自述式图注；
6. **页码、图号/表号与章间过渡**：校验 `图 1, 图 2…` / `表 1, 表 2…` 连续不跳号且正文引用的图号表号真实存在（`figure_table_number_sequence`），校验两章之间必有章节过渡页（`missing_chapter_transition`）且无连续重复目录页（`duplicate_toc_slide`）；
7. **图表数据溯源与公式一致性**：Origin 模式下校验配套 `.opju` 工程、600 DPI PNG/SVG 产物与数据 SHA-256 一致（`origin_provenance_mismatch`）；原生图表模式下核对内嵌 `<c:numCache>`、Excel 工作簿与 YAML 原始数据三方一致（`chart_data_mismatch`）；校验原生 OMML 数量与有效数学文本（`unsupported_omml_syntax`/`missing_omml_equations`）；
8. **文件包结构完整性**：核验 `[Content_Types].xml` 与全部 `.rels` 目标路径在 PPTX 包内真实有效（`corrupt_package_structure`）。

## 第二层：渲染后逐页视觉审查（必做）

调用本机 WPS COM 导出 1920×1080 逐页图与缩略拼图（`contact_sheet_*.png`），用文件读取工具打开拼图及重点单页，逐项核对并记录结论：

1. **美观与协调**：主色蓝白克制、配色统一，无突兀元素或生硬截断；
2. **无廉价模板感**：无三圆角卡片、无 AI 装饰废话，像导师和博士生亲手打磨的学术报告；
3. **阅读顺序清晰**：视线从标题 → 核心论点/主图 → 支撑要点/结论自然流动，无需反复寻找重点；
4. **疏密平衡**：既无挤满边缘的压迫感，也无“为了左右分栏而硬留大片空白”的空旷感；
5. **实际放映尺度可读**：模拟会议室投影距离看缩略图时，图内文字、坐标刻度、图例与公式上下标仍清晰可辨；
6. **整套统一与节奏感**：页眉页脚零跳动、版式有变化有呼吸、章间过渡页清晰托起整场汇报层次。
