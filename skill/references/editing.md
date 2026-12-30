# 已有 PPT 局部修改规范（Editing）

修改已有汇报时，首要原则是**不破坏母版、不动未涉及页面、并联动核对目录/页码/图号/讲稿**。按文件来源选择对应模式：

## 模式 A：修改本范式生成的汇报（首选，确定性最高）

适用场景：重排第 5 页、把第 8 页拆成两页、换主题风格（`defense` ↔ `seminar` ↔ `academic`）、整套切换结论式标题（`title_style: "conclusion"`）、增删章节或图表数据。

1. **只改目标页结构稿**：在 `deck.yaml` 中仅修改对应 `slides` 条目（或改 `meta.theme` / `meta.title_style`），不要顺手重构其他未要求改动的页；
2. **防误覆盖手工编辑保护**：执行 `uv run jlu-ppt build deck.yaml -o output\run --render --fail-on medium` 时，若目标 `.pptx` 已存在但缺少构建指纹记录（如旧版成品或外部导入文件），或通过 `.jlu_ppt_build_state.json` 检测到曾被手工修改，引擎都会立即阻止覆盖并提醒备份（确认覆盖时才传 `--force`）；
3. **机器证明改动范围**：修改前保留一份 `prev.pptx` 副本，重编后运行：
   ```powershell
   uv run jlu-ppt diff prev.pptx output\run\deck.pptx --allow 3
   ```
   引擎基于每页内容与图片字节哈希比对，验证除你点名的第 3 页及连带页码/目录导航外，**其余所有页面零改动**；同时配套 Word 讲稿、页码、图号/表号自动同步完成。

## 模式 B：原地安全修改外部或已手工加动画的 `.pptx`

适用场景：你拿到一份别人的 `.pptx`，或者你已经在 PowerPoint/WPS 中手工调好复杂自定义动画，要求「保留原有动画和母版，只修改指定页文字、标题、表格数据或演讲者备注」。

1. **先检视结构**：
   ```powershell
   uv run jlu-ppt inspect existing.pptx
   ```
   查清母版、版式、每页标题、是否存在 `<p:timing>` 动画、图号/表号分布。
2. **编写精准补丁 JSON（如 `ops.json`）并原地安全修改**：
   支持操作：`replace_text`、`set_title`（仅改主标题段落并保留同框副标题/导语；若页面无可靠标题框会拒绝猜测，可改用 `replace_text` 或显式传 `shape_name`/`paragraph_index`）、`set_table_cell`、`set_notes`（缺少备注页时明确报错，页码均从 1 开始）。
   ```powershell
   uv run jlu-ppt patch existing.pptx ops.json -o existing_patched.pptx
   ```
   引擎只重写受影响页的 XML，**逐字节原样保留 `slideMaster`、`slideLayout`、`<p:timing>` 动画树与所有未涉及页面**，并自动保持中文 `<a:ea>` 字体锁和运行跨页质检。
3. **边界说明**：若用户要求对外部 `.pptx` 做整页拆页、大幅换版式或重绘图表，先提醒原地补丁只覆盖文字/标题/表格/备注，建议转为结构稿重编以保版式质量。
