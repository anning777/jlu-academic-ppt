# 论文原图处理与局部放大标注规范（Images）

## 1. 论文原图无损保留

- 从论文 PDF 提取插图时，优先按原始矢量页面高倍率（≥ 300 DPI）精准裁切，**保留原始坐标刻度、图例与清晰度**，严禁截图糊图或低分辨率放大；
- 严禁把整张幻灯片内容拼成一张图片塞进 PPT，也严禁拉伸改变图片长宽比；
- Gate 2 自动检查全套每一张非背景图片：长宽比偏差 > 3% 触发 `image_aspect_distorted`，页面实际有效清晰度 < 150 DPI 触发 `image_low_resolution`。

## 2. 实验图局部放大与重点标注（`inset_zoom`）

当复杂晶体结构图、相图拓扑或密集实验曲线中存在需要听众聚焦的局部细节时，在 `SlideSpec` 中配置 `inset_zoom`（适用于 `hero_figure`、`prose_figure`、`top_bottom` 主图）：

```yaml
inset_zoom:
  box: [0.42, 0.35, 0.22, 0.22]   # 原图归一化裁切框 [x, y, w, h]，均在 0..1 之间
  target: "top_right"             # 放大窗落位：top_right | bottom_right | top_left | bottom_left
  label: "低凸包能稳定相聚集区"      # 可选聚焦标签
  border_color: "#C00000"         # 默认学术红
  scale: 0.36                     # 放大窗相对主图比例（0.18..0.55）
```

引擎会直接从高分辨率原图裁剪目标像素区（避免模糊二次放大），并用 **PowerPoint 原生矩形框、原生虚线连接箭头与原生文本框** 绘制聚焦标注，答辩前仍可在 PPT 内手动微调标注位置。

## 3. 图片与版式匹配

- 宽横幅图（宽高比 ≥ 2.0）：必选 `top_bottom` 或 `hero_figure`；
- 高密度复杂拓扑或双对照图：拆用 `hero_figure` 或 `dual_figure`，宁可分两页也绝不把大图压成缩略邮票。
