# 图表提取与适配

图表是学术汇报的证据实体，不是装饰。目标是：编号一致、来源清楚、内容完整、显示可读、质量可见。

## 图/表索引（`figure_index.json`）

`extract_paper.py` 扫描正文中的 caption（`Figure N`/`Fig. N`/`Table N`/`图 N`/`表 N`）并生成：

```json
{
  "id": "Figure 1",
  "kind": "figure",
  "number": "1",
  "caption": "Accuracy comparison ...",
  "page": 3,
  "in_text_mentions": ["..."],
  "image": "figures/page003_Figure_1_crop.png",
  "image_type": "page_region_crop",
  "extraction_quality": "medium",
  "notes": "Cropped from a vector page render using caption/text-line gaps; verify ...",
  "bbox": [x0, y0, x1, y1]
}
```

`image_type` 取值：

| 值 | 含义 | 质量 |
|---|---|---|
| `embedded_extracted` | 从 PDF 嵌入对象/页面提取的原始位图 | 高（取决于源图） |
| `vector_render` | 矢量图区域渲染（如 PyMuPDF/fitz 可用） | 高–中 |
| `page_region_crop` | 通过 caption 与正文行空白区裁出的页面区域（仅 Poppler 也可） | 中；必须人工核对坐标轴/图例 |
| `page_render` | 无可用区域信息时的整页渲染 | 低–中；通常需手工裁剪，不应悄悄当作成品图 |
| `none` | 未找到图像 | 无 |

## 提取流程（无 PyMuPDF 的稳健路径）

1. `pdftotext -layout` 抽取页面文本并识别 caption；caption 文本合并后续行时，遇到首行以句末标点结束即停止，避免把下一段并入 caption。
2. `pdftotext -bbox-layout` 获取每页文本行坐标（points）。定位真正的 caption 行：匹配编号且正文与 caption 文本吻合，排除 “Table 1 reports ...” 这类正文提及。
3. **图**：在 caption 上方寻找最近的长正文行（≥5 词、行宽 ≥0.30 页宽、起始位置在左/右栏内），并把同一段落的短尾行包含进来；从该段底部 +5pt 到 caption 顶部 −3pt 作为裁剪区域。若图注在图上方（部分期刊），则反向在 caption 下方寻找正文行。
4. **表**：在 caption 下方寻找下一条长正文行（表体单元格因词少/行窄不会误判为正文）；区域为 caption 底部 +4pt 到下一条正文行 −5pt；若表在 caption 上方则反向。
5. `pdftoppm`/`render_page_png` 以 180 DPI 渲染整页，按 points×dpi/72 换算裁剪，Pillow 去白边并检查非空白；失败则回退整页渲染并写 `warnings`。
6. 裁出的区域写入 `figures/pageNNN_<ID>_crop.png`。

边界提醒：区域裁剪依赖版面空白，不保证适配所有双栏/复杂排版。`extraction_quality=medium` 与 `notes` 提醒复核；如裁剪缺失坐标轴/图例、误含正文，应回到原图手工裁剪或在 Agent 模式替换图片后重跑相关阶段。

## 页面中如何使用图表

- 每个图/表只在其证据支持的内容页使用；正文要点或标题需解释“看图的结论”，不能只写“见 Figure 1”。
- 图中/表编号与正文引用一致：`Figure 1`、`Table 1`；正文里 `Fig. 1` 规范化为 `Figure 1`。
- 一页最多 1 个主图/表（紧密相关的双面板除外）；每页都放图会稀释叙事。
- 图片进入模板图片占位符优先；无图片占位符时在安全区右侧用受控回退容器，不改母版。
- 图注从 `figure_index.caption` 生成，放在图片下方/模板 caption 区，不覆盖坐标轴；图注中的数字也要进入内容审计。

## 适配规则

- **默认 contain**：保持宽高比、居中，不裁内容。图片显示比例与源图比例偏差 ≤ 2%（L5）。
- **crop/cover**：仅在用户明确允许或模板图片占位符比例与图差异小且不伤内容时使用；裁剪矩形、原因写入 `build_manifest` 与 `slide_plan.visuals[].fit`。
- **分辨率**：有效 DPI = 图像像素宽 / 显示宽度（英寸）。建议 ≥ 150 DPI，低于配置阈值触发 L8 警告；不要靠放大低分辨率截图制造“大图”。
- **最小显示宽度**：正文旁图默认宽度 ≥ 4 in；L7 对过小图片告警。若模板图片占位符过小，优先换 `title_content` 右栏或整页图布局，而不是继续缩小。
- **表格**：优先使用原始表格裁剪图；若必须重绘（数据已在证据中且用户允许），重绘表必须由脚本/代码生成并保留来源页，不手工改数字。
- **整页渲染的整饰**：`page_render` 只能作为提取失败的低质量回退；报告需显示该质量状态，人工复核后再交付。可用 `tests/fixtures` 的合成图验证裁剪逻辑。

## 图表与内容审计

- C8：页面中引用的图/表编号必须出现在 `figure_index.json`。
- `audit_layout`：L5 比例、L7 宽度、L8 DPI、L2 溢出（图注/图与文字）。
- 若同一图在多页复用，计划应说明用途；避免把同一图重复作为不同页的唯一视觉证据。
- 若论文无图，结果页使用文本/表格证据，不伪造图；若图提取失败，保留文字结果并在报告中注明缺图。
