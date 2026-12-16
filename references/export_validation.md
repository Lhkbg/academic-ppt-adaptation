# 导出验证

PPTX 可打开不等于可交付；必须把最终 deck 导出为 PDF/PNG，并检查页数、字体、图片、文本和备注。导出验证的结论强度取决于可用后端与 PDF 提供的信息，报告需如实标注。

## 后端选择（`render_slides.py --backend auto|libreoffice|powerpoint|none`）

- `auto`：若找到 `soffice`（LibreOffice）用无界面转换；Windows 上否则尝试 PowerPoint COM；都不可用则失败/跳过并记录 `render_manifest.json`，不假装成功。
- `libreoffice`：`soffice --headless --convert-to pdf --outdir <dir> <pptx>`。适合批处理；复杂字体/图表可能被替代，PDF 字体列表会暴露替代。
- `powerpoint`（仅 Windows）：PowerShell COM 打开 PowerPoint：
  - `$ppt = New-Object -ComObject PowerPoint.Application`
  - `$pres = $ppt.Presentations.Open($pptx, $true, $false, $true)`：第四个参数 WithWindow 必须为真（图片/复杂 deck 在 WithWindow=false 下可能无法导出或挂起）；
  - `$pres.SaveAs($pdf_path, 32)`（`ppSaveAsPDF = 32`）；`ExportAsFixedFormat` 在 PowerShell COM 绑定中可能失败，仅作为回退尝试。
  - 始终在 `finally` 中关闭 presentation 并 `Quit()`，避免残留进程锁定文件。
- `none`：不导出；仅做 PPTX 结构检查。此时 X 检查全部 `skipped`，总报告 `not_verified`/`warn`，不得声称通过。

转换前确保输出目录存在；临时文件放在输出目录附近的临时目录（`_temp_in`），避免系统临时目录权限问题导致误报失败。

## PDF→PNG 渲染

`pdftoppm -png -r <dpi>` 或 PyMuPDF 将每页渲染为 `render/slide_NNN.png`（1 起始补零）。默认 144 DPI，可按需 `--dpi 120`（更快）或 180。`render_manifest.json` 记录：后端、PDF 路径/哈希、页数、PNG 清单、DPI、错误信息/警告。

## X 检查项（`audit_export.py`）

| ID | 检查 | 说明 |
|---|---|---|
| X0 | PDF 存在且可读、非空、页数 > 0 | 无 PDF 时跳过并标记 |
| X1 | PDF 页数 == PPTX 页数 | 硬门槛之一 |
| X2 | 声明字体 vs PDF 字体列表 | 只要求本 deck 实际需要的字体：主题 Latin 字体、主题 EA 字体（仅当页面有 CJK 文本）、显式 run 字体；未匹配列出 missing 与候选替代，major 警告 |
| X3 | PDF 图片数与 PPTX 图片数一致 | 注意背景/图标可能计入，差异给详情 |
| X4 | PPTX 每页有备注（PDF 通常不带备注） | 在 PPTX 侧验证 |
| X5 | 逐页抽取文本与 PPTX 文本匹配（标题/正文） | PDF 文本可能乱序/连字，做归一化与包含检查；标题缺失为 fail |
| X5b | PNG 存在、尺寸合理、非空白、宽高比约 16:9 | 兼容 4:3 模板：取 PDF 页面比例对比 |
| X6 | PDF 是否嵌入字体（启发式） | 只能从 PDF 文本/字体表/元数据估计时，如实标 warn，不冒充完整验证 |

PDF 字体列表通过 `pdffonts`（若安装）、PyMuPDF 或 `pdftotext`/元数据回退获取；本环境 Poppler 可能只有 `pdftotext`/`pdftoppm`，无 `pdffonts` 与 `pdfinfo`，因此字体列表可能不完整——此时 X2 只基于可用信息，缺失检查不作为“已验证无替代”的证据。

## 一致性与人工复核

- 导出后必须目检至少：封面、方法页、主结果图表页、局限/结论页（`review_sheet.md` 列出必看 PNG）。
- 若 X2/X3/X5b 有严重警告，先检查：
  1. 字体缺失 → 安装字体/在 config 指定 fallback 后重导出；
  2. 图片丢失 → 检查 PPTX 关系与图片几何是否非法（例如只设 width 产生 `<a:ext cy="0"/>`）；
  3. 文本缺失 → 检查占位符是否被模板默认字体覆盖、文本是否超出文本框被裁切。
- PDF 只是导出结果，最终仍以 PPTX 可编辑性为准：图片为嵌入对象、文字为可编辑占位符/文本框、母版/主题保持模板关系。
- 复现：`final.pdf`、`render/*.png` 与 `render_manifest.json` 的哈希写入 `run.json`/审计报告；导出后端或字体变化会导致哈希变化，应记录在复现说明中。
