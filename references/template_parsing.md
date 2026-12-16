# 模板解析与克隆

模板不是背景图，而是可继承的 OOXML 结构。本 Skill 只读取、克隆、填充模板，不重新绘制模板外观。

## 解析产物 `template_profile.json`

`parse_template.py` 记录：

- 幻灯片尺寸（EMU/英寸）与所有母版、布局的 partname、名称、类型（`title`、`title_content`、`picture`、`title_only`、`cover` 等）；
- 每个布局的占位符：索引、名称、类型、几何（left/top/width/height，英寸）、继承自布局还是母版；以及布局/母版中声明但未在布局实例化的占位符；
- 主题颜色（`dk1/lt1/dk2/lt2/accent1-6/hlink/folHlink` 等）与主题字体（`major`/`minor` 的 Latin `lt` 与 East Asian `ea`）；
- 字体可用性：Windows 字体目录 + 注册表、常见字体别名与 matplotlib 自带字体；
- 页脚/日期/页码占位符声明（母版/布局/已有页），以及背景填充/图片、安全区（页面减去母版边距与页脚区）、模板能力（是否有图片布局、是否含封面等）、模板自带示例页。

无布局或只含一个空白布局时，`capabilities` 标记受限，生成时仍从模板克隆并记录回退，而不是改用空白 Presentation。

## 继承链

PowerPoint 中一个文本 run 的有效样式按以下顺序由具体到一般解析：

```
run rPr → paragraph pPr → 占位符 lstStyle/defRPr → 所在 Layout 的占位符继承
        → 对应 Master 的 txStyles（title/body/other）→ Master txStyles/defRPr → 主题字体与颜色
```

`ppt_utils.py` 的 `run_style` / `collect_explicit_styles` 实现该链，并用占位符类型名（大写 `TITLE`、`BODY`、`CENTER_TITLE` 等）匹配 txStyles。解析时不要把 XML 中的小写 `ph type="title"` 直接与样式表的大写键比较。

`audit_template.py` 据此检查：

- **T1a/T1b/T1c**：每页 `layout_part` 与 `master_part` 属于模板，且一致；XML 命名空间与结构可解析。
- **T2**：主题 XML 的 SHA-256 与 `template_profile.theme.hash` 一致（模板主题未被改写）。
- **T3**：每页使用模板布局；标题/正文占位符存在（构建记录中的合法回退除外）。
- **T4**：所有显式 run 字体/颜色覆盖均记录在 `build_manifest.overrides`；否则视为私自改模板。
- **T5**：声明/实际用到的字体在本机可用（缺失只警告，导出后另由 X2 核对）。
- **T6**：模板声明的页脚/日期/页码在生成页存在并被克隆；页码字段为幻灯片编号域；标题几何靠近模板标题区域。
- **T7**：每页实际布局与计划 `preferred_layout` 兼容（除非记录了回退）。
- **T8**：模板原有示例幻灯片已移除。

## 克隆与删除示例页

`build_deck.py` 的关键步骤：

1. `Presentation(template_path)`，保留母版、布局、主题、尺寸。
2. 删除模板自带的示例页：对每个 slide，删除 `sldIdLst` 节点并 `drop_rel(rId)`，避免孤立关系与残留媒体；不得删除 Layout/Master。
3. 为每页从目标模板 Layout 调 `slides.add_slide(layout)`，填充标题/正文/图片占位符。
4. 模板有页脚/日期/页码占位符时，从 Layout 占位符克隆并插入页面（空页脚也克隆，便于审计 T6）；页码使用 `<a:fld type="slidenum">` 域，而不是写死数字。
5. 图片进入 `PICTURE` 占位符；若无合适图片占位符，按受控回退将正文占位符变窄为左列、在安全区右侧插入新建图片框并记录 `fallback`。
6. 对每页记录：`slide_id`、`layout_name`、`layout_part`、`master_part`、占位符映射、字体/几何覆盖、图片适配（contain/crop）、标题/正文字号与溢出估算、回退说明。写入 `*.build.json`。

## 占位符与几何

- 优先使用原生占位符：`TITLE/CENTER_TITLE`、`BODY/OBJECT`、`PICTURE`、`SUBTITLE`、`FOOTER`、`DATE`、`SLIDE_NUMBER`。
- 文字用占位符段落/run 填充；不要一律用新文本框，这会丢失字体/颜色/项目符号继承。
- 拆分“左文右图”时，正文占位符的 left/top/width/height 四个几何字段必须同时设置有效值；只设 width 可能产生 `cy="0"` 的非法 `<a:ext>`，导致 PowerPoint 无法打开或图片丢失。
- 占位符移除只允许对空白可选占位符（副标题/日期等）进行，并记录原因；不要移除标题或页码。

## 模板安全区

安全区取页面尺寸减去母版/布局占位符边界与页脚区域，结果写入 `profile["safe_area"]`（英寸）。构建、图片适配与 `audit_layout` 都用同一安全区；不要把内容推到模板图标/页脚/出血区。

## 常见问题

- **模板无图片布局**：接受 `title_content` 的正文占位符拆分回退，不新建整页。
- **模板自带占位符太小**：保留模板几何，版面审计会告警/失败；自动修复只允许在配置允许且不破坏模板约束时调整，否则报告残留问题并建议换模板。
- **页脚缺失**：若模板母版/布局都没声明，则跳过 T6 的对应子项（不伪造页脚）；若模板声明而页面缺失，修复构建以克隆。
- **模板主题字体缺失**：记录字体可用性；构建使用主题字体名，导出后由 X2 核对 PDF 实际字体与替代，不把“名字在 XML 里”当作字体已安装。
