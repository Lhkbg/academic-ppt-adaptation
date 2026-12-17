---
name: academic-ppt-adaptation
description: 将研究论文（PDF/DOCX）与 PowerPoint 模板转化为内容准确、证据可追溯、真实继承模板母版/布局/主题、可编辑且可验证的学术汇报 PPTX/PDF/讲稿的 Agent Skill（Academic PPT Intelligence & Template Adaptation）。当用户要求“把论文做成 PPT / 改造成学术汇报幻灯片 / 套用 PPT 模板生成答辩或组会 slides / 生成 speaker notes / 检查 PPT 是否套用了模板、文字是否溢出、页数/字体/图片导出是否一致”时使用。也适用于需要证据定位、图表编号核对、模板继承审计、批量一致性或可复现生成流程的学术演示任务。不适用于对现有演示文稿做零散文字润色、单页视觉美化，或与论文/模板无关的通用海报设计。
---

# Academic PPT Intelligence & Template Adaptation

面向学术汇报的确定性生产链：**大模型负责理解与决策，Python 负责执行与验证**。输入论文、PPT 模板和任务约束，输出可编辑 PPTX、证据库、模板档案、六维审计报告、渲染 PNG 与讲稿。所有结论均由程序检查或明确标注为不确定，不宣称未经检查的通过。

## 何时使用

- 用户给出论文（PDF/DOCX）与 `.pptx` 模板，要求生成学术汇报、答辩、组会或会议 slides。
- 用户要求把已有讲稿/提纲按模板排版，同时保留来源定位、图表编号与演讲者备注。
- 用户要求审计一份 PPTX 是否真实继承模板、内容是否有来源、版面是否溢出、PPTX→PDF/PNG 是否一致。
- 用户要求可复现、带日志与修复记录的批量生成流程。

不触发：仅改写几页 PPT 的措辞、纯设计一张海报、或没有论文/模板的通用幻灯片生成。此类请求直接完成，不必启动整套流水线。

## 依赖与环境检查

运行前执行一次导入检查（不要静默跳过依赖）：

```bash
python -c "import pptx, docx, lxml, PIL, jsonschema; print('ok')"
```

缺少依赖时告知用户并安装 `requirements.txt`（`python -m pip install -r requirements.txt`）；未经确认不要安装系统级软件。还需要：

- `LibreOffice`（`soffice`，跨平台导出 PDF 的首选），或 Windows 上的 Microsoft PowerPoint（脚本会通过 COM 以 `SaveAs(..., 32)` 导出 PDF）；两者都没有时仍可生成并审计 PPTX，但导出项必须标为 `skipped / not verified`，不得写成通过。
- `pdftotext` / `pdftoppm`（Poppler，论文文本/坐标提取与 PDF→PNG 渲染）；可选 `PyMuPDF`（若可用，优先用于嵌入图片提取与文本块坐标）。

脚本使用 Skill 相对路径（`scripts/...`、`schemas/...`、`references/...`）。不要把本机绝对路径写进交付物。

本文所有命令均假定**当前目录是 Skill 根目录**（即包含 `SKILL.md` 与 `scripts/` 的目录）。不确定时先切换或使用绝对路径：

```bash
cd <Skill 根目录>        # 例如 /skills/academic-ppt-adaptation
python3 scripts/run_case.py --help    # Linux 若无 python 命令则用 python3
# 不想切换目录时：python3 <Skill 根目录>/scripts/run_case.py ...
```

## 平台运行时入口（`/input/case.json` + `task.md`）

当评测环境按挑战约定提供 `/input/case.json`、`/input/task.md` 时，直接运行平台适配入口，不手工猜文件名，也不要重新生成案例或预制答案：

```bash
python3 scripts/run_case.py \
  --input-dir /input --output /app/output --work-dir /app/work/academic_ppt \
  --render-backend auto --dpi 120
```

- `run_case.py` 从 `case.json`、`task.md` 与输入目录发现论文（PDF/DOCX）和模板（PPTX），读取 `case_id`、时长、语言、页数约束与 `output_contract`，调用同一条 `run.py` 流水线。
- 输出 `/app/output/result.json`（schema `academic-ppt-result/1.0`）：`case_id`、`status`、`primary_result`、`slides`、`evidence_mapping`（逐页文本/图表 → 证据 ID → 页码/章节/摘录）、`artifacts`（含哈希）、`verification`（硬门槛与四项审计）、`uncertainty`、`changes`（修复/删除示例页/回退记录）、`input`、`output_contract`。若 `output_contract` 声明必填字段，会在顶层镜像同名字段；无法映射的字段为 `null` 并记入 `metadata.contract_fields_unfilled`。
- 同时生成 `/app/output/result.pptx` 与 `result.pdf`（导出可用时），PNG 预览在 `render/` 与 `preview/`；证据库、计划、审计与讲稿保留在输出目录，便于复核。
- 缺输入、解析错误或流水线异常也会写 `result.json`（`status=failed`，附 `error`/`uncertainty`）并返回 1；流水线已产出结构化结果但审计为 `warn/fail` 时仍写完整 `result.json` 并返回 0，不把审计失败伪装成运行崩溃，也不把未验证项写成通过。
- `/app/output` 每次运行会被清空后重建，重复运行不会读到上一次的旧审计或旧预览；多个案例共用 `--work-dir` 时各案例使用独立的工作子目录。
- 预算参考：默认确定性路径通常一次脚本调用即可完成（论文+模板→PPTX/PDF/PNG/result.json）；优先读取 `result.json` 与 `audit_report.md`，不要反复渲染或遍历全部中间 JSON。900 秒内导出失败至多重试一次，仍失败则切换无导出后端并如实标记导出未验证。

## 总体流程（必须按阶段执行）

```
输入论文 + 模板 + 任务约束
  → 1 intake            校验、复制输入、哈希、运行登记、模式与假设
  → 2 parse_template    母版/布局/占位符/主题/字体/页脚/安全区 → template_profile.json
  → 3 extract_paper     分页文本、章节、图/表编号与图片 → paper_text.json, figure_index.json
  → 4 build_evidence    证据库 + 研究主线 → evidence_database.json, research_thread.json
  → 5 plan_slides       研究主线 → 逐页目标、内容、图表、备注、Ghost Deck → slide_plan.json
  → 6 build_deck        克隆模板、删除示例页、用原生 Layout/Placeholder 生成 deck_v0.pptx
  → 7 bounded repair    最多 3 轮：布局审计 → 修改计划（拆页/标题缩放/contain）→ 重建 → 复检
  → 8 final audits      content / template / layout / export 六维检查
  → 9 render + report   PPTX→PDF→PNG、总报告 audit_report.md/json、review_sheet.md、run.json
```

### 入口 A：一键运行（推荐无人值守）

```bash
python scripts/run.py \
  --paper /path/to/paper.pdf \
  --template /path/to/template.pptx \
  --output /path/to/output \
  --mode autonomous \
  --duration 10 \
  --render-backend auto
```

常用选项：`--language en|zh`、`--audience`、`--citation-style`、`--title`、`--author`、`--task-brief`（任务说明文件或文本）、`--min-slides`/`--max-slides`、`--config task.json`、`--no-repair`、`--force`（忽略缓存）、`--no-resume`、`--dpi 144`、`--debug`。

`run.py` 是自主/半自主入口：没有 Agent 提供的中间文件时，它用确定性抽取器与确定性规划器生成完整闭环；有 Agent 文件时通过 `--thread`、`--evidence-db`、`--plan` 传入（见入口 B）。每次成功或带残留问题的 `run.py` 都会在输出根目录写 `result.json`；平台运行使用上文平台适配入口（`run_case.py`），额外复制 `result.pptx/result.pdf` 并合并 `case_id` 与 `output_contract`。

### 入口 B：Agent 深度阅读 + 脚本执行

当论文叙事需要模型判断（研究问题、核心贡献、结果取舍、action title、减少机械摘句）时，先由 Agent 阅读论文并编写两份文件，再交给流水线：

1. **研究主线 `research_thread.json`**：包含 `background`、`problem`、`motivation`、`research_questions`、`methods`、`experiments`、`key_results`、`discussion`、`limitations`、`conclusions`、`open_questions`，每项为 `[{"text": "...", "evidence_ids": ["E001"]}]`。
2. **证据库 `evidence_database.json`**（或写在 thread 的 `evidence` 数组里）：每条含 `evidence_id`、`type`、`content`、`source`（`page`/`section`/`paragraph`/`figure`/`table`/`locator`）、`evidence_text`（原文可定位摘录）、`confidence`、`interpretation`（`direct|paraphrase|inference|uncertain`）。

`build_evidence.py --thread --evidence` 会逐条把 `evidence_text` 与抽取的页面文本比对：定位不到时降低 `confidence` 并标记 `verification.status`，不伪造页码。对结果数量/单位/限定条件必须逐字核对。

如需自定义页面顺序与行动标题，再编写 `slide_plan.json`（schema 见 `schemas/slide_plan.schema.json`），可用 `plan_slides.py --plan` 规范化、`run.py --plan` 使用。未提供时使用确定性规划器。

### 中途阶段单独运行

```bash
python scripts/intake.py --paper paper.pdf --template template.pptx --output out --mode autonomous --duration 10
python scripts/parse_template.py --template out/input/template.pptx --output out/template/template_profile.json
python scripts/extract_paper.py --paper out/input/paper.pdf --output-dir out/analysis
python scripts/build_evidence.py --output-dir out/analysis [--thread my_thread.json] [--evidence my_evidence.json]
python scripts/plan_slides.py --analysis-dir out/analysis --output out/analysis/slide_plan.json \
  --task-config out/config/task_config.json --template-profile out/template/template_profile.json [--plan my_plan.json]
python scripts/build_deck.py --template out/input/template.pptx --plan out/analysis/slide_plan.json \
  --profile out/template/template_profile.json --evidence out/analysis/evidence_database.json \
  --analysis-dir out/analysis --config out/config/task_config.json \
  --output out/presentation/deck_v0.pptx --build-manifest out/presentation/deck_v0.build.json
python scripts/audit_content.py --deck out/presentation/final.pptx --plan out/analysis/slide_plan.json \
  --thread out/analysis/research_thread.json --evidence out/analysis/evidence_database.json \
  --paper-text out/analysis/paper_text.json --config out/config/task_config.json --output out/audit/evidence_check.json
python scripts/audit_template.py --deck out/presentation/final.pptx --profile out/template/template_profile.json \
  --plan out/analysis/slide_plan.json --build-manifest out/presentation/final.build.json --output out/audit/template_check.json
python scripts/audit_layout.py --deck out/presentation/final.pptx --profile out/template/template_profile.json \
  --config out/config/task_config.json --build-manifest out/presentation/final.build.json --output out/audit/layout_check.json
python scripts/render_slides.py --pptx out/presentation/final.pptx --pdf out/presentation/final.pdf \
  --png-dir out/render --dpi 144 --backend auto --report out/audit/render_manifest.json
python scripts/audit_export.py --pptx out/presentation/final.pptx --pdf out/presentation/final.pdf \
  --render-manifest out/audit/render_manifest.json --profile out/template/template_profile.json \
  --plan out/analysis/slide_plan.json --build-manifest out/presentation/final.build.json \
  --config out/config/task_config.json --output out/audit/export_check.json
```

`repair.py` 由 `run.py` 在第 7 阶段调用：它只修改 `slide_plan.json`（拆页、标题/正文字号比例、图片 contain），重建后重新审计；当前计划/重建过程与差异写入 `logs/repair_history.json`。

## 不可违反的硬规则

1. **先内容、后版式**：没有证据 ID 的事实性条目不能进入最终稿；关键数值必须能在被引用证据或其来源页中找到；单位、百分比、精度与限定条件（only、under、may、on Benchmark X 等）逐字保留；相关不等于因果。
2. **推断必须可见**：`interpretation` 为 `inference`/`uncertain` 的条目在页面文字中要带 hedge（may/suggest/likely/可能/推测等），不能写成作者明确结论；原文没有的局限不得写成作者承认的局限；没有明确局限时，局限页必须如实写明“原文未明确说明”。
3. **研究局限不得被压缩掉**：页面预算不足时合并其他部分，不删除局限页或结论页；修复不得以删除数字、限定条件或局限为代价。
4. **模板克隆优先**：必须从模板文件克隆（`Presentation(template)`），按关系删除模板示例页，所有页面用模板原生 Layout 创建并优先填充原生 Placeholder。不得新建空白 `Presentation()` 后模仿外观；不得修改母版/主题/布局 XML。缺少可用占位符时的受控回退（缩小正文列并在安全区放置图片、添加记录在案的自适应文本框）必须写入 `build_manifest`。
5. **继承真实可查**：每页的 `layout_part` 与 `master_part` 必须属于模板；主题 XML 哈希不变；页脚/页码（模板提供时）从 Layout 克隆；字体/颜色来自主题，覆盖必须有记录（`build_manifest.overrides`）。仅前几页套模板、后续页使用默认布局视为 `T1a/T1b` 失败。
6. **字号下限是可配置默认，不是压过模板的硬规则**：模板自带字号优先并记录；自动适配只做有界缩小（正文默认 ≥16pt、标题默认 ≥24pt）；标题溢出先降标题比例，正文溢出先拆页，单段不可拆时才降字号到下限；仍不通过则如实进入残留问题，不伪造通过。
7. **图表忠实**：默认保持宽高比（contain）；只有明确允许且不裁掉坐标轴/图例/误差线/关键标注时才可 crop，并记录裁剪；论文图表编号与页内引用必须一致；低分辨率/整页截图/区域裁剪质量写入 `figure_index.json` 的 `extraction_quality` 与 `notes`，审查者可见。
8. **备注绑定**：每页必须写入演讲者备注；备注不得引入页面与证据之外的新数字或新事实（`audit_content` 会对备注数字做警报）；PDF 默认不含备注，备注通过 PPTX 结构验证。
9. **修复有界**：最多三轮（`limits.max_repairs ≤ 3`）；每轮记录问题、策略、修改、复检；超过上限或不可自动修复的问题（重叠、低 DPI、模板自身字号过小、导出后端缺失）进入 `audit_report.md` 的残留问题与硬门槛状态。
10. **如实报告**：最终状态只有 `pass / warn / fail`。有跳过/未验证的导出或检查时不得写全通过；`audit_report.md` 的硬门槛与残留问题必须原样呈现，不用加权分数掩盖致命问题。

## 三种运行模式

- `autonomous`（默认；无人值守评测与批量运行）：对非关键歧义（时长、语言、受众、引用格式）作合理推断并写入 `assumptions.md` 与 `task_config.json.assumptions`；继续执行，不等待确认。
- `interactive`：仅影响内容/结构的关键歧义需要向用户确认；当前 CLI 在非交互终端会自动退化为 `autonomous` 并记录。文件缺失/格式错误始终阻断。
- `strict`：不允许关键内容依赖未经确认的推断；计划 schema 错误、关键输入缺失、证据无法定位等应阻断或导致最终 `fail`；不推荐用于无人值守。

## 审查结果怎么读

`audit_report.json` 与 `audit_report.md`：

- `overall_status`：`pass` 仅当硬门槛全部通过且无 major/critical 警告；`fail` 表示存在硬门槛失败或关键检查失败；其余为 `warn`。
- 四个审计文件：`evidence_check.json`（C1–C11：页数/标题/内容存在、证据覆盖、数值、图表编号、局限、主线覆盖、备注、Ghost Deck、推断措辞）、`template_check.json`（T1–T8：布局/母版/主题/占位符/字体颜色/页脚页码/布局选择/示例页移除）、`layout_check.json`（L1–L10：边界、文本溢出、重叠、安全区、图片比例、字号、图片尺寸、DPI、字体测量回退、拥挤度）、`export_check.json`（X0–X6：PDF 存在、页数、字体、图片、备注、逐页文本匹配、PNG 质量、字体嵌入启发式）。
- 硬门槛：`final.pptx` 可打开；每页母版/布局继承；无关键数值错误；核心陈述有证据；无严重溢出；必需导出存在且页数一致。
- 数值/结构检查有可复查的 JSON 记录与哈希；主观项（标题质量、取舍、视觉拥挤）在报告中注明依据与不确定性，最终仍需人工看渲染 PNG/PDF。

## 失败与恢复

- **输入缺失/格式错误、模板无 Layout、缺少 python-pptx**：立即停止并说明缺失项；不生成假产物。平台入口仍写 `result.json`（`status=failed`），列出缺失文件或异常。
- **阶段缓存与断点续跑**：`run.py` 为每个阶段计算输入/参数/版本哈希，缓存在 `logs/stages/<stage>.json`，仅当输出存在且哈希一致时复用；上游文件（论文、模板、thread、evidence、plan、config）变化会自动使下游失效。修改输入后重新运行同一条命令即可，不必从头重做未受影响阶段（`--force` 强制全量重跑）。
- **导出后端缺失/失败**：`render_slides.py` 返回非零并把错误写入 `render_manifest.json`；`audit_export` 将相关项标为 `skipped` 或 `fail`，总报告为 `warn/fail`，不得声称导出一致。
- **仍有无法修复的版面问题**：保留在 `repair_history.json` 的 residual 与 `audit_report.md` 残留问题；例如模板图片占位符过窄、低 DPI 源图、模板自带标题区域过小。可建议拆页/换图/调整模板，但不要篡改内容来通过。
- **字体缺失**：`template_check` 的 `T5` 与 `layout_check` 的 `L9`（回退估算）会标记；自动适配不伪造字体，导出后 `X2` 检查 PDF 字体列表并记录可能的替代。

## 交付清单

`run.py` 成功后检查 `output/` 至少包含：

```
presentation/final.pptx, deck_v0.pptx, final.pdf, speaker_script.md
analysis/research_thread.json, evidence_database.json, slide_plan.json, paper_text.json, figure_index.json, figures/*
template/template_profile.json
audit/audit_report.md, audit_report.json, evidence_check.json, template_check.json,
      layout_check.json, export_check.json, render_manifest.json, rounds/*
render/slide_001.png ...
logs/manifest.json, logs/run.json, logs/repair_history.json, logs/stages/*
review_sheet.md, assumptions.md, manifest.json
result.json
```

`run_case.py` 额外生成 `result.pptx`、`result.pdf` 与 `preview/slide_*.png`；`result.json` 是平台读取的主结果索引，含逐页证据映射与不确定项。

向用户汇报时给出：`overall_status`；生成页数与文件路径；证据覆盖率与未验证证据数；模板继承/占位符结论；版面/导出未解决项；是否需要人工处理。引用文件用绝对路径链接；不要只汇报“已完成”。

## 参考文档（按需读取）

| 需要做判断/查规则时 | 读取 |
|---|---|
| 论文理解、研究主线、章节与缺失处理 | `references/research_analysis.md` |
| 证据条目格式、数值/单位核对、解释等级 | `references/evidence_management.md` |
| 逐页内容、标题、讲稿、Ghost Deck、预算 | `references/presentation_planning.md` |
| 模板解析、继承链、页脚/页码、克隆删除 | `references/template_parsing.md` |
| 版面边界、Pillow 文本测量、重叠、修复顺序 | `references/layout_constraints.md` |
| 中英字体配对、主题色、字号层级、回退 | `references/typography_rules.md` |
| 图表提取/裁剪/等比适配/编号一致 | `references/figure_adaptation.md` |
| 六维检查、硬门槛、报告和主观判断记录 | `references/quality_assurance.md` |
| PDF/PNG 导出一致性、字体/图片/备注检查 | `references/export_validation.md` |

配合文件：`schemas/`（中间数据结构 JSON Schema）、`templates/report_template.md`（报告格式）、`tests/`（单元/集成/回归测试与合成夹具）。
