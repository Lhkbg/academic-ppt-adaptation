# SUBMISSION — Academic PPT Intelligence & Template Adaptation

本提交包是可由 Agent 调用的学术汇报幻灯片 Skill。平台在固定案例上运行本 Skill；仓库不包含正式案例答案、预制 PPTX/PDF 或任何账号凭证。本文中的本地结果均来自仓库自带的合成夹具，不能替代平台的三个固定案例结果。

## 1. 好任务：理解与边界

任务要求把固定论文或研究材料组织成结构清楚、证据可追溯、可编辑且符合指定 PPT 模板的学术汇报产物，并能在相同输入条件下与基础 Agent 的交付作公平比较。关键难点不在“生成若干页 PPT”，而在六个同时成立的约束：

- **论文主线**：研究问题、方法、实验、结果、局限与结论不能在改写中错位或夸大；
- **页结构**：每页只承担一个可讲清的角色，标题与正文不重复堆叠，讲稿与页面一致；
- **图表引用**：图/表编号、图注与正文引用对应，图片保持宽高比，不裁掉坐标轴或图例；
- **讲解逻辑**：工作叙述、行动标题、结果解释与备注形成闭合叙事；
- **模板约束**：真实继承母版、布局、占位符、主题字体与主题色，而非新建默认演示文稿后“仿外观”；
- **导出渲染**：PPTX 可打开、可编辑，PDF/PNG 与 PPTX 页数、文本、图片一致，字体替换与未验证项如实记录。

本 Skill 将任务边界写进 `SKILL.md` 的硬规则：没有证据 ID 的事实性内容不能进入最终稿；推断必须带 hedge；不得删除局限页或关键限制条件；模板示例页按关系删除，所有新页使用模板原生 Layout/Placeholder；最多三轮有界修复；导出不可用或未验证时不得报告全通过。

## 2. 好作品：方法、资源与平台契约

### 2.1 架构

确定性生产链，大模型负责理解与决策，Python 负责执行与审计：

```
intake → parse_template → extract_paper → build_evidence → plan_slides
      → build_deck → bounded repair（≤3 轮）→ content/template/layout/export audits
      → render PDF/PNG → report + result.json
```

- **模板克隆**：从模板文件打开 `Presentation`，按关系删除示例页；新页只用模板原生 Layout 与占位符；缺失占位符时按受控回退记录到 `build_manifest`；主题 XML 哈希保持不变；页脚/日期/页码从 Layout 克隆；确定性字段 ID（UUIDv5）与规范化 ZIP 时间戳保证跨输出目录字节级可复现。
- **证据库**：每条证据含 `evidence_id`、内容、页码/章节/段落/图/表定位、原文摘录、置信度与解释等级；`build_evidence.py` 会回到原文比对摘录，定位失败时降低置信度而不伪造页码；数值检查同时覆盖计划与最终 PPTX，避免“计划写对、成稿改错”。
- **版面适配**：Pillow 按实际字体测量文本；L1–L10 检查边界、溢出、重叠、安全区、图片比例、字号与 DPI；修复只做有界动作（拆页、标题/正文比例、图片 contain），每轮写入 `logs/repair_history.json`。
- **导出验证**：PDF 存在性、页数、字体列表、图片、备注、逐页文本匹配与 PNG 质量；LibreOffice/PowerPoint 均不可用时标为 `not_verified` 而非通过。

### 2.2 六类要素的落地

| 要素 | 实现与可核验产物 |
|---|---|
| 论文主线 | `research_thread.json`、`evidence_database.json`；章节/页级定位；C1–C11 检查 |
| 页结构 | `slide_plan.json`；封面/背景/问题/方法/实验/结果/讨论/局限/结论角色；标题与正文去重；讲稿与 Ghost Deck |
| 图表引用 | `figure_index.json`；图/表编号与正文引用一致；宽高比 contain 与裁剪记录 |
| 讲解逻辑 | 行动标题、key message、逐页演讲备注；备注重建而不引入新数字 |
| 模板约束 | 母版/布局/占位符继承审计 T1–T8；主题哈希；占位符缺失回退记录；无正文占位符布局（Title Only 等）在安全区加受控文本框并写入 `layout_adaptations`，不静默丢正文 |
| 导出渲染 | `render_manifest.json`、`export_check.json`；PDF/PNG；字体与逐页文本核对 |

### 2.3 平台运行时契约

平台约定的输入与输出由 `scripts/run_case.py` 适配（以下命令在 Skill 根目录执行；Linux 用 `python3`）：

```bash
cd <Skill 根目录>
python3 scripts/run_case.py \
  --input-dir /input --output /app/output --work-dir /app/work/academic_ppt \
  --render-backend auto --dpi 120
```

- 从 `/input/case.json`、`/input/task.md` 与输入目录递归/根目录扫描发现论文与模板；支持相对路径、绝对路径与文件引用字段，不假设固定嵌套结构。
- 读取 `case_id`、时长、语言、页数约束、受众与 `output_contract`；调用同一条 `run.py` 流水线。
- 输出 `/app/output/result.json`（`academic-ppt-result/1.0`），含 `case_id`、`status`、`primary_result`、`slides`、逐页 `evidence_mapping`（文本/图表 → 证据 ID → 页码/章节/摘录）、`artifacts`（含 SHA-256）、`verification`（硬门槛与四项审计）、`uncertainty`、`changes`、`input` 与 `output_contract`。`output_contract` 声明的必填字段在顶层镜像；无法映射的字段为 `null` 并列入 `metadata.contract_fields_unfilled`。
- 同时产出可编辑 `result.pptx`、`result.pdf`（导出可用时）与 PNG 预览（`render/`、`preview/`）；证据库、计划、审计与讲稿保留在输出目录供复核。
- 缺输入、流水线异常或非预期退出码都会写 `result.json`（`status=failed`，含 `error` 与 `uncertainty`）并返回 1；流水线已完成但审计为 `warn/fail` 时仍写完整 `result.json`（status 为 warn 或 fail）并返回 0，不把审计失败伪装成运行崩溃，也不把未验证项写成通过。
- `/app/output` 每次运行先清空再重建，不会读到上一次运行的旧审计或旧预览；多个案例共用 `--work-dir` 时按 `case_id` 使用独立的工作子目录。

### 2.4 入口与资源

- 完整流程入口：`scripts/run.py --paper ... --template ... --output ...`
- Agent 深度模式：`--thread research_thread.json --evidence-db evidence_database.json --plan slide_plan.json`；确定性规划仅作无 Agent 文件时的完整闭环回退。
- 平台入口：`scripts/run_case.py`，见上。
- 参考文档：`references/` 下 9 份（研究分析、证据管理、规划、模板解析、版面约束、字体、图表、质量保证、导出验证）。
- 数据契约：`schemas/` 下 5 份 JSON Schema；报告模板：`templates/report_template.md`。
- 测试：`tests/unit`、`tests/integration`、`tests/regression`；`tests/fixtures/make_fixture.py` 在测试运行时生成合成论文与模板，不在包内放二进制样例。

### 2.5 已知限制

- 官方三个固定案例、模板和基础 Agent 白板由平台提供；本地无法替代平台运行，也不在仓库中预置其答案。
- 确定性规划器采用抽取式句子组织页面，适合建立可审计基线；需要更凝练的叙事、改写型行动标题或跨段综合时，应使用 Agent 深度模式提供的 `research_thread.json` / `slide_plan.json`。
- 导出依赖 LibreOffice 或 Windows Microsoft PowerPoint；两者都缺失时，PPTX 仍生成并通过内容/模板/版面审计，但导出项必须为 `warn`/`not_verified`。
- 中文合成夹具运行曾出现封面标题填充度与主题字体替代警告；流水线如实保留，未压成“全通过”。正式案例的字体环境以平台运行时为准。
- 模板仅接受 `.pptx`；`.potx`/`.ppt` 等会以 `status=failed` 明确报缺失而不伪装成功。
- 论文文本优先用 PyMuPDF 抽取；当版面把一句话拆成两个文本块时（后块以小写字母/标点续接），按句续接合并后再构建证据，避免把半句当成独立主张。无 PyMuPDF 时退回 Poppler `pdftotext`。
- GitHub 公开作品链接为额外加分项；本提交包根目录已提供 `GITHUB_URL.txt`，第一行为 `https://github.com/Lhkbg/academic-ppt-adaptation`，评审无需登录即可打开并核对本次提交的作品。

## 3. 好效果：本地可复核记录

以下结果来自仓库内合成夹具（`tests/fixtures/make_fixture.py` 生成），不是官方固定案例答案或平台评分：

1. 测试集：`python -m pytest tests -q` → **26 passed**（单元、集成、回归；覆盖篡改检测、证据/数值/模板继承、确定性构建、平台适配、Title Only 布局正文回退、流水线异常退出与旧输出清理、缺失输入失败路径）。
2. 合成夹具英文 10 页运行（`--duration 8 --render-backend auto --dpi 120`）：`overall_status=pass`；content 16/16、template 14/14、layout 10/10、export 8/8 通过；6 项硬门槛全部通过；22 条证据全部被引用（证据覆盖率 1.0）；无溢出、无重叠、无图片比例问题；生成 10 页 PDF 与 10 张 PNG；有 1 轮有界修复记录。
3. 平台适配器冒烟（`run_case.py`，合成 `case.json` + `task.md`）：在导出可用时产出 `result.json`、`result.pptx`、`result.pdf` 与逐页 PNG 预览；`output_contract` 要求字段全部镜像；移除输入时仍产出 `status=failed` 的 `result.json` 并列出缺失项。
4. 复现命令（本地合成夹具）：

```bash
python -m pip install -r requirements.txt
python -m pytest tests -q
python scripts/run_case.py --input-dir /input --output /app/output --work-dir /app/work/academic_ppt --render-backend auto --dpi 120
```

最小 Python 调用示例（不使用平台路径时）：

```python
import sys
sys.path.insert(0, "scripts")
from run import main as run_main

rc = run_main([
    "--paper", "paper.pdf",
    "--template", "template.pptx",
    "--output", "out",
    "--mode", "autonomous",
    "--duration", "8",
    "--language", "en",
    "--render-backend", "auto",
])
print("pipeline exit:", rc)
```

`out/result.json` 为结构化索引；同时保留 `out/audit/audit_report.md` 与 `out/presentation/final.pptx`。示例中的输入与输出均为占位路径，不代表正式案例结果。

### 3.1 与“好任务”的对应关系

- 任务完成度：从论文与模板生成可编辑 PPTX、PDF、讲稿、逐页证据映射与审计报告；
- 正确性：证据原文比对 + 数值检查 + 图表编号一致 + 模板继承真实可查；
- 完整性：覆盖封面至结论的主要页类型、局限页与备注，并保留残留问题;
- 可核验性：哈希、阶段缓存、运行日志、渲染清单与 `result.json` 支撑独立复跑。

### 3.2 增益可验证性：对照时可直接读取的字段

增益结论以平台同一输入、同一模板、同一导出环境下“基础 Agent vs 加载本 Skill”的对照运行为准；本节只列出供评审对齐与复核的**可核验字段位置**，不预设对照数字：

| 对照关注点 | 在产物中读取哪里 |
|---|---|
| 内容/数值/图表/备注与证据覆盖 | `result.json` → `verification.audit_dimensions.content`（passed/failed/warnings）、`verification.audit_metrics`、`slides[].items[].sources[]`（证据 ID → 页码/章节/摘录/定位方式）、`uncertainty[]` |
| 模板继承与占位符真实使用 | `verification.audit_dimensions.template`、`artifacts.build_manifest.slides[]`（layout_part、layout_rationale、layout_adaptations、footer_fields_added）、`template_profile.json` 的主题/母版/布局哈希 |
| 版面与溢出/重叠/图片比例 | `verification.audit_dimensions.layout`、`changes.repairs[]`（每轮 issue/strategy/action/slide/status）、`changes.repair_rounds`、`build_warnings` |
| 导出一致性 | `verification.audit_dimensions.export`、`artifacts.result_pdf` / `artifacts.renders[]`（PNG 哈希）、`audit/export_check.json` 与 `render_manifest.json` 中的后端、页数、字体、未验证项 |
| 人工返工成本 | `changes`（修复轮数、残差问题）、`review_sheet.md`（逐页问题清单）、`audit_report.md` 残留问题段 |
| 可复跑性 | `result.json` 的 `artifacts.*.sha256`、`run_id`、`logs/run.json`（阶段输入/参数哈希）、`logs/stages/*.json` |

### 3.3 创新点、边界与证据

| 创新点 | 相对基础 Agent/现成模板工具的新增能力 | 可核验证据 | 边界 |
|---|---|---|---|
| 模板克隆与继承审计 | 不新建默认演示文稿“仿外观”，而是从模板克隆、按关系删示例页、只用原生 Layout/Placeholder，并逐页审计母版/布局/主题哈希/页脚页码 | `template_profile.json`、`template_check.json`（T1–T8）、`build_manifest.slides[]` | 模板需为 `.pptx` 且含 Layout；无正文占位符时用记录在案的安全区文本框 |
| 逐页证据映射与原文回验 | 每条页面主张绑定证据 ID、页码/章节/段落定位与原文摘录；摘录回原文比对失败会降低置信度而非伪造页码；数值/单位/限定词与图表编号一致 | `evidence_database.json`、`result.json.slides[].items[].sources[]`、`evidence_check.json`（C1–C11） | 抽取式句子由确定性规划产出；更凝练的改写型标题需 Agent 深度模式提供 thread/plan |
| 有界自修复（≤3 轮） | 版面审计驱动的受限修复：标题/正文字号比例、拆页、图片 contain；每轮记录问题、策略、动作与复检结果，不允许删数字/限定/局限来“变好看” | `logs/repair_history.json`、`changes.repairs[]`、残差问题列表 | 模板自身字号过小、占位符过窄、低分辨率源图等不可自动修复项保留为残差并如实报告 |
| 确定性可复现与如实报告 | 阶段缓存按输入/参数哈希失效；确定性字段 ID 与 ZIP 时间戳规范化；四项审计硬门槛与 `pass/warn/fail` 不被加权分掩盖 | `logs/run.json`、`logs/stages/*.json`、`artifacts.*.sha256`、`verification.hard_gates` | 导出依赖 LibreOffice 或 Windows PowerPoint；两者缺失时导出项标 `not_verified` 而非通过 |

### 3.4 本版修复记录（相对上一次提交）

- **提交格式**：移除非白名单文件 `pytest.ini`（上次预检因它未进入沙箱，不涉及扣次数）；测试参数改由命令行传入。
- **正文丢失修复**：无正文占位符的布局（Title Only 等）改为安全区受控文本框并记录 `layout_adaptations`，新增回归测试。
- **异常与脏输出处理**：`run_case.py` 捕获非预期退出码/`SystemExit` 并写 `status=failed`、返回 1；输出目录每次清理重建；多案例工作目录按 `case_id` 隔离。
- **抽取稳健性**：PyMuPDF 把一句拆成两个文本块时按句续接合并；其余情况保持原文本抽取路径。
- **Linux 导出**：LibreOffice 调用使用临时独立用户配置目录（`-env:UserInstallation`），避免只读 HOME 或并发锁冲突。
- **契约呈现**：`result.json.changes.repairs[]` 改为映射真实修复动作（issue/strategy/action/slide/status），不再输出空字段。
- **调用说明**：`SKILL.md` 明确命令以 Skill 根目录为工作目录、Linux 使用 `python3` 或绝对路径。
