# 论文理解与研究主线

本文件约束从论文到 `research_thread.json` 的判断。确定性抽取器只保证“有据可查”，Agent 在需要叙事判断时必须按本文件阅读原文并写回结构化结果。

## 阅读顺序

1. 先读标题、摘要、引言最后两段、方法与实验的总起段、结果标题、讨论/局限、结论。
2. 记录研究问题（作者试图回答什么）与核心主张（作者声称解决了什么），不要把方法步骤当成研究问题。
3. 对每个候选要点回查原文段落，记录页码/章节/段落定位与原文摘录；摘要中的数字不能替代结果表中的数字，除非结果页缺失。
4. 检查作者是否明确陈述局限。仅在原文有相应句子时写入 `limitations`；没有就留空，由规划器生成“未明确说明”的局限页。

## 研究主线结构

`schemas/research_thread.schema.json` 定义自由结构；规划器按以下类别读取：

| 类别 | 内容 | 常见来源 |
|---|---|---|
| `background` / `motivation` | 领域事实、挑战、为什么值得研究 | Abstract、Introduction |
| `problem` / `research_questions` | 明确的问题、待验证假设、研究问题 | Introduction 末尾、Problem Statement |
| `methods` | 核心方法、组件、训练目标、关键设计 | Method、Model、Algorithm |
| `experiments` | 数据、基线、指标、实现细节 | Experiments、Setup |
| `key_results` | 主要定量结果与比较 | Results、主表、主图 |
| `discussion` / `limitations` | 作者解释、边界条件、明确承认的局限 | Discussion、Limitations |
| `conclusions` / `open_questions` | 结论、未来工作 | Conclusion、Discussion 末尾 |

每条为 `{"text": "...", "evidence_ids": ["E001"]}`。没有证据的句子不得作为事实条目；若确需保留“作者未报告 X”，应写成元陈述（meta claim），不附证据 ID，并在 `uncertainty` 说明。

## 取舍规则

- 一页只承载一个核心信息。将“问题—方法—结果”分配到不同页面，不在一页堆叠背景、方法和结果。
- 优先保留：核心问题、关键方法差异、主结果及其对照、作者明确承认的局限。次要消融、数据集细节与相关工作仅在预算允许时保留。
- 数字按原文精度保留：原文 `91.3%` 不写 `91%`；原文 `about 2x` 不写 `2.0x`；原文 `on Benchmark X` 不删除数据集限定。
- 不加入论文未提供的“常识补充”或外部比较；外部背景若必须出现，必须由用户提供或单列为非论文证据并在计划中标记。
- 不把相关性写成因果：`X is associated with Y` 不写成 `X causes Y`。对推断性句子使用 `may / suggest / likely` 等措辞。
- 摘要与结果冲突时，以结果部分为准，并在 `uncertainty` 记录冲突，不擅自选择对作者有利的数字。

## 质量判断（可复查）

对“为什么选这一条”的判断写成可复查依据：来源章节、显著性（主结果/消融/次要）、与核心主张的直接关系。标题与取舍是主观判断，报告允许人工复核与调整，不把确定性脚本的排序当作学术评价。

## 确定性抽取器的边界

`extract_paper.py` 以英文/中文标题、编号标题与常见章节名切分章节；`build_evidence.py` 的确定性主线选取是基线方案，按句子线索和章节类别选句，不做深层语义理解。若标题识别错误、图表缺失或段落串行，应在 `paper_text.json` 的 `warnings` 与 `assumptions.md` 中可见；Agent 模式应读取原文修正 thread/evidence，而不是修改脚本去“制造”结果。

## 缺失输入与阻断

- PDF 无可抽取文本（扫描件）：抽取器返回警告；需 OCR 或用户提供文本版。不要在无文本层时伪造引文。
- 模板不是 `.pptx` 或打不开：阻断，提示模板需为 PowerPoint 2007+ 文件。
- 论文页数/语言与任务约束冲突：非关键歧义按模式处理（autonomous 记录假设）。
