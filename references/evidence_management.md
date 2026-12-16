# 证据管理与核对

每条进入页面的论文事实必须关联证据 ID；证据库是内容审计与人工复核的唯一索引。

## 证据条目字段

依据 `schemas/evidence.schema.json`：

| 字段 | 说明 |
|---|---|
| `evidence_id` | 稳定 ID（默认 `E001` 递增）；页面引用必须存在 |
| `type` | `background|problem|method|experiment|result|discussion|limitation|conclusion|figure|table|metadata` |
| `content` | 规范化后的陈述（不超过 300 字符为宜） |
| `source` | 对象：`page`、`section`、`section_id`、`paragraph_id`、`figure_id`/`table_id`、`locator`、`url`/`doi` |
| `evidence_text` | 原文摘录（用于复现与核对，不等于页面文字） |
| `confidence` | `high|medium|low`；无法在原文定位时降级 |
| `interpretation` | `direct`（原文直接陈述）、`paraphrase`（转述）、`inference`（推断）、`uncertain`（不确定） |
| `tags` | 可选主题标签 |
| `verified` | 布尔或对象；程序会写入 `verification.status` |

## 定位与验证

`build_evidence.py` 的验证流程：

1. 优先用 `source.page` + `evidence_text` 在对应页文本中查找；匹配时做空白/标记归一化。
2. 无页码时跨全文查找，并回填首个命中页；找不到时保留原信息、`confidence` 降级并在 `verification` 标注 `not_found`。
3. 已有的 `verification` 不覆盖用户提供的可定位说明，但程序复核结果写入字段，避免“自称已验证”。
4. 图表证据检查 `figure_id`/`table_id` 是否存在于 `figure_index.json`，并在图表页文本中定位引文。

页面构造与 `audit_content.py` 另外执行：

- **C3/C4**：每页非元陈述至少一个有效证据 ID，覆盖率统计为 `evidence_ids` 非空的条目比例。
- **C5/C6**：抽取页面整数/小数/百分比/范围 token，在被引用证据的 `content + evidence_text` 中查找；同时识别常见百分比↔小数/比例换算。无法对上即 `major` 失败。
- **C8**：文本框/备注中出现的 `Figure N` / `Table N` 必须在 `figure_index.json` 中存在。
- **C9**：局限页要么有证据条目，要么明确写“未明确说明”（元陈述）。

注意：C5 只检查“有没有出处/能不能对上”，不判断数字在科学上是否合理；合理性由人工审阅。

## 解释等级与措辞

| 等级 | 用法 | 页面允许的写法 |
|---|---|---|
| `direct` | 原文直接给出的结果/事实 | 可直接陈述，保留原文单位与限定 |
| `paraphrase` | 不改语义的压缩转述 | 可陈述，但不得升级确定性或删限定 |
| `inference` | 跨句综合/作者未直说的含义 | 必须带 hedge：`suggest / may / likely / consistent with / 可能 / 提示 / 倾向于` |
| `uncertain` | 来源不完整、冲突或低置信 | 写成不确定，或移到备注/报告，不能伪装成确定结论 |

`audit_content` 的 C11 会对 `inference`/`uncertain` 页面文字要求 hedge；缺少则告警。

## 数值规则

- 保留原文精度与符号：`91.3%`、`+4.6 pp`、`7.4 percentage points`、`p < 0.05`、`n = 1,200`。
- 文本中的 `4.6 percentage points` 不要改写成 `4.6%`（相对变化与绝对百分点不同）。
- 范围/置信区间（`86.2–91.3%`、`95% CI [84.0, 88.1]`）两端数字都进入核对。
- 单位换算仅在原文给出换算关系时使用；脚本能识别 `% ↔ 小数/比例`，其他换算（小时/分钟、千/百万）需人工核对并写入证据。
- 不要把表格中未显示的“补齐数字”“约等于”写进页面。

## 最低覆盖与失败处理

- 每个核心类别（background/problem/method/result/limitation/conclusion）至少 1 条证据；证据总量不足时报告覆盖缺口，不用空话填充。
- 证据无法定位时优先修正 `source.page`/`evidence_text`；确实找不到就降级或删除该条目，不能保留高置信度假证据。
- 证据库与页面数字冲突时，以论文原文为准；若页面已生成，修正计划/证据后重跑受影响阶段（缓存按输入哈希自动失效）。
