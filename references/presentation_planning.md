# 演示规划

将研究主线转化为逐页计划（`schemas/slide_plan.schema.json`），核心是“每页一个信息 + 证据可查 + 图表为内容服务”。

## 计划字段

```json
{
  "slide_id": "S06",
  "role": "results",
  "title": "ACA achieves 91.3% accuracy on Benchmark X",
  "key_message": "...",
  "content": [{"text": "...", "evidence_ids": ["E004"], "level": 0}],
  "visuals": [{"figure_id": "Figure 1", "image": "figures/...png", "caption": "...", "fit": "contain", "evidence_ids": ["E004"]}],
  "layout_requirements": {"preferred_layout": "title_content"},
  "speaker_notes": {"script": "..."},
  "uncertainty": [],
  "quality_constraints": {"preserve_numbers": true, "preserve_qualifiers": true}
}
```

`role` 取 `title|background|problem|methods|experiments|results|discussion|limitations|conclusions`。

## 叙事顺序

标准顺序：封面 → 背景/动机 → 问题/研究问题 → 方法 → 实验设置 → 主要结果（含图表）→ 讨论 → 局限 → 结论。时间不足时按以下优先级压缩：

1. 合并 background 与 problem；
2. 方法保留核心差异，次要模块进入讲稿；
3. 结果只保留主结果和主图/主表，次要消融放讲稿；
4. 局限与结论不删除；可将局限并入讨论页。

每页 3–5 条要点为宜；超过 5 条或单条超过约 2 行时考虑拆页。结果页每页最多 1 个主图/表（或 2 个紧密相关的面板），并在标题或要点中说明“看图结论”，不要求听众自己读坐标。

## 标题

- Agent 标题优先写成结论/行动标题（例如 `ACA improves worst-group accuracy by 7.4 points on Benchmark X`），避免只有“Results”“Method”的空标题。
- 确定性规划器从主张句生成标题：去掉 `In this paper / However` 等起句词，保留首句的完整主句（不省略成 `...` 片段）；长标题按从句分割而不截断单词，除非不得已。
- 标题不可加入原文没有的数字或因果；标题中的数字同样进入数值核对。
- 正文标题占位符若过小（模板自身限制），优先缩短标题或换布局；不要缩小到低于配置的标题下限。

## 讲稿（speaker notes）

- 每页都有备注：先读本页要点，再给讲解顺序、数字/限定条件与图表指向；不得引入页面和证据之外的新事实/数字。
- 结果页讲稿明确“图里比较了什么、主结果是什么、对照是什么”，不要背全文。
- 备注是“演讲提示”，不是论文摘要；建议每条要点对应 1–2 句。
- `audit_content` 的 C10 检查备注存在与长度，C10b 对备注数字与证据做核对；无证据的新数字会触发警告。
- PDF 导出通常不含备注，备注在 PPTX 中按结构验证（见 `export_validation.md`）。

## Ghost Deck（无样式结构测试）

在排版前，将计划按页输出为纯文本/标题序列（Ghost Deck），检查：

- 只读标题能否复述“问题—方法—结果—局限—结论”的完整故事；
- 是否存在重复页、无证据页、只有方法没有结果、跳步或预算溢出；
- 每页标题是否承担信息而非仅标签；
- 局限页是否存在（原文没有时是明确声明页）。

`run.py` 会把 Ghost Deck 写入 `analysis/ghost_deck.md` 与 `slide_plan.json.meta.ghost_deck`；确定性检查覆盖标题/页数/局限。

## 预算与时长

`task_config.duration_min` 控制页数预算（约 1–1.5 分钟/页，含封面与局限；总页数上限 `max_slides`、下限 `min_slides`）。确定性规划器顺序为：先确保核心角色（cover/background/problem/method/experiment/results/limitations/conclusion 在证据存在时生成），再按预算合并/裁剪，不丢局限与结论。若核心内容页数大于预算，优先拆并而不是删数字。

## 布局偏好

- 封面：`cover`（优先选择含标题+副标题的布局）。
- 文本页：`title_content`。
- 图片页：只有当标题短且只有 1 条要点时才偏好 `picture`（Picture with Caption）；否则用 `title_content` 并在构建时拆分“左文右图”，避免模板图片占位符过小导致图片缩成邮票。
- 没有合适布局时回退到 `title_content` 或 `title_only`，回退记录在构建清单。

## Agent 修改计划时的检查

1. 每条内容有证据 ID，且不超出证据的语义强度。
2. 数值、单位、限定条件与原文一致；推断有 hedge。
3. 图表引用存在且在 `visuals` 中；图/表编号与正文一致。
4. 标题与要点不重复堆叠；一页只讲一件事。
5. 局限页存在；结论来自结果而非口号。
6. 重新运行 `plan_slides.py --plan` 校验 schema 与规范化，再重建、修复、审计。
