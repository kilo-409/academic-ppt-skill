# 页级规划规范（阶段 2）

目标：产出 `/app/work/slide_plan.json`。核心原则：**一页一个主张，标题即结论**。

## 叙事骨架（按时长伸缩）

| 时长 | 总页数 | 骨架 |
|-|-|-|
| ≤5 min | 5–7 | 封面 / 问题 / 方法 / 结果×1–2 / 结论 |
| 10 min | 8–12 | 封面 / 问题与背景 / 方法×1–2 / 结果×2–4 / 讨论与限制 / 结论 |
| ≥20 min | 12–20 | 增加背景×2、方法×2–3、结果×4–6、展望 |

页数硬性以 task.md 为准；超限时先合并次要结果，再把细节移入 speaker notes，最后动用附录页（附录不计入主叙事但要标注）。

## 每页字段

```json
{
  "id": "s3",
  "role": "cover|problem|background|method|result|discussion|conclusion|appendix",
  "title": "本页主张（结论式一句话，≤30字；结果页标题含关键数字）",
  "bullets": ["≤5条，每条≤2行（约40字），支撑title而非重复title"],
  "figures": [{"ref": "Fig.2", "mode": "cite_original|redraw_from_table|schematic",
               "source_page": 5, "placement": "right|bottom|full"}],
  "speaker_notes": "3–6句讲稿：先讲这页要让听众记住什么，再讲证据，最后过渡句",
  "sources": [{"loc": "paper.pdf p.5 Fig.2", "quote": "≤40字"}],
  "footnote": "来源: paper.pdf p.5 Fig.2; Table 1 p.6"
}
```

## 取舍与排序

- 结果页排序服从叙事主线（最重要的结果先讲），不必等于论文图号顺序；调整时在 notes 写明理由。
- 方法页只留"听众理解结果所必需"的步骤；其余进 notes 或附录。
- 每页信息量：1 个主张 + ≤5 条要点 + ≤1 张主图。放不下就拆页，不缩字号硬塞。

## 版式约定（无模板时的默认骨架）

- 16:9（12192000×6858000 EMU）；标题区顶部 0.5–1.4 英寸；正文区左右留白 ≥0.6 英寸。
- 字号层级：标题 28–32pt 粗体，正文 18–20pt，图注/脚注 10–12pt，来源脚注 8pt 灰。
- 配色：主色 #1F4E79（深蓝），强调 #C00000（暗红），正文 #222222；不引入第三种强调色。
- 图占版面 ≤60% 宽度时文字在侧；全宽图配底部一行图注。

## 编辑模式

- slide_plan 标注每页 `action: keep|edit|add|remove|reorder`；keep 页不进构建输出（直接保留原页）。
- 编辑页记录 `edit_of: 原页码` 与 `change_reason`（任务指令或检查 failing 项）。
