# 主线抽取规则（阶段 1）

目标：产出 `/app/work/storyline.json`——整稿的唯一事实来源。页面不得出现 storyline.json 之外的科学内容。

## 抽取顺序

1. 先读 task.md：受众与时长决定取舍（评审=问题与结果权重高；组会=方法细节可保留）。
2. PDF 用 pdftotext 或平台 pdf-text 工具；按"摘要→结论→图注→结果节→方法节"顺序精读。
   长文先检索关键词与数值模式定位片段，再送模型精读，控制请求数。
3. 逐条登记，每条带 `source`（文件+页码+图/表/节号+原句摘录≤40字）。

## storyline.json 结构

```json
{
  "paper": {"title": "原文标题", "file": "paper.pdf", "venue_year": "材料自带信息，无则省略"},
  "problem": {"text": "研究问题一句话（原文措辞）", "source": {"loc": "p.1 Abstract", "quote": "..."}},
  "methods": [
    {"id": "m1", "text": "方法要点（≤25字/条，总量≤4条）", "source": {"loc": "p.3 §2.1", "quote": "..."}}
  ],
  "results": [
    {"id": "r1", "claim": "页级主张（一句话结论）",
     "numbers": [{"label": "指标", "value": 12.3, "unit": "MPa", "condition": "25 ℃"}],
     "figures": [{"ref": "Fig.2", "caption_topic": "图注主题", "page": 5}],
     "source": {"loc": "p.5 Fig.2 caption", "quote": "..."}}
  ],
  "limitations": [{"text": "限制/未来工作", "source": {"loc": "p.8", "quote": "..."}}],
  "conclusion": {"text": "结论一句话", "source": {"loc": "p.8 Conclusion", "quote": "..."}},
  "tables": [{"ref": "Table 1", "topic": "...", "page": 6}],
  "uncertainty": [{"item": "缺失/歧义内容", "reason": "missing|ambiguous", "handling": "不上页|按原文"}]
}
```

## 硬性规则

- **数字零编造**：值、单位、条件齐全才可上页；不取整、不"约等于"，除非原文如此。
- **原文术语**：术语、符号、缩写照抄原文；不自行翻译或统一。
- **图表分级**：`figures[].redraw` 只在该图有对应数据表且任务允许时为 true；显微照片、装置照片、截图类图只能引用原图。
- **冲突处理**：文件名/领域标签与实际内容冲突时以实际内容为准，记入 uncertainty。
- **编辑模式**：起始稿每页现有主张登记为 `existing_slides`（页码、标题、要点、来源脚注有无），修改不得偏离这些页已确认的事实，除非任务明确要求。
