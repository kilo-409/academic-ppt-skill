# result.json 契约（阶段 5）

`/app/output/result.json` 是评审入口。规则：

1. **逐字包含 `/input/case.json` 的 `output_contract` 声明的全部字段**（字段名与嵌套结构以 case.json 为准）。
2. 必须含 `case_id`，与输入一致。
3. 本 Skill 固定补充的顶层字段（契约已含同名字段时以契约为准）：

```json
{
  "case_id": "<来自 case.json>",
  "status": "success | partial | failed",
  "summary": "交付了什么（≤80字）：X页PPTX+PDF+证据映射；编辑模式注明改了哪些页",
  "artifacts": {
    "deck_pptx": "academic_talk.pptx",
    "deck_pdf": "academic_talk.pdf",
    "preview_dir": "preview/",
    "evidence_map": "evidence_map.json",
    "build_report": "build_report.json",
    "deck_check": "deck_check.json",
    "export_check": "export_check.json"
  },
  "deck_meta": {"slides": 9, "audience": "评审", "duration_min": 10,
                "template_used": true, "engine": "python-pptx|minipptx-fallback"},
  "sources": [{"file": "paper.pdf", "role": "storyline|figures|data|template|starting_deck"}],
  "uncertainty": [{"item": "...", "reason": "missing|ambiguous|conflict|export_failure", "handling": "..."}],
  "change_records": [{"slide": "s3", "type": "text|layout|figure|add|remove|reorder",
                      "before": "...", "after": "...", "reason": "..."}]
}
```

## status 判定

- `success`：PPTX 生成且检查通过，PDF 导出成功，证据映射完整，契约字段有实质内容。
- `partial`：PPTX 已交付但导出失败 / 部分图表缺失 / 模板槽位降级等；`summary` 或 `uncertainty` 写明限制。
- `failed`：无法产出 PPTX。仍写 result.json 说明原因与 /app/work 中间产物。

## 诚实性要求

- `sources` 只列实际打开并使用过的文件。
- `uncertainty`/`change_records` 无内容时给 `[]`，不省略、不编造。
- 不填写 benchmark 分数，不声称"复现论文结果"。
- 先写基础版 result.json（可为 partial），产物完善后更新；中途停止也有合规输出。
