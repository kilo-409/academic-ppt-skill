# 最小调用示例（示例性质，非正式案例结果）

> 输入为**虚构论文**的演示数据，输出仅为示意，不冒充任何正式测试案例的结果。

## 输入

- `mini_storyline.json`：虚构"某合金低温韧性研究"的主线抽取（含虚构数字 45 J）。
- `mini_plan.json`：5 页演示计划（封面/问题/方法/结果/结论），对应 5 分钟评审汇报。

## 调用

```bash
# 评测运行时 SKILL_DIR=/skills/weekly-skill
SKILL_DIR=/path/to/academic-ppt
mkdir -p /tmp/ppt-demo
python3 "$SKILL_DIR/scripts/deck_build.py" \
    --plan "$SKILL_DIR/examples/mini_plan.json" \
    --storyline "$SKILL_DIR/examples/mini_storyline.json" \
    --out /tmp/ppt-demo/talk.pptx --report /tmp/ppt-demo/build_report.json
python3 "$SKILL_DIR/scripts/deck_check.py" /tmp/ppt-demo/talk.pptx \
    --expect-slides 5 --report /tmp/ppt-demo/deck_check.json
python3 "$SKILL_DIR/scripts/deck_export.py" /tmp/ppt-demo/talk.pptx \
    --pdf /tmp/ppt-demo/talk.pdf --png-dir /tmp/ppt-demo/preview \
    --report /tmp/ppt-demo/export_check.json
# 编辑模式解析起始稿：
python3 "$SKILL_DIR/scripts/deck_check.py" /tmp/ppt-demo/talk.pptx --inspect
```

## 示意输出（示例）

- `talk.pptx`：5 页可编辑演示稿；每页主张式标题、要点、8pt 来源脚注、speaker notes；
  s4 结果页标题含虚构数字"45 J"，其来源在 footnote 与 evidence_map 中可定位。
- `build_report.json`：实际引擎（python-pptx 或 minipptx-fallback）、模板使用情况。
- `deck_check.json`：页数/notes/溢出/字号逐项结果。
- `export_check.json`：soffice 导出状态；soffice 缺失时如实 `failed`，不影响 PPTX 交付。

完整运行时还需按 `references/result_contract.md` 写 `/app/output/result.json`
（含 case_id、output_contract 全部字段、status、sources、uncertainty、change_records）。
