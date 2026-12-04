# Academic PPT Skill

把论文/研究材料组织成**可编辑、证据可追溯**的学术演示稿（PPTX）的 Agent Skill。
交付：PPTX 源文件（含演讲备注与页级来源脚注）、PDF 导出与逐页 PNG 预览、页级证据映射、检查与版本记录。

- **适用**：组会、开题/中期、答辩、项目评审等学术汇报的生成与编辑。
- **不适用**：论文精读综述、数据可视化算法本身、文字润色、PPT 软件开发。

## 目录结构

```
SKILL.md                        # Skill 本体：触发条件、六阶段工作流、异常处置、自查清单
references/
  storyline.md                  # 阶段1：主线抽取（问题/方法/结果/限制，每条带来源定位）
  slide_design.md               # 阶段2：页级规划（一页一主张、时长-页数骨架、版式约定）
  template_export.md            # 阶段3-4：模板槽位规则、图表插入分级、修复处置表
  result_contract.md            # 阶段5：result.json 字段契约与 status 判定
scripts/
  minipptx.py                   # 纯标准库最小 PPTX 生成器（兜底引擎，可编辑+备注+图片）
  deck_build.py                 # 构建器：python-pptx 优先（保模板母版），minipptx 兜底
  deck_check.py                 # 检查：页数/备注/溢出/字号/字体/媒体；--inspect 解析起始稿
  deck_export.py                # soffice→PDF、pdftoppm→PNG 预览，失败如实记录
templates/
  slide_plan.template.json      # 页级规划骨架（五角色示例）
examples/
  README.md                     # 最小调用示例（示例性质，非正式案例结果）
  mini_storyline.json           # 虚构论文的抽取示例
  mini_plan.json                # 对应的 5 页计划示例
```

## 依赖

- `deck_check.py`、`minipptx.py`：**纯标准库**，无依赖。
- `deck_build.py`：优先 python-pptx（`pip install python-pptx`，评测环境通常预装）；缺失时自动回退 minipptx 并在报告中标注。
- `deck_export.py`：soffice/libreoffice + pdftoppm；缺失时如实记 failed，PPTX 源文件不受影响。
- 中文渲染需要任一 CJK 字体（Noto Sans CJK / Source Han / WenQuanYi）。
- Skill 在评测环境安装于 `/skills/weekly-skill`，SKILL.md 内以 `$SKILL_DIR` 引用资源。

## 调用方式

Agent 加载 Skill 后按 SKILL.md 六阶段执行；手工等价流程见 `examples/README.md`。
要点：先读 `/input/case.json`（case_id、output_contract）与 `task.md`（受众/时长/页数/模板），
抽取 storyline（每条带来源），规划 slide_plan（一页一主张），构建 PPTX（模板只读、副本操作、
不动母版），导出检查，最后写 evidence_map.json 与 result.json。

## 关键设计

- **页级证据链**：每页自动写 8pt 来源脚注；evidence_map.json 逐页映射到论文页码/图号/表号+原句摘录。数字要求值、单位、条件三齐全，禁止凭印象取整。
- **模板保真**：python-pptx 路径在模板副本上用既有版式填槽位，删除模板既有页时保留母版/版式/主题；槽位不匹配时记录 layout_fallback 而不改母版。
- **可恢复降级**：无 python-pptx → minipptx 兜底（报告标注）；无 soffice → 交付 PPTX 并如实记 partial。任何失败不伪造产物。
- **图表诚实分级**：位图只引用原图（渲染裁剪）；有数据表才可重绘；机制图标注"示意图，非论文原图"；找不到来源的图不画。
- **版本可复核**：slide_plan.json + build_report + deck_check + export_check + change_records 构成完整审计链；编辑模式附逐页 diff。

## 限制

- 文本溢出为启发式估算（CJK 1.0em/西文 0.56em），个别字体下 ±10% 误差；关键页建议目检导出 PNG。
- minipptx 兜底引擎只支持默认 16:9 骨架（标题/要点/图/脚注/备注），不支持模板；这是如实降级，报告中可见。
- python-pptx 删除模板既有页采用 sldIdLst 摘除法，主流 Office/WPS/LibreOffice 均可打开；个别软件可能保留孤立部件，不影响显示与编辑。

## 维护

- 版本：v1.0.0（2026-12，玻尔 AI 产品周赛·地大分站赛第二期参赛作品）。
- 排查顺序：deck_check.json → export_check.json → build_report.json → slide_plan.json → storyline.json。
