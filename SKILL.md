---
name: academic-ppt
description: 把论文或研究材料组织成可编辑、证据可追溯的学术演示稿（PPTX）。当用户要求依据给定论文/材料生成或编辑学术汇报 PPT（组会、开题、答辩、评审），并要求页级主张、图表引用、演讲备注、模板约束和导出检查时适用。覆盖主线抽取、页级规划、模板槽位填充、图表插入、版本与导出校验；不负责论文精读综述、数据可视化算法本身、文字润色和 PPT 软件开发。
---

# 学术 PPT 生成与编辑

把一份研究材料翻译成一版讲得清楚、查得回去、改得动的演示稿。三条铁律：

1. **页页有出处**：每页的每个数字、图表、结论都能定位到论文/材料的具体位置（页码、图号、表号、章节）；找不到来源的内容不上页。
2. **可编辑交付**：主交付物是真正可打开编辑的 PPTX（文本框为真实文本，非图片），模板母版不被破坏；PDF/PNG 只是检查用导出件。
3. **诚实状态**：缺图、缺数字、模板槽位不足、导出失败分别如实记录；不编造科学内容、不伪造渲染结果。

## 运行环境约定

- 输入：`/input/case.json`（含 `case_id`、`output_contract`）、`/input/task.md`、案例材料（论文 PDF、数据表、**模板文件**（.pptx/.potx）、编辑任务时的**起始稿**（.pptx）等）。逐个读取实际文件，不凭文件名猜内容。
- 工作区 `/app/work`；最终交付 `/app/output`，必须含 `result.json`（含 `case_id` 与 output_contract 全部原始字段）。
- Skill 安装于 `/skills/weekly-skill`（下文 `$SKILL_DIR`），引用资源用绝对路径。
- 预算有限（约 64 次请求 / 900 秒）：按阶段推进，先存可用的基础版结果再迭代。

## 工作流程

### 阶段 0：读取输入与契约（一次完成）

1. `ls -laR /input`；读 case.json，原样记录 `case_id` 与 `output_contract` 全部字段名。
2. 读 task.md，提取硬约束：**受众**（导师/评审/同行）、**时长**、**页数上限/要求**、**模板文件**、任务类型（**生成**新稿 或 **编辑**给定起始稿）、必须覆盖的要点。
3. 编辑模式：先用 `deck_check.py --inspect` 解析起始稿（页数、每页文本、母版/版式清单、图片清单），修改只针对任务点名或检查 failing 的页，其余页原样保留。

### 阶段 1：主线抽取（references/storyline.md）

从论文/材料抽取写入 `/app/work/storyline.json`：研究问题、方法要点（≤4 条）、核心结果（每条 = 一个页级主张 + 支撑数字 + 来源定位）、限制与结论。每个数字三要素齐全（值、单位、条件）才允许上页；图/表登记编号、标题、所在页。缺失与歧义入 `uncertainty`，不猜。

### 阶段 2：页级规划（references/slide_design.md）

写 `/app/work/slide_plan.json`：每页 `{id, role(封面/背景/方法/结果/讨论/结论/致谢), title(即本页主张的一句话), bullets(≤5条,每条≤2行), figures(引用的图表编号与来源页), speaker_notes(讲稿要点), sources}`。约束：总页数 ≤ task.md 要求；一页一个主张；图 3/图 4 等引用顺序服从叙事而非论文顺序时需在 notes 说明理由。

### 阶段 3：生成 PPTX（scripts/deck_build.py）

```bash
python3 "$SKILL_DIR/scripts/deck_build.py" --plan /app/work/slide_plan.json \
    --storyline /app/work/storyline.json \
    [--template /input/模板.pptx] [--figures-dir /app/work/figures] \
    --out /app/output/academic_talk.pptx --report /app/output/build_report.json
```

- 有模板且 python-pptx 可用：在模板副本上按版式槽位填充，**不新建母版、不改主题**。
- 无 python-pptx：自动回退到自带纯标准库生成器 minipptx（版式为近似，report 中如实标注 `engine: minipptx-fallback`）。
- 每页右下角自动加 6–8pt 来源脚注（`来源: paper.pdf p.5 Fig.2`）；每页写 speaker notes。
- 图表优先级：材料中的原图（PDF 页渲染裁剪）> 数据表重绘（matplotlib）> 结构占位框（标注"示意图，非论文原图"）。**禁止凭空生成曲线冒充数据图。**

### 阶段 4：导出与渲染检查（scripts/deck_check.py、deck_export.py）

```bash
python3 "$SKILL_DIR/scripts/deck_check.py" /app/output/academic_talk.pptx \
    --expect-slides N --report /app/output/deck_check.json
python3 "$SKILL_DIR/scripts/deck_export.py" /app/output/academic_talk.pptx \
    --pdf /app/output/academic_talk.pdf --png-dir /app/output/preview \
    --report /app/output/export_check.json
```

- 检查项：页数符合要求、每页有 notes、文本估算溢出、字号层级、图片存在且非占位、模板母版完整（编辑模式）。
- 导出：soffice/libreoffice 转 PDF，再转 PNG 预览逐页目检（重点：字体替换、文字溢出、图片裁切）。soffice 缺失时如实记 failed，不伪造预览。
- 检查不通过按 references/template_export.md 处置表修复，逐条记入 change_records，修后重跑。

### 阶段 5：证据映射、版本与 result.json

1. `/app/output/evidence_map.json`：每页 → 主张 → 来源定位（文件+页+图/表号+原句摘录≤40字）；编辑模式另附逐页 diff（修改类型、原值、新值、依据）。
2. `/app/output/result.json`：`case_id`、output_contract 全部原始字段、`status`（success/partial/failed，partial 写明限制）、`sources`、`uncertainty`、`change_records`、产物路径（pptx、pdf、preview、evidence_map、检查报告）。字段语义见 references/result_contract.md。
3. 先写诚实的基础版 result.json，产物完善后更新。

## 异常处理速查

| 情况 | 处置 |
|-|-|
| 论文缺关键图/数字 | 该页改用文字主张+来源脚注；入 uncertainty |
| 图片为位图无法取数 | 引用原图（渲染裁剪），不假装重绘取数 |
| 模板槽位不足 | 用最近版式，change_records 记录槽位映射；不改母版 |
| 字体缺失 | 用 template_export.md 回退栈，export_check 记录实际字体 |
| 页数超限 | 合并次要结果为"补充结果"页或移入 notes，记录取舍理由 |
| 导出失败 | 保留 PPTX，status=partial 并写明原因 |

## 提交前自查清单

- [ ] result.json 含 case_id 与 output_contract 全部原始字段
- [ ] PPTX 可打开编辑；页数、受众、时长符合 task.md；模板母版未被破坏
- [ ] 每页有主张式标题、speaker notes、来源脚注
- [ ] 每个数字/图注在 storyline.json 与 evidence_map.json 中有定位；无凭印象取整
- [ ] PDF 导出与逐页 PNG 预览真实生成（或如实记录失败）
- [ ] uncertainty、change_records 真实，无内容时为空数组
