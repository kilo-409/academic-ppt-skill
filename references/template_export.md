# 模板约束与导出处置（阶段 3–4）

## 模板规则

- 模板/起始稿是**只读输入**：一律在副本上操作（`cp template.pptx /app/work/`），不覆盖 /input。
- python-pptx 可用时：用模板既有版式（slide_layouts）填槽位；只写 placeholder/文本框内容，**不新建母版、不改 theme、不动页脚设置**。
- 槽位不匹配（如模板无"两内容"版式）：选最接近的版式并在 build_report 记录 `layout_fallback`；禁止为凑版式修改母版。
- 无模板或 python-pptx 缺失：回退 minipptx 默认骨架（slide_design.md 的版式约定），report 标 `engine: minipptx-fallback`，这是如实降级而非失败。

## 图表插入规则

| 图的类型 | 处置 |
|-|-|
| 论文位图（照片、显微图、截图） | pdftoppm 渲染所在页并裁剪原图插入，图注照抄编号 |
| 数据图且有数据表 | 可用 matplotlib 按数据表重绘，图内标注"数据: Table X p.Y" |
| 机制/流程示意 | 文本框+形状拼结构占位，标注"示意图，非论文原图" |
| 找不到来源的图 | **不画**。该页改文字主张 |

## 检查项（deck_check.py）

页数 vs 要求；每页 notes 有无；文本溢出估算（字数×字号 vs 文本框尺寸）；字号低于 10pt 告警；图片存在性；编辑模式下母版文件哈希与起始稿一致性（保持=通过）。

## 修复处置表（按序尝试，逐条记 change_records）

| 问题 | 处置顺序 |
|-|-|
| 文本溢出 | 1. 精简要点文字 2. 拆页 3. 降字号（正文≥14pt 为止） |
| 字号被模板压小 | 换用更大字号的版式槽位；不手工覆盖主题 |
| 图片裁切 | 改为等比缩放适应框（fit inside），不拉伸 |
| 页数超限 | 合并次要结果页；细节移 notes；最后加附录页 |

## 导出（deck_export.py）

- `soffice --headless --convert-to pdf`（回退 `libreoffice`）；再 `pdftoppm -png -r 100` 出逐页预览。
- 逐页目检 PNG：字体替换（衬线变无衬线/方框字）、文字出框、图片缺失/裁切。发现即回阶段 3 修。
- soffice 缺失：export_check.json 记 `status: failed` 及原因，PPTX 照常交付，result.json 记 partial。**不伪造 PDF/PNG。**
- 字体回退栈：`Noto Sans CJK SC, Source Han Sans SC, WenQuanYi, Microsoft YaHei, SimHei, Arial, DejaVu Sans`；导出报告记录 soffice 实际解析字体（fc-match 可查时）。
