#!/usr/bin/env python3
"""deck_build.py — 由 slide_plan.json 生成可编辑 PPTX。

引擎选择：python-pptx 可用 → 优先（支持模板槽位填充，保留母版）；
否则回退到 minipptx（纯标准库），report 如实标注 engine=minipptx-fallback。

用法：
    python3 deck_build.py --plan slide_plan.json --storyline storyline.json \
        [--template template.pptx] [--figures-dir DIR] \
        --out out.pptx --report build_report.json

slide_plan.json：{"slides": [...]}，每页字段见 references/slide_design.md；
figures[].file 给相对 --figures-dir 的图片文件名时插入图片，否则画结构占位框。
"""
import argparse
import json
import os
import shutil
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

FONT_STACK = "Noto Sans CJK SC"


def load_json(p):
    with open(p, encoding="utf-8") as fh:
        return json.load(fh)


def find_figure_file(fig, figures_dir):
    if not figures_dir:
        return None
    cand = fig.get("file")
    if cand:
        p = os.path.join(figures_dir, cand)
        if os.path.exists(p):
            return p
    return None


# ---------------------------------------------------------------- python-pptx
def build_with_pptx(plan, storyline, template, figures_dir, out, report):
    from pptx import Presentation  # type: ignore
    from pptx.util import Inches, Pt  # type: ignore
    from pptx.dml.color import RGBColor  # type: ignore

    if template and os.path.exists(template):
        work = os.path.join(os.path.dirname(os.path.abspath(out)) or ".", ".template_copy.pptx")
        shutil.copyfile(template, work)
        prs = Presentation(work)
        # 删除模板既有页（保留母版/版式）：从 sldIdLst 摘除并断开关系
        sldIdLst = prs.slides._sldIdLst  # noqa: SLF001
        removed = 0
        for sldId in list(sldIdLst):
            rId = sldId.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
            prs.part.drop_rel(rId)
            sldIdLst.remove(sldId)
            removed += 1
        report["template_used"] = True
        report["template_existing_slides_removed"] = removed
    else:
        prs = Presentation()
        prs.slide_width = Inches(13.333)
        prs.slide_height = Inches(7.5)
        report["template_used"] = False

    layouts = prs.slide_layouts
    layout_fb = []

    def pick_layout(*want_types):
        for lt in layouts:
            types = {ph.placeholder_format.type for ph in lt.placeholders}
            if all(t in types for t in want_types):
                return lt
        layout_fb.append(str(want_types))
        return layouts[min(1, len(layouts) - 1)]

    from pptx.enum.shapes import PP_PLACEHOLDER  # type: ignore
    TITLE, BODY = PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.BODY

    for idx, s in enumerate(plan.get("slides", []), 1):
        img_path = None
        for fig in s.get("figures", []):
            img_path = find_figure_file(fig, figures_dir) or img_path
        lt = pick_layout(TITLE, BODY) if not img_path else pick_layout(TITLE)
        slide = prs.slides.add_slide(lt)
        # 标题
        title_set = False
        body_tf = None
        for ph in slide.placeholders:
            t = ph.placeholder_format.type
            if t == TITLE and not title_set:
                ph.text = s.get("title", "")
                title_set = True
            elif t in (BODY, PP_PLACEHOLDER.OBJECT) and body_tf is None:
                body_tf = ph.text_frame
        if not title_set:
            tb = slide.shapes.add_textbox(Inches(0.5), Inches(0.3), Inches(12.3), Inches(1.0))
            r = tb.text_frame.paragraphs[0].add_run()
            r.text = s.get("title", "")
            r.font.size = Pt(30)
            r.font.bold = True
            r.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
            r.font.name = FONT_STACK
        if body_tf is None:
            tb = slide.shapes.add_textbox(Inches(0.5), Inches(1.5),
                                          Inches(8 if img_path else 12.3), Inches(5.0))
            body_tf = tb.text_frame
        body_tf.word_wrap = True
        for j, b in enumerate(s.get("bullets", [])):
            para = body_tf.paragraphs[0] if j == 0 else body_tf.add_paragraph()
            para.text = "• " + str(b)
            for r in para.runs:
                r.font.size = Pt(18)
                r.font.name = FONT_STACK
        # 图片或占位框
        if img_path:
            slide.shapes.add_picture(img_path, Inches(9.0), Inches(1.5), width=Inches(4.0))
        elif s.get("figures"):
            fig = s["figures"][0]
            if fig.get("mode") == "cite_original":
                ph_text = f'[{fig.get("ref", "图")} 原图未能从材料提取\n（见 uncertainty），此处不绘制]'
            else:
                ph_text = f'[示意图占位：{fig.get("ref", "图")}\n非论文原图]'
            box = slide.shapes.add_textbox(Inches(9.0), Inches(2.2), Inches(3.8), Inches(2.4))
            box.text_frame.text = ph_text
            for r in box.text_frame.paragraphs[0].runs:
                r.font.size = Pt(12)
                r.font.color.rgb = RGBColor(0x88, 0x88, 0x88)
        # 来源脚注
        fn = s.get("footnote") or "; ".join(x.get("loc", "") for x in s.get("sources", []) if x.get("loc"))
        if fn:
            tb = slide.shapes.add_textbox(Inches(0.5), Inches(7.0), Inches(12.3), Inches(0.4))
            r = tb.text_frame.paragraphs[0].add_run()
            r.text = fn if fn.startswith("来源") else f"来源: {fn}"
            r.font.size = Pt(8)
            r.font.color.rgb = RGBColor(0x88, 0x88, 0x88)
            r.font.name = FONT_STACK
        # 备注（notesMaster 缺 body 占位符时找任意文本框，再不行记入 report）
        if s.get("speaker_notes"):
            ns = slide.notes_slide
            ntf = ns.notes_text_frame
            if ntf is None:
                try:
                    from pptx.enum.shapes import PP_PLACEHOLDER as _PPP  # type: ignore
                    for ph in ns.placeholders:
                        if ph.placeholder_format.type == _PPP.BODY:
                            ntf = ph.text_frame
                            break
                except Exception:  # noqa: BLE001
                    ntf = None
            if ntf is not None:
                ntf.text = s["speaker_notes"]
            else:
                report.setdefault("notes_skipped", []).append(idx)
    if layout_fb:
        report["layout_fallback"] = layout_fb
    prs.save(out)
    if template and os.path.exists(work):
        os.remove(work)
    report["engine"] = "python-pptx"
    return report


# ---------------------------------------------------------------- minipptx
def build_with_minipptx(plan, storyline, figures_dir, out, report):
    from minipptx import MiniPptx
    deck = MiniPptx(title=storyline.get("paper", {}).get("title", "Academic Talk"))
    for s in plan.get("slides", []):
        img = None
        for fig in s.get("figures", []):
            p = find_figure_file(fig, figures_dir)
            if p:
                img = {"path": p, "caption": fig.get("ref", "")}
                break
        fn = s.get("footnote") or "; ".join(x.get("loc", "") for x in s.get("sources", []) if x.get("loc"))
        if fn and not fn.startswith("来源"):
            fn = f"来源: {fn}"
        bullets = list(s.get("bullets", []))
        if s.get("figures") and not img:
            fig = s["figures"][0]
            mode = fig.get("mode", "schematic")
            if mode == "cite_original":
                bullets.append(f'[{fig.get("ref", "图")} 原图未能从材料提取（见 uncertainty），此处不绘制]')
            else:
                bullets.append(f'[示意图占位：{fig.get("ref", "图")}，非论文原图]')
        deck.add_slide(s.get("title", ""), bullets, s.get("speaker_notes", ""), fn, img)
    deck.write(out)
    report["engine"] = "minipptx-fallback"
    report["template_used"] = False
    report["note"] = "python-pptx 不可用，使用纯标准库兜底引擎；模板保真降级为默认骨架。"
    return report


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("--plan", required=True)
    ap.add_argument("--storyline", required=True)
    ap.add_argument("--template")
    ap.add_argument("--figures-dir")
    ap.add_argument("--out", required=True)
    ap.add_argument("--report")
    args = ap.parse_args(argv)

    plan = load_json(args.plan)
    storyline = load_json(args.storyline)
    report = {"plan_slides": len(plan.get("slides", [])), "out": args.out}
    try:
        import pptx  # noqa: F401
        report = build_with_pptx(plan, storyline, args.template, args.figures_dir, args.out, report)
    except ImportError:
        report = build_with_minipptx(plan, storyline, args.figures_dir, args.out, report)
    report["slides_written"] = len(plan.get("slides", []))
    report["status"] = "ok" if os.path.exists(args.out) and os.path.getsize(args.out) > 0 else "failed"
    out = json.dumps(report, ensure_ascii=False, indent=2)
    if args.report:
        with open(args.report, "w", encoding="utf-8") as fh:
            fh.write(out + "\n")
    print(out)
    return 0 if report["status"] == "ok" else 1


if __name__ == "__main__":
    sys.exit(main())
