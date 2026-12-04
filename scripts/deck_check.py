#!/usr/bin/env python3
"""deck_check.py — PPTX 结构与版面检查（仅标准库）。

检查：页数、每页 notes、文本溢出估算、字号下限、图片存在、字体清单；
--inspect 模式输出起始稿结构摘要（编辑模式阶段 0 用）。

用法：
    python3 deck_check.py deck.pptx --expect-slides 10 --report deck_check.json
    python3 deck_check.py deck.pptx --inspect --report inspect.json
"""
import argparse
import json
import math
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
EMU_PER_PT = 12700


def est_w(text, sz_pt):
    w = 0.0
    for ch in text:
        w += sz_pt if ord(ch) > 0x2E7F else sz_pt * 0.56
    return w


def slide_texts(zf, name):
    root = ET.fromstring(zf.read(name))
    boxes = []
    for sp in root.iter(f"{P}sp"):
        off = sp.find(f".//{A}off")
        ext = sp.find(f".//{A}ext")
        if off is None or ext is None:
            continue
        x, y = int(off.get("x", 0)), int(off.get("y", 0))
        w, h = int(ext.get("cx", 0)), int(ext.get("cy", 0))
        paras = []
        for p in sp.iter(f"{A}p"):
            txt = "".join(t.text or "" for t in p.iter(f"{A}t"))
            szs = [int(r.get("sz", "1800")) / 100 for r in p.iter(f"{A}rPr") if r.get("sz")]
            paras.append((txt, max(szs) if szs else 18.0))
        if any(t.strip() for t, _ in paras):
            boxes.append({"x": x, "y": y, "w": w, "h": h, "paras": paras})
    return boxes


def notes_text(zf, i):
    name = f"ppt/notesSlides/notesSlide{i}.xml"
    if name not in zf.namelist():
        return ""
    root = ET.fromstring(zf.read(name))
    return " ".join(t.text or "" for t in root.iter(f"{A}t")).strip()


def check(path, expect_slides=None, min_font=9.0):
    rep = {"file": path, "checks": [], "failing": 0}
    try:
        zf = zipfile.ZipFile(path)
    except Exception as exc:  # noqa: BLE001
        return {"file": path, "status": "error", "error": str(exc), "checks": [], "failing": 1}
    names = zf.namelist()
    slides = sorted((n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
                    key=lambda s: int(re.search(r"\d+", s).group()))
    rep["slides"] = len(slides)
    rep["has_master"] = any("slideMaster" in n for n in names)
    rep["media_files"] = len([n for n in names if n.startswith("ppt/media/")])

    def add(check_name, element, status, detail):
        rep["checks"].append({"check": check_name, "element": element,
                              "status": status, "detail": detail})
        if status == "fail":
            rep["failing"] += 1

    if expect_slides is not None:
        ok = len(slides) <= expect_slides
        add("slide_count", "(deck)", "pass" if ok else "fail",
            f"{len(slides)} slides vs required ≤{expect_slides}")

    min_sz_seen = None
    for i, sname in enumerate(slides, 1):
        for box in slide_texts(zf, sname):
            box_w_pt = box["w"] / EMU_PER_PT
            box_h_pt = box["h"] / EMU_PER_PT
            used = 0.0
            for txt, sz in box["paras"]:
                min_sz_seen = sz if min_sz_seen is None else min(min_sz_seen, sz)
                if not txt.strip():
                    continue
                lines = max(1, math.ceil(est_w(txt, sz) / max(box_w_pt, 1)))
                used += lines * sz * 1.25
            if used > box_h_pt * 1.15:  # 15% 冗余
                preview = box["paras"][0][0][:20] if box["paras"] else ""
                add("text_overflow", f"slide{i}", "fail",
                    f"est {used:.0f}pt > box {box_h_pt:.0f}pt: '{preview}…'")
        nt = notes_text(zf, i)
        add("speaker_notes", f"slide{i}", "pass" if len(nt) >= 10 else "fail",
            f"notes {len(nt)} chars")
    if min_sz_seen is not None and min_sz_seen < min_font:
        add("min_font", "(deck)", "fail", f"min font {min_sz_seen}pt < {min_font}pt")

    # 字体清单
    fonts = set()
    for n in slides:
        for m in re.finditer(rb'typeface="([^"+]+)"', zf.read(n)):
            fonts.add(m.group(1).decode("utf-8", "replace"))
    rep["fonts"] = sorted(fonts)
    rep["status"] = "pass" if rep["failing"] == 0 else "fail"
    return rep


def inspect(path):
    rep = inspect_deck(path)
    return rep


def inspect_deck(path):
    zf = zipfile.ZipFile(path)
    names = zf.namelist()
    slides = sorted((n for n in names if re.fullmatch(r"ppt/slides/slide\d+\.xml", n)),
                    key=lambda s: int(re.search(r"\d+", s).group()))
    out = {"file": path, "slides": len(slides),
           "masters": [n for n in names if "slideMaster" in n and n.endswith(".xml")],
           "layouts": len([n for n in names if re.fullmatch(r"ppt/slideLayouts/slideLayout\d+\.xml", n)]),
           "media": [n for n in names if n.startswith("ppt/media/")],
           "pages": []}
    for i, sname in enumerate(slides, 1):
        texts = []
        for box in slide_texts(zf, sname):
            texts.extend(t for t, _ in box["paras"] if t.strip())
        out["pages"].append({"page": i, "title": texts[0][:60] if texts else "",
                             "n_paras": len(texts), "has_notes": bool(notes_text(zf, i))})
    return out


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("--expect-slides", type=int)
    ap.add_argument("--min-font", type=float, default=8.0,
                    help="字号下限（pt）；来源脚注允许 8pt，正文应 ≥14pt")
    ap.add_argument("--inspect", action="store_true")
    ap.add_argument("--report")
    args = ap.parse_args(argv)
    rep = inspect(args.deck) if args.inspect else check(
        args.deck, args.expect_slides, args.min_font)
    out = json.dumps(rep, ensure_ascii=False, indent=2)
    if args.report:
        with open(args.report, "w", encoding="utf-8") as fh:
            fh.write(out + "\n")
        print(f"wrote {args.report}" + ("" if args.inspect else
              f": status={rep['status']} failing={rep['failing']} slides={rep.get('slides')}"))
    else:
        print(out)
    if args.inspect:
        return 0
    return 2 if rep.get("status") == "error" else (1 if rep.get("failing") else 0)


if __name__ == "__main__":
    sys.exit(main())
