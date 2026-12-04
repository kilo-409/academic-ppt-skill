#!/usr/bin/env python3
"""deck_export.py — PPTX → PDF + 逐页 PNG 预览（soffice 回退链，如实记录失败）。

用法：
    python3 deck_export.py deck.pptx --pdf out.pdf --png-dir preview/ \
        --report export_check.json [--dpi 100]
"""
import argparse
import glob
import json
import os
import shutil
import subprocess
import sys


def _run(cmd, timeout=300):
    try:
        p = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        return p.returncode, (p.stderr or p.stdout or "")[-400:]
    except Exception as exc:  # noqa: BLE001
        return -1, str(exc)


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("deck")
    ap.add_argument("--pdf")
    ap.add_argument("--png-dir")
    ap.add_argument("--dpi", type=int, default=100)
    ap.add_argument("--report")
    args = ap.parse_args(argv)

    rep = {"input": args.deck, "pdf": {"status": "skipped"}, "png": {"status": "skipped"}}
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not os.path.exists(args.deck):
        rep["status"] = "failed"
        rep["error"] = "input not found"
    elif args.pdf:
        if not soffice:
            rep["pdf"] = {"status": "failed",
                          "reason": "soffice/libreoffice not found; PPTX 源文件不受影响"}
        else:
            outdir = os.path.dirname(os.path.abspath(args.pdf)) or "."
            rc, log = _run([soffice, "--headless", "--convert-to", "pdf",
                            "--outdir", outdir, args.deck])
            produced = os.path.join(outdir, os.path.splitext(os.path.basename(args.deck))[0] + ".pdf")
            if rc == 0 and os.path.exists(produced):
                if os.path.abspath(produced) != os.path.abspath(args.pdf):
                    shutil.move(produced, args.pdf)
                rep["pdf"] = {"status": "ok", "backend": soffice, "path": args.pdf,
                              "bytes": os.path.getsize(args.pdf)}
            else:
                rep["pdf"] = {"status": "failed", "backend": soffice, "rc": rc, "log": log}
    if args.png_dir and rep["pdf"].get("status") == "ok":
        os.makedirs(args.png_dir, exist_ok=True)
        if shutil.which("pdftoppm"):
            rc, log = _run(["pdftoppm", "-png", "-r", str(args.dpi), args.pdf,
                            os.path.join(args.png_dir, "slide")])
            pages = sorted(glob.glob(os.path.join(args.png_dir, "slide*.png")))
            rep["png"] = {"status": "ok" if pages else "failed", "backend": "pdftoppm",
                          "pages": len(pages), "dir": args.png_dir,
                          "log": log if not pages else ""}
        else:
            rep["png"] = {"status": "failed", "reason": "pdftoppm not found"}
    statuses = [v["status"] for v in (rep["pdf"], rep["png"]) if v["status"] != "skipped"]
    rep.setdefault("status", "ok" if statuses and all(s == "ok" for s in statuses)
                   else ("partial" if any(s == "ok" for s in statuses) else "failed"))
    # 字体解析（可查时）
    if shutil.which("fc-match"):
        rc, out = _run(["fc-match", "Noto Sans CJK SC"])
        rep["font_check"] = {"fc-match 'Noto Sans CJK SC'": out.strip() if rc == 0 else "unavailable"}
    out = json.dumps(rep, ensure_ascii=False, indent=2)
    if args.report:
        with open(args.report, "w", encoding="utf-8") as fh:
            fh.write(out + "\n")
        print(f"wrote {args.report}: status={rep['status']}")
    else:
        print(out)
    return 0 if rep["status"] == "ok" else 1


if __name__ == "__main__":
    sys.exit(main())
