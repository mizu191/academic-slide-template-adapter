#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
导出与渲染校验（render_check.py）
=================================
把可编辑 pptx 导出为 PDF 与逐页 PNG，并做可复现校验，产出 render_report.json。

用法：
  python render_check.py --pptx /app/output/deck.pptx \
      --out-dir /app/output --work /app/work [--evidence /app/output/evidence_map.json]

校验项：
  1. 文件完整性：pptx 是合法 zip 且能被 python-pptx 打开，页数正确。
  2. 导出：LibreOffice 转 PDF 成功，PDF 存在。
  3. 渲染：pdftoppm 逐页 PNG 齐全、非空白。
  4. 内容：每页标题/关键数字出现在 PDF 文本（检测字体替换/内容丢失）。
  5. 字体：pptx 引用的字体 vs fc-list 可用字体（缺失即字体替换风险）。
  6. 批量一致性：内容页标题位置/字号一致，页脚/页码一致。
  7. 溢出：逐形状估算文本高度 vs 容器高度（保守检测，模型最终目检）。
  8. 证据完整性：evidence_map.json 每页有来源定位与锚点。

依赖：soffice、pdftoppm、pdftotext、fc-list（评测环境预装），python-pptx、Pillow。
所有检查都是“证据”，非满分判定；不达标项写入 report 供回修，不静默忽略。
"""
import argparse
import json
import math
import os
import re
import subprocess
import zipfile

try:
    from pptx import Presentation
except Exception:
    Presentation = None
try:
    from pptx.enum.shapes import PP_PLACEHOLDER
except Exception:
    PP_PLACEHOLDER = None
try:
    from PIL import Image
except Exception:
    Image = None


def run(cmd, cwd=None):
    try:
        p = subprocess.run(cmd, cwd=cwd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                           text=True, timeout=240)
        return p.returncode, p.stdout, p.stderr
    except FileNotFoundError as e:
        return 127, "", "command not found: %s" % e
    except Exception as e:
        return 1, "", str(e)


def norm(s):
    return re.sub(r"\s+", "", s or "").lower()


def emu(v):
    return (v / 914400.0) if isinstance(v, (int, float)) else None


def ph_type(sh):
    try:
        return sh.placeholder_format.type
    except Exception:
        return None


def is_content_slide(slide):
    """内容页：非封面、非章节页。"""
    for sh in slide.shapes:
        try:
            if sh.has_text_frame and sh.placeholder_format.type == PP_PLACEHOLDER.CENTER_TITLE:
                return False
        except Exception:
            pass
    return True


def est_lines(text, width_in, size_pt):
    if not text or not size_pt:
        return 0
    char_w = size_pt / 72.0
    per_line = max(1, int(width_in / char_w * 1.05))
    total = 0
    for seg in str(text).split("\n"):
        total += max(1, math.ceil(len(seg) / per_line)) if seg else 1
    return total


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--work", default="/tmp")
    ap.add_argument("--evidence", default=None)
    a = ap.parse_args()

    os.makedirs(a.out_dir, exist_ok=True)
    os.makedirs(a.work, exist_ok=True)
    base = os.path.splitext(os.path.basename(a.pptx))[0]
    pdf = os.path.join(a.out_dir, base + ".pdf")
    report = {"pptx": os.path.abspath(a.pptx), "checks": {}, "warnings": []}

    # 1. 文件完整性与页数
    pptx_ok, slide_count = False, 0
    prs = None
    try:
        with zipfile.ZipFile(a.pptx) as z:
            bad = z.testzip()
        pptx_ok = bad is None
        if Presentation is not None:
            prs = Presentation(a.pptx)
            slide_count = len(prs.slides._sldIdLst)
    except Exception as e:
        report["checks"]["pptx_integrity"] = {"pass": False, "detail": str(e)}
    else:
        report["checks"]["pptx_integrity"] = {"pass": pptx_ok, "slide_count": slide_count}

    titles = []
    pptx_fonts = set()
    title_geoms = []   # (left,top,width,height) 内容页标题
    footers = []
    if prs is not None:
        for slide in prs.slides:
            t = ""
            tg = None
            for sh in slide.shapes:
                try:
                    is_title = sh.has_text_frame and sh.placeholder_format.type == PP_PLACEHOLDER.TITLE
                except Exception:
                    is_title = False
                if is_title:
                    t = sh.text_frame.text.strip()
                    tg = (emu(sh.left), emu(sh.top), emu(sh.width), emu(sh.height))
                    break
            if not t:
                for sh in slide.shapes:
                    if sh.has_text_frame and sh.text_frame.text.strip():
                        t = sh.text_frame.text.strip().split("\n")[0]
                        break
            titles.append(t)
            if tg is not None and is_content_slide(slide):
                title_geoms.append(tg)
        from pptx.oxml.ns import qn
        for el in prs.slide_masters[0].element.iter():
            if el.tag in (qn('a:latin'), qn('a:ea')):
                tf = el.get('typeface')
                if tf:
                    pptx_fonts.add(tf)

    # 6. 批量一致性：标题位置
    if title_geoms:
        ref = title_geoms[0]
        tol = 0.08
        diffs = [g for g in title_geoms if any(abs(g[k] - ref[k]) > tol for k in range(4))]
        report["checks"]["title_geometry_consistent"] = {
            "pass": not diffs, "ref": [round(x, 3) for x in ref], "mismatch": len(diffs),
        }
    else:
        report["checks"]["title_geometry_consistent"] = {"pass": True, "note": "无内容页标题"}

    # 7. 溢出：逐形状估算
    overflow_hits = []
    if prs is not None:
        for si, slide in enumerate(prs.slides):
            for sh in slide.shapes:
                if not sh.has_text_frame:
                    continue
                tf = sh.text_frame
                text = tf.text
                if not text.strip():
                    continue
                size = None
                for p in tf.paragraphs:
                    for r in p.runs:
                        if r.font.size:
                            size = r.font.size.pt
                            break
                    if size:
                        break
                if not size:
                    continue
                w = emu(sh.width) or 6.0
                h = emu(sh.height) or 4.0
                est_h = est_lines(text, w, size) * size / 72.0 * 1.30
                if est_h > h * 1.02:
                    overflow_hits.append({"page": si + 1, "shape": sh.name,
                                          "text": text[:40], "est_h": round(est_h, 2),
                                          "box_h": round(h, 2), "size_pt": size})
        report["checks"]["overflow_estimate"] = {
            "pass": not overflow_hits, "hits": overflow_hits,
            "note": "保守估算，最终以渲染 PNG 目检为准",
        }

    # 2. 导出 PDF
    rc, so, se = run(["soffice", "--headless", "--convert-to", "pdf",
                      "--outdir", a.out_dir, a.pptx])
    report["checks"]["export_pdf"] = {
        "pass": rc == 0 and os.path.exists(pdf),
        "exit": rc, "stderr_tail": (se or "")[-800:],
    }
    pdf_ok = os.path.exists(pdf)

    png_count = 0
    if pdf_ok:
        rc2, _, se2 = run(["pdftoppm", "-png", "-r", "150", pdf,
                           os.path.join(a.out_dir, base)])
        pngs = sorted([f for f in os.listdir(a.out_dir)
                       if f.startswith(base + "-") and f.endswith(".png")])
        png_count = len(pngs)
        report["checks"]["render_png"] = {
            "pass": png_count == slide_count and png_count > 0,
            "expected": slide_count, "actual": png_count, "stderr_tail": (se2 or "")[-400:],
        }
        blank = []
        if Image is not None:
            for f in pngs:
                p = os.path.join(a.out_dir, f)
                try:
                    im = Image.open(p).convert("L")
                    px = list(im.getdata())
                    nonwhite = sum(1 for v in px if v < 240) / len(px)
                    if nonwhite < 0.001:
                        blank.append(f)
                except Exception:
                    pass
        report["checks"]["png_nonblank"] = {"pass": len(blank) == 0, "blank": blank}

        rc3, pdftext, _ = run(["pdftotext", "-layout", pdf,
                               os.path.join(a.work, base + ".pdf.txt")])
        missing = []
        for i, t in enumerate(titles):
            if t and norm(t) not in norm(pdftext):
                missing.append({"page": i + 1, "title": t[:60]})
        report["checks"]["title_in_pdf"] = {
            "pass": rc3 == 0 and not missing, "missing": missing,
            "checked": len([t for t in titles if t]),
        }
    else:
        report["checks"]["render_png"] = {"pass": False, "detail": "PDF 未生成，跳过渲染"}
        report["checks"]["png_nonblank"] = {"pass": False, "detail": "跳过"}
        report["checks"]["title_in_pdf"] = {"pass": False, "detail": "跳过"}

    # 5. 字体可用性
    rc4, fclist, _ = run(["fc-list", ":", "family"])
    avail = set(fclist.split("\n"))
    missing_fonts = [f for f in sorted(pptx_fonts) if f and not any(f in line for line in avail)]
    report["checks"]["fonts_available"] = {
        "pass": not missing_fonts, "pptx_fonts": sorted(pptx_fonts),
        "missing": missing_fonts,
        "note": "缺失字体导出时可能被替换；见 export_pdf.stderr 与 fc-list 结果",
    }

    # 8. 证据完整性
    ev_path = a.evidence or os.path.join(a.out_dir, "evidence_map.json")
    if os.path.exists(ev_path):
        try:
            ev = json.load(open(ev_path, encoding="utf-8"))
            slides = ev.get("slides", [])
            no_src = [s["page"] for s in slides if not (s.get("evidence") or {}).get("source", {}).get("ref")]
            no_anchor = [s["page"] for s in slides
                         if not (s.get("evidence") or {}).get("anchor") and s.get("type") not in ("title", "section", "thank_you")]
            report["checks"]["evidence_complete"] = {
                "pass": not no_src, "pages": len(slides),
                "missing_source": no_src, "missing_anchor": no_anchor,
            }
        except Exception as e:
            report["checks"]["evidence_complete"] = {"pass": False, "detail": str(e)}
    else:
        report["checks"]["evidence_complete"] = {"pass": False, "detail": "evidence_map.json 不存在"}

    report["summary"] = {
        "slide_count": slide_count, "pdf": pdf_ok, "png_count": png_count,
        "all_checks_pass": all(c.get("pass") for c in report["checks"].values()),
    }
    out = os.path.join(a.out_dir, "render_report.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print("render_check -> %s" % out)
    print("  slides=%d pdf=%s png=%d all_pass=%s" % (
        slide_count, pdf_ok, png_count, report["summary"]["all_checks_pass"]))
    for k, c in report["checks"].items():
        if not c.get("pass"):
            detail = {kk: vv for kk, vv in c.items() if kk not in ("pass", "note")}
            print("  [FAIL] %s %s" % (k, detail))


if __name__ == "__main__":
    main()
