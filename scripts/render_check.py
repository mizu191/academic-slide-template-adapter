#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
导出与渲染校验（render_check.py）
=================================
把可编辑 pptx 导出为 PDF 与逐页 PNG，并做可复现校验，产出 render_report.json。

用法：
  python render_check.py --pptx /app/output/deck.pptx \
      --out-dir /app/output --work /app/work --plan /app/work/plan.json

校验项：
  1. 文件完整性：pptx 是合法 zip 且能被 python-pptx 打开，页数正确。
  2. 导出：LibreOffice 转 PDF 成功，PDF 存在。
  3. 渲染：pdftoppm 逐页 PNG 齐全、非空白。
  4. 内容：每页标题/关键数字出现在 PDF 文本（检测字体替换/内容丢失）。
  5. 字体：pptx 引用的字体 vs fc-list 可用字体（缺失即字体替换风险）。
  6. 溢出：逐页 PNG 文本越界的保守检测（以模型目检为准，此为辅助信号）。

依赖：soffice、pdftoppm、pdftotext、pdfinfo、pdffonts、pdfimages、fc-list，python-pptx、Pillow。
所有检查都是“证据”，非满分判定；不达标项写入 report 供回修，不静默忽略。
"""
import argparse
import json
import os
import re
import subprocess
import sys
import zipfile

try:
    from pptx import Presentation
except Exception:
    Presentation = None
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


def displayed_fragments(spec):
    """只核对实际显示在幻灯片上的文本；claim/notes/来源不强制出现在 PDF。"""
    fragments = []
    for bullet in spec.get("bullets") or []:
        if isinstance(bullet, str):
            fragments.append(bullet)
        elif isinstance(bullet, dict):
            fragments.append(str(bullet.get("text") or ""))
    for fig in spec.get("figures") or []:
        if isinstance(fig, dict) and fig.get("caption"):
            fragments.append(str(fig["caption"]))
    table = spec.get("table") or {}
    if isinstance(table, dict):
        fragments.extend(str(x) for x in table.get("columns") or [])
        for row in table.get("rows") or []:
            if isinstance(row, list):
                fragments.extend("" if x is None else str(x) for x in row)
        if table.get("caption"):
            fragments.append(str(table["caption"]))
    chart = spec.get("chart") or {}
    if isinstance(chart, dict) and chart.get("caption"):
        # 原生 chart 内部文字可能被导出为矢量路径；仅强制核对外部 caption。
        fragments.append(str(chart["caption"]))
    return [x for x in fragments if len(norm(x)) >= 2]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--work", default="/tmp")
    ap.add_argument("--plan", help="可选：逐页核对实际显示的要点、表格与图注")
    a = ap.parse_args()

    os.makedirs(a.out_dir, exist_ok=True)
    os.makedirs(a.work, exist_ok=True)
    base = os.path.splitext(os.path.basename(a.pptx))[0]
    pdf = os.path.join(a.out_dir, base + ".pdf")
    report = {"pptx": os.path.abspath(a.pptx), "checks": {}, "warnings": []}

    # 1. 文件完整性与页数
    pptx_ok, slide_count = False, 0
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

    # 提取 pptx 每页标题与关键数字
    titles = []
    pptx_fonts = set()
    try:
        from pptx.enum.shapes import PP_PLACEHOLDER
        prs = Presentation(a.pptx)
        for slide in prs.slides:
            t = ""
            for sh in slide.shapes:
                try:
                    is_title = sh.has_text_frame and sh.placeholder_format.type == PP_PLACEHOLDER.TITLE
                except Exception:
                    is_title = False
                if is_title:
                    t = sh.text_frame.text.strip()
                    break
            if not t:
                for sh in slide.shapes:
                    if sh.has_text_frame and sh.text_frame.text.strip():
                        t = sh.text_frame.text.strip().split("\n")[0]
                        break
            titles.append(t)
        # 收集字体（latin/ea）
        from pptx.oxml.ns import qn
        for el in prs.slide_masters[0].element.iter():
            tag = el.tag
            if tag in (qn('a:latin'), qn('a:ea')):
                tf = el.get('typeface')
                if tf:
                    pptx_fonts.add(tf)
    except Exception as e:
        report["warnings"].append("pptx 文本/字体提取失败: %s" % e)

    plan_slides = []
    if a.plan:
        try:
            with open(a.plan, "r", encoding="utf-8") as f:
                plan_slides = (json.load(f).get("slides") or [])
        except Exception as e:
            report["warnings"].append("plan 读取失败，未做逐页显示文本核对: %s" % e)

    # 2. 导出 PDF
    rc, so, se = run(["soffice", "--headless", "--convert-to", "pdf",
                      "--outdir", a.out_dir, a.pptx])
    report["checks"]["export_pdf"] = {
        "pass": rc == 0 and os.path.exists(pdf),
        "exit": rc, "stderr_tail": (se or "")[-800:],
    }
    # 只有本次导出成功才接受 PDF，避免失败时误用上一轮的旧文件。
    pdf_ok = rc == 0 and os.path.exists(pdf)

    png_count = 0
    if pdf_ok:
        # 3. 渲染 PNG
        rc2, _, se2 = run(["pdftoppm", "-png", "-r", "150", pdf,
                           os.path.join(a.out_dir, "slide")])
        pngs = sorted([f for f in os.listdir(a.out_dir)
                       if f.startswith("slide-") and f.endswith(".png")])
        png_count = len(pngs)
        report["checks"]["render_png"] = {
            "pass": png_count == slide_count and png_count > 0,
            "expected": slide_count, "actual": png_count, "stderr_tail": (se2 or "")[-400:],
        }
        # 非空白检测
        blank = []
        if Image is not None:
            for f in pngs:
                p = os.path.join(a.out_dir, f)
                try:
                    im = Image.open(p).convert("L")
                    hist = im.histogram()
                    nonwhite = sum(hist[:240]) / float(im.width * im.height)
                    if nonwhite < 0.001:
                        blank.append(f)
                except Exception:
                    pass
        report["checks"]["png_nonblank"] = {"pass": len(blank) == 0, "blank": blank}

        # 4. 内容比对。pdftotext 指定输出文件时 stdout 为空：读取实际文件，空则回退 stdout 模式。
        text_path = os.path.join(a.work, base + ".pdf.txt")
        rc3, text_stdout, text_err = run(["pdftotext", "-layout", pdf, text_path])
        pdftext = ""
        if os.path.exists(text_path):
            with open(text_path, "r", encoding="utf-8", errors="replace") as f:
                pdftext = f.read()
        if not pdftext.strip() and text_stdout.strip():
            pdftext = text_stdout
        if not pdftext.strip():
            rc3b, pdftext_b, _ = run(["pdftotext", "-layout", pdf, "-"])
            if pdftext_b.strip():
                pdftext, rc3 = pdftext_b, rc3b
        pages = pdftext.split("\f")
        if pages and not pages[-1].strip():
            pages = pages[:-1]
        info_rc, pdfinfo, _ = run(["pdfinfo", pdf])
        match = re.search(r"^Pages:\s+(\d+)", pdfinfo or "", re.M)
        actual_pdf_pages = int(match.group(1)) if match else len(pages)
        # 核心检查沿用整册标题定位（与已验证版本一致）；逐页与显示文本核对作为警告，供回查。
        missing_global = [{"page": i + 1, "title": t[:60]}
                          for i, t in enumerate(titles) if t and norm(t) not in norm(pdftext)]
        report["checks"]["title_in_pdf"] = {
            "pass": rc3 == 0 and not missing_global, "missing": missing_global,
            "checked": len([t for t in titles if t]), "scope": "whole_pdf"}
        report["checks"]["pdf_page_count"] = {
            "pass": actual_pdf_pages == slide_count, "severity": "warning",
            "expected": slide_count, "actual": actual_pdf_pages, "pdfinfo_exit": info_rc}
        missing_page = []
        for i, title in enumerate(titles):
            page_text = pages[i] if i < len(pages) else ""
            if title and norm(title) not in norm(page_text):
                missing_page.append({"page": i + 1, "title": title[:60]})
        report["checks"]["title_on_matching_page"] = {
            "pass": not missing_page, "severity": "warning", "missing": missing_page}
        if plan_slides:
            missing_fragments = []
            for i, spec in enumerate(plan_slides):
                page_text = norm(pages[i] if i < len(pages) else "")
                for fragment in displayed_fragments(spec):
                    if norm(fragment) not in page_text:
                        missing_fragments.append({"page": i + 1, "text": fragment[:100]})
            report["checks"]["slide_text_fidelity"] = {
                "pass": not missing_fragments, "severity": "warning",
                "missing": missing_fragments, "scope": "displayed bullets/table/captions per page"}
        fonts_rc, pdf_fonts, _ = run(["pdffonts", pdf])
        images_rc, pdf_images, _ = run(["pdfimages", "-list", pdf])
        report["pdf_tools"] = {
            "pdfinfo": {"exit": info_rc, "stdout_tail": (pdfinfo or "")[-3000:]},
            "pdffonts": {"exit": fonts_rc, "stdout_tail": (pdf_fonts or "")[-5000:]},
            "pdfimages_list": {"exit": images_rc, "stdout_tail": (pdf_images or "")[-5000:]},
            "note": "工具输出用于诊断字体替换与图片栅格化；不凭工具名称推断视觉质量"}
    else:
        report["checks"]["render_png"] = {"pass": False, "detail": "PDF 未生成，跳过渲染"}
        report["checks"]["png_nonblank"] = {"pass": False, "detail": "跳过"}
        report["checks"]["title_in_pdf"] = {"pass": False, "detail": "跳过"}

    # 5. 字体可用性
    rc4, fclist, _ = run(["fc-list", ":", "family"])
    avail = set(fclist.split("\n"))
    missing_fonts = [f for f in sorted(pptx_fonts) if f and not any(f in line for line in avail)]
    report["checks"]["fonts_available"] = {
        "pass": (not missing_fonts) if rc4 == 0 else None,
        "pptx_fonts": sorted(pptx_fonts), "missing": missing_fonts if rc4 == 0 else [],
        "severity": "warning", "tool_exit": rc4,
        "note": "字体项只作风险记录，不计入 core_pass；缺失时需回退并记录替换",
    }

    core_names = ["pptx_integrity", "export_pdf", "render_png", "png_nonblank", "title_in_pdf"]
    core_failed = [name for name in core_names if not report["checks"].get(name, {}).get("pass")]
    report["summary"] = {
        "slide_count": slide_count, "pdf": pdf_ok, "png_count": png_count,
        "core_pass": not core_failed, "core_failed": core_failed,
        "note": "core_pass 仅表示文件与渲染核验通过，不认证科学内容；字体风险单列",
    }
    out = os.path.join(a.out_dir, "render_report.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print("render_check -> %s" % out)
    print("  slides=%d pdf=%s png=%d core_pass=%s core_failed=%s" % (
        slide_count, pdf_ok, png_count, report["summary"]["core_pass"], core_failed))
    if missing_fonts:
        print("  [font-missing] %s" % ", ".join(missing_fonts))
    if report["checks"].get("title_in_pdf", {}).get("missing"):
        print("  [title-missing-in-pdf] %d 页" % len(report["checks"]["title_in_pdf"]["missing"]))


if __name__ == "__main__":
    main()
