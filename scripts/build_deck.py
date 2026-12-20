#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
学术 PPT 模板适配层（build_deck.py）
====================================
两个子命令：

  python build_deck.py inspect --pptx <template|deck>.pptx --out <dir>/template.json
      剖析母版、版式、占位符、主题字体与主题色（模板剖析 / 旧稿内容提取共用）。

  python build_deck.py build --template <t>.pptx --plan <plan.json> \
       --out <deck.pptx> --evidence <evidence_map.json>
      按 plan.json 逐页构建，真实继承模板母版/版式/占位符，输出可编辑 pptx 与证据映射。

设计原则：模型负责“语义”（主线、主张、证据），本脚本负责“机械”且可复现的模板适配。
失败时应在 result.json 记录，不得静默产出错误产物。

依赖：python-pptx、Pillow、lxml（评测环境 scientific-python 预装）。
"""
import argparse
import json
import math
import os
import sys

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.enum.shapes import PP_PLACEHOLDER
    from pptx.oxml.ns import qn
except Exception as e:  # pragma: no cover
    sys.stderr.write("FATAL: python-pptx 不可用: %s\n" % e)
    sys.exit(2)

try:
    from PIL import Image
except Exception:  # pragma: no cover
    Image = None

# ----------------------------------------------------------------------------
# 常量：字号阶梯（可解释，任务书可覆盖）
# ----------------------------------------------------------------------------
TITLE_MAX = 28.0        # 页标题上限 (pt)
TITLE_LONG = 20.0       # 长标题下限
BODY_DEFAULT = 18.0     # 正文一级 (pt)
BODY_MIN = 14.0         # 正文硬下限，绝不突破
SUB_MIN = 12.0          # 二级要点硬下限
CAPTION = 11.0          # 图/表注记
SOURCE = 8.0            # 来源行硬下限
TITLE_SLIDE_MAIN = 36.0
TITLE_SLIDE_SUB = 16.0

LINE_HEIGHT = 1.30      # 行高系数（保守）

# 运行时上下文（build() 内设置）：plan 级字体回退 + 主题强调色
CUR_FONTS = {}      # {"latin": ..., "ea": ...}，缺省继承主题，不覆盖
CUR_ACCENT = None   # 主题 accent1 十六进制色，用于 "emphasize": true

# 页型 -> 版式名关键词（小写包含匹配，顺序即优先级）
LAYOUT_KEYS = [
    ("title",        ["title slide", "title", "cover", "封面", "标题幻灯片"]),
    ("section",      ["section header", "section", "divider", "章节", "节标题"]),
    ("picture_caption", ["picture with caption", "picture", "title and picture", "图片与标题", "图片"]),
    ("two_content",  ["two content", "comparison", "two", "对照", "双栏"]),
    ("blank",        ["blank", "空白", "仅空白"]),
    ("title_only",   ["title only", "仅标题"]),
    ("content",      ["title and content", "content", "title and text", "正文", "内容", "标题和内容"]),
]

PH_TYPE_NAMES = {
    PP_PLACEHOLDER.TITLE: "title", PP_PLACEHOLDER.BODY: "body",
    PP_PLACEHOLDER.SUBTITLE: "subtitle", PP_PLACEHOLDER.PICTURE: "picture",
    PP_PLACEHOLDER.FOOTER: "footer", PP_PLACEHOLDER.SLIDE_NUMBER: "slide_number",
    PP_PLACEHOLDER.DATE: "date", PP_PLACEHOLDER.CENTER_TITLE: "center_title",
    PP_PLACEHOLDER.OBJECT: "object", PP_PLACEHOLDER.CHART: "chart",
    PP_PLACEHOLDER.TABLE: "table",
}


def emu(v):
    """EMU -> 英寸（None 安全）。"""
    return (v / 914400.0) if isinstance(v, (int, float)) else None


def estimate_lines(text, width_in, size_pt):
    """保守估算文本折行数：中文按全角≈1em 计，混排加 5% 余量。"""
    if not text:
        return 0
    char_w = size_pt / 72.0
    per_line = max(1, int(width_in / char_w * 1.05))
    total = 0
    for seg in str(text).split("\n"):
        total += max(1, math.ceil(len(seg) / per_line)) if seg else 1
    return total


def est_height(text, width_in, size_pt):
    return estimate_lines(text, width_in, size_pt) * size_pt / 72.0 * LINE_HEIGHT


# ----------------------------------------------------------------------------
# 模板剖析
# ----------------------------------------------------------------------------
def _theme_of(master):
    """从 slide master 的关系中取主题 XML（best effort）。失败返回 None。"""
    try:
        for rel in master.part.rels.values():
            if "theme" in rel.reltype:
                blob = getattr(rel.target_part, "blob", None)
                if blob is None:
                    blob = getattr(rel.target_part, "_blob", None)
                return blob
    except Exception:
        return None
    return None


def _parse_theme(master):
    out = {"fonts": {}, "colors": {}}
    blob = _theme_of(master)
    if not blob:
        return out
    try:
        from lxml import etree
        el = etree.fromstring(blob)
        NS = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
        for tag, key in [("majorFont", "major"), ("minorFont", "minor")]:
            node = el.find(".//a:themeElements/a:fontScheme/a:%s" % tag, NS)
            if node is None:
                continue
            d = {}
            for sfx in ("latin", "ea", "cs"):
                s = node.find("a:%s" % sfx, NS)
                if s is not None and s.get("typeface"):
                    d[sfx] = s.get("typeface")
            out["fonts"][key] = d
        cs = el.find(".//a:themeElements/a:clrScheme", NS)
        if cs is not None:
            for name in ("dk1", "lt1", "dk2", "lt2",
                         "accent1", "accent2", "accent3",
                         "accent4", "accent5", "accent6", "hlink", "folHlink"):
                n = cs.find("a:%s" % name, NS)
                if n is None:
                    continue
                c = n.find("a:srgbClr", NS)
                if c is not None and c.get("val"):
                    out["colors"][name] = "#" + c.get("val")
    except Exception:
        pass
    return out


def inspect_pptx(path, out_path):
    prs = Presentation(path)
    report = {
        "source": os.path.abspath(path),
        "slide_width_in": emu(prs.slide_width),
        "slide_height_in": emu(prs.slide_height),
        "slide_size": "%s x %s in" % (emu(prs.slide_width), emu(prs.slide_height)),
        "masters": [],
    }
    for mi, master in enumerate(prs.slide_masters):
        m = {"index": mi, "layouts": [], "theme": _parse_theme(master)}
        for li, layout in enumerate(master.slide_layouts):
            phs = []
            for ph in layout.placeholders:
                phs.append({
                    "idx": ph.placeholder_format.idx,
                    "type": int(ph.placeholder_format.type),
                    "type_name": PH_TYPE_NAMES.get(ph.placeholder_format.type, "other"),
                    "name": ph.name,
                    "left_in": emu(ph.left), "top_in": emu(ph.top),
                    "width_in": emu(ph.width), "height_in": emu(ph.height),
                })
            m["layouts"].append({"index": li, "name": layout.name, "placeholders": phs})
        report["masters"].append(m)

    # 若是旧演示稿，额外导出每页内容供迁移
    report["slides"] = []
    try:
        for si, slide in enumerate(prs.slides):
            texts = []
            for sh in slide.shapes:
                if sh.has_text_frame and sh.text_frame.text.strip():
                    texts.append(sh.text_frame.text.strip())
            notes = ""
            try:
                if slide.has_notes_slide:
                    notes = slide.notes_slide.notes_text_frame.text.strip()
            except Exception:
                notes = ""
            report["slides"].append({
                "index": si, "texts": texts, "notes": notes,
                "layout_index": _layout_index_of(slide),
            })
    except Exception as e:
        report["slides_error"] = str(e)

    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print("inspect ok -> %s (masters=%d, layouts=%d, slides=%d)" % (
        out_path, len(report["masters"]),
        sum(len(m["layouts"]) for m in report["masters"]), len(report.get("slides", []))))


def _layout_index_of(slide):
    try:
        return slide.slide_layout.name
    except Exception:
        return None


# ----------------------------------------------------------------------------
# 版式匹配
# ----------------------------------------------------------------------------
def _match_layout(layout, kind):
    name = (layout.name or "").lower()
    keys = next((k for k in LAYOUT_KEYS if k[0] == kind), None)
    if not keys:
        return False
    return any(tok in name for tok in keys[1])


def build_layout_map(prs, slide_types):
    """为每种页型选一个版式 index。缺省回退到首个含标题占位符的版式。"""
    layouts = list(prs.slide_masters[0].slide_layouts)
    fallback = 0
    title_layout = 0
    for i, lo in enumerate(layouts):
        has_title = any(ph.placeholder_format.type == PP_PLACEHOLDER.TITLE
                        or ph.placeholder_format.idx == 0 for ph in lo.placeholders)
        if has_title and title_layout == 0:
            title_layout = i
    fallback = title_layout
    mapping = {}
    for t in slide_types:
        chosen = None
        for i, lo in enumerate(layouts):
            if _match_layout(lo, t):
                chosen = i
                break
        mapping[t] = chosen if chosen is not None else fallback
    return mapping, layouts


def _ph(shape):
    return shape.placeholder_format


def find_placeholder(slide, ptype=None, idx=None):
    for sh in slide.placeholders:
        if idx is not None and sh.placeholder_format.idx == idx:
            return sh
        if ptype is not None and sh.placeholder_format.type == ptype:
            return sh
    return None


# ----------------------------------------------------------------------------
# 内容写入
# ----------------------------------------------------------------------------
def _set_ea(run, typeface):
    """给 run 设置东亚字体（a:ea），处理中文字体回退。失败静默。"""
    try:
        rPr = run._r.get_or_add_rPr()
        ea = rPr.find(qn('a:ea'))
        if ea is None:
            ea = rPr.makeelement(qn('a:ea'), {})
            rPr.append(ea)
        ea.set('typeface', typeface)
    except Exception:
        pass


def _set_run(run, size, bold=False, color=None, name=None, ea=None):
    run.font.size = Pt(size)
    run.font.bold = bold
    if color:
        try:
            run.font.color.rgb = RGBColor.from_string(color.lstrip("#"))
        except Exception:
            pass
    latin = name or CUR_FONTS.get("latin")
    eaf = ea or CUR_FONTS.get("ea")
    if latin:  # 仅在需要显式字体回退时设置，缺省继承主题
        run.font.name = latin
    if eaf:
        _set_ea(run, eaf)


def write_title(slide, text, kind):
    ph = find_placeholder(slide, PP_PLACEHOLDER.TITLE) or find_placeholder(slide, idx=0)
    if ph is None:
        return None
    tf = ph.text_frame
    tf.word_wrap = True
    tf.clear()
    width_in = emu(ph.width) or 8.0
    height_in = emu(ph.height) or 1.2
    # 溢出降级：估算超出则按阶梯降字号，不破下限
    if kind == "title":
        size = TITLE_SLIDE_MAIN
        while size > TITLE_LONG and est_height(text, width_in, size) > height_in * 0.95:
            size -= 2.0
    else:
        size = TITLE_MAX
        while size > TITLE_LONG and est_height(text, width_in, size) > height_in * 0.95:
            size -= 1.0
    p = tf.paragraphs[0]
    p.text = text
    for run in p.runs:
        _set_run(run, size, bold=(kind != "title"))
    return ph


def write_body(slide, bullets, title_shape=None):
    ph = find_placeholder(slide, PP_PLACEHOLDER.BODY) or find_placeholder(slide, idx=1)
    if ph is None:
        return None, []
    tf = ph.text_frame
    tf.word_wrap = True
    tf.clear()
    width_in = emu(ph.width) or 6.0
    height_in = emu(ph.height) or 4.0

    size = BODY_DEFAULT
    # 溢出阶梯：降字号至硬下限
    for attempt in range(8):
        total_h = 0.0
        for b in bullets:
            lvl = b.get("level", 0)
            s = size - (2.0 if lvl >= 1 else 0.0)
            s = max(s, SUB_MIN if lvl >= 1 else BODY_MIN)
            total_h += est_height(b.get("text", ""), width_in, s)
        if total_h <= height_in * 0.98:
            break
        size -= 1.0
        if size < BODY_MIN:
            size = BODY_MIN
            break

    overflows = []
    first = True
    for b in bullets:
        lvl = b.get("level", 0)
        s = size - (2.0 if lvl >= 1 else 0.0)
        s = max(s, SUB_MIN if lvl >= 1 else BODY_MIN)
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.text = b.get("text", "")
        p.level = lvl
        color = b.get("color") or (CUR_ACCENT if b.get("emphasize") else None)
        for run in p.runs:
            _set_run(run, s, bold=bool(b.get("bold")),
                     color=color, name=b.get("font"), ea=b.get("font_ea"))
    return ph, overflows


def _img_size(src):
    """返回图片像素尺寸 (w, h)；失败返回 640x480。"""
    if Image is not None:
        try:
            with Image.open(src) as im:
                return im.size
        except Exception:
            pass
    return 640, 480


def _fit_into(iw, ih, cw, ch):
    """容器内等比缩放，返回 (w_in, h_in)，绝不拉伸。"""
    ratio = ih / iw if iw else 0.75
    w, h = cw, cw * ratio
    if h > ch:
        h, w = ch, ch / ratio
    return w, h


def _add_caption(slide, x, y, w, h, caption):
    cap = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = cap.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = caption
    p.alignment = PP_ALIGN.CENTER
    for run in p.runs:
        _set_run(run, CAPTION)


def _place_single_in_placeholder(slide, fig, picture_ph):
    """单图 + 图片占位符：用 insert_picture 真正填充占位符再等比缩放。"""
    src = fig.get("src")
    if not src or not os.path.exists(src):
        return [{"index": 0, "status": "missing", "src": src}]
    caption = fig.get("caption", "")
    try:
        bx, by, bw, bh = (emu(picture_ph.left), emu(picture_ph.top),
                          emu(picture_ph.width), emu(picture_ph.height))
        cap_h = 0.25 if caption else 0.0
        if hasattr(picture_ph, "insert_picture"):
            pic = picture_ph.insert_picture(src)
        else:
            pic = slide.shapes.add_picture(src, picture_ph.left, picture_ph.top)
        iw, ih = _img_size(src)
        cw, ch = bw, bh - cap_h
        w, h = _fit_into(iw, ih, cw, ch)
        pic.left = Inches(bx + (cw - w) / 2.0)
        pic.top = Inches(by + (ch - h) / 2.0)
        pic.width = Inches(w)
        pic.height = Inches(h)
        if caption:
            _add_caption(slide, bx, by + ch + 0.02, bw, cap_h, caption)
        return [{"index": 0, "status": "ok", "src": os.path.abspath(src),
                 "placed_w_in": round(w, 3), "placed_h_in": round(h, 3),
                 "aspect": round(ih / iw, 4) if iw else None, "caption": caption,
                 "mode": "placeholder"}]
    except Exception as e:
        return [{"index": 0, "status": "error", "src": src, "error": str(e)}]


def place_figures(slide, figures, box, picture_ph=None):
    """等比适配图片：不拉伸，容器内 fit；多图并排等高；支持逐图 box 覆盖。"""
    info = []
    if not figures:
        return info
    if picture_ph is not None and len(figures) == 1:
        return _place_single_in_placeholder(slide, figures[0], picture_ph)

    bx, by, bw, bh = box
    n = len(figures)
    gap = 0.2
    cell_w = (bw - gap * (n - 1)) / n
    cell_h = bh
    for i, fig in enumerate(figures):
        src = fig.get("src")
        if not src or not os.path.exists(src):
            info.append({"index": i, "status": "missing", "src": src})
            continue
        caption = fig.get("caption", "")
        cap_h = 0.25 if caption else 0.0
        fb = fig.get("box")
        if fb:
            cx, cy, cw, ch = (fb.get("left_in", bx), fb.get("top_in", by),
                              fb.get("width_in", cell_w), fb.get("height_in", cell_h))
        else:
            cx, cy, cw, ch = bx + i * (cell_w + gap), by, cell_w, cell_h
        ch -= cap_h
        try:
            iw, ih = _img_size(src)
            w, h = _fit_into(iw, ih, cw, ch)
            # 水平居中、顶部对齐（多图并排时等高对齐，caption 位置一致）
            pic = slide.shapes.add_picture(src, Inches(cx + (cw - w) / 2.0),
                                           Inches(cy),
                                           width=Inches(w), height=Inches(h))
            if caption:
                _add_caption(slide, cx, cy + ch + 0.02, cw, cap_h, caption)
            info.append({"index": i, "status": "ok", "src": os.path.abspath(src),
                         "placed_w_in": round(w, 3), "placed_h_in": round(h, 3),
                         "aspect": round(ih / iw, 4) if iw else None, "caption": caption,
                         "mode": "grid"})
        except Exception as e:
            info.append({"index": i, "status": "error", "src": src, "error": str(e)})
    return info


def _resolve_figure_box(slide, sw_in, sh_in, has_bullets):
    """默认图表容器：正文/内容占位符区域；无正文则标题下方区域。"""
    body = find_placeholder(slide, PP_PLACEHOLDER.BODY) or find_placeholder(slide, idx=1)
    if body is not None:
        return (emu(body.left), emu(body.top), emu(body.width), emu(body.height))
    title = find_placeholder(slide, PP_PLACEHOLDER.TITLE) or find_placeholder(slide, idx=0)
    top = (emu(title.top) + emu(title.height) + 0.15) if title is not None else 1.4
    return (0.6, top, sw_in - 1.2, max(1.0, sh_in - top - 0.6))


def add_footer(slide, footer_text, page_num, show, sw_in, sh_in):
    """内容页统一页脚 + 页码。优先占位符，否则按页面尺寸放固定文本框。"""
    if not show:
        return
    # 页脚文本（独立处理）
    if footer_text:
        fp = find_placeholder(slide, PP_PLACEHOLDER.FOOTER)
        if fp is not None:
            fp.text_frame.clear()
            fp.text_frame.paragraphs[0].text = footer_text
            for run in fp.text_frame.paragraphs[0].runs:
                _set_run(run, SOURCE)
        else:
            tb = slide.shapes.add_textbox(Inches(0.5), Inches(sh_in - 0.55),
                                          Inches(max(2.0, sw_in - 2.0)), Inches(0.35))
            tb.text_frame.paragraphs[0].text = footer_text
            for run in tb.text_frame.paragraphs[0].runs:
                _set_run(run, SOURCE)
    # 页码（独立处理）
    sp = find_placeholder(slide, PP_PLACEHOLDER.SLIDE_NUMBER)
    if sp is not None:
        sp.text_frame.clear()
        sp.text_frame.paragraphs[0].text = str(page_num)
        for run in sp.text_frame.paragraphs[0].runs:
            _set_run(run, SOURCE)
    else:
        tb2 = slide.shapes.add_textbox(Inches(sw_in - 1.0), Inches(sh_in - 0.55),
                                       Inches(0.6), Inches(0.35))
        tb2.text_frame.paragraphs[0].text = str(page_num)
        for run in tb2.text_frame.paragraphs[0].runs:
            _set_run(run, SOURCE)


# ----------------------------------------------------------------------------
# 构建主流程
# ----------------------------------------------------------------------------
def build(plan, template_path, out_pptx, out_evidence):
    global CUR_FONTS, CUR_ACCENT
    prs = Presentation(template_path)
    slides = plan.get("slides", [])
    slide_types = sorted({s.get("type", "content") for s in slides})
    layout_map, layouts = build_layout_map(prs, slide_types)
    footer_text = plan.get("footer", "")
    # 运行时上下文：plan 级字体回退（缺省继承主题） + 主题强调色
    CUR_FONTS = dict(plan.get("fonts", {}) or {})
    try:
        th = _parse_theme(prs.slide_masters[0])
        CUR_ACCENT = th.get("colors", {}).get("accent1")
    except Exception:
        CUR_ACCENT = None

    evidence = []
    change_log = []
    for i, spec in enumerate(slides):
        kind = spec.get("type", "content")
        li = layout_map.get(kind, 0)
        layout = layouts[li]
        slide = prs.slides.add_slide(layout)

        title_shape = write_title(slide, spec.get("title", ""), kind)
        bullets = spec.get("bullets", []) or []
        _body_ph, overflows = write_body(slide, bullets, title_shape)
        if bullets and _body_ph is None:
            change_log.append({"page": i + 1, "action": "bullets_dropped_no_body_placeholder",
                               "detail": "版式 %s 无正文占位符，%d 条要点被丢弃" % (layout.name, len(bullets))})

        figures = spec.get("figures", []) or []
        pic_ph = find_placeholder(slide, PP_PLACEHOLDER.PICTURE)
        sw_in = emu(prs.slide_width) or 13.333
        sh_in = emu(prs.slide_height) or 7.5
        fb = spec.get("figure_box")
        if fb:
            box = (fb.get("left_in", 0.6), fb.get("top_in", 1.4),
                   fb.get("width_in", sw_in - 1.2), fb.get("height_in", 4.0))
        else:
            box = _resolve_figure_box(slide, sw_in, sh_in, bool(bullets))
        if bullets and figures and not fb and pic_ph is None:
            change_log.append({"page": i + 1, "action": "figure_may_overlap_body",
                               "detail": "同页既有要点又有图且未指定 figure_box"})
        fig_info = place_figures(slide, figures, box, picture_ph=pic_ph)

        notes_text = spec.get("notes", "")
        ev = spec.get("evidence", {}) or {}
        anchor = ev.get("anchor", "")
        src_ref = (ev.get("source") or {}).get("ref", "")
        if notes_text and src_ref:
            notes_text = notes_text.rstrip() + "\n\n[证据] %s — %s" % (src_ref, anchor)
        try:
            slide.notes_slide.notes_text_frame.text = notes_text
        except Exception as e:
            change_log.append({"page": i + 1, "action": "notes_failed", "detail": str(e)})

        add_footer(slide, footer_text, i + 1, show=kind not in ("title", "section"),
                   sw_in=sw_in, sh_in=sh_in)

        evidence.append({
            "page": i + 1,
            "type": kind,
            "layout": {"index": li, "name": layout.name},
            "title": spec.get("title", ""),
            "claim": spec.get("claim", ""),
            "figures": fig_info,
            "evidence": ev,
        })
        if overflows:
            change_log.append({"page": i + 1, "action": "overflow", "detail": overflows})

    prs.save(out_pptx)
    with open(out_evidence, "w", encoding="utf-8") as f:
        json.dump({
            "case_id": plan.get("case_id"),
            "title": plan.get("title"),
            "footer": footer_text,
            "slide_size": "%s x %s in" % (emu(prs.slide_width), emu(prs.slide_height)),
            "fonts": dict(CUR_FONTS),
            "accent": CUR_ACCENT,
            "layout_map": {k: {"index": v, "name": layouts[v].name} for k, v in layout_map.items()},
            "slides": evidence,
            "change_log": change_log,
        }, f, ensure_ascii=False, indent=2)
    print("build ok -> %s (slides=%d)" % (out_pptx, len(slides)))
    for c in change_log:
        print("  [change] page %s: %s" % (c.get("page"), c.get("action")))


# ----------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="学术 PPT 模板适配层")
    sub = ap.add_subparsers(dest="cmd", required=True)

    p1 = sub.add_parser("inspect", help="剖析模板或旧稿")
    p1.add_argument("--pptx", required=True)
    p1.add_argument("--out", required=True)

    p2 = sub.add_parser("build", help="plan.json -> pptx + evidence")
    p2.add_argument("--template", required=True)
    p2.add_argument("--plan", required=True)
    p2.add_argument("--out", required=True)
    p2.add_argument("--evidence", required=True)

    a = ap.parse_args()
    if a.cmd == "inspect":
        inspect_pptx(a.pptx, a.out)
    elif a.cmd == "build":
        with open(a.plan, "r", encoding="utf-8") as f:
            plan = json.load(f)
        os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
        os.makedirs(os.path.dirname(os.path.abspath(a.evidence)), exist_ok=True)
        build(plan, a.template, a.out, a.evidence)


if __name__ == "__main__":
    main()
