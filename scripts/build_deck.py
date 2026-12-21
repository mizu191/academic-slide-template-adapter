#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
学术 PPT 模板适配层（build_deck.py）
====================================
三个子命令：

  python build_deck.py inspect --pptx <template|deck>.pptx --out <dir>/template.json
      剖析母版、版式、占位符、主题字体与主题色，并记录源文件 SHA-256。

  python build_deck.py extract --pptx <old.pptx> --out <old.json> --media-dir <dir>
      提取起始稿的逐页文字、备注、图片、表格与原生图表；媒体落盘后可由 plan.json 引用。

  python build_deck.py build --template <t>.pptx --plan <plan.json> \
       --out <deck.pptx> --evidence <evidence_map.json>
      按 plan.json 逐页构建，真实继承模板母版/版式/占位符，输出可编辑 pptx 与证据映射。

设计原则：模型负责“语义”（主线、主张、证据），本脚本负责“机械”且可复现的模板适配。
失败时应在 result.json 记录，不得静默产出错误产物。

依赖：python-pptx、Pillow、lxml（评测环境 scientific-python 预装）。
"""
import argparse
import hashlib
import json
import math
import os
import sys
import unicodedata

try:
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    from pptx.enum.shapes import PP_PLACEHOLDER
    from pptx.chart.data import CategoryChartData
    from pptx.enum.chart import XL_CHART_TYPE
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
FOOTER_SIZE = 10.0      # 新增页脚/页码字号（保留模板占位符样式）
TITLE_SLIDE_MAIN = 36.0
TITLE_SLIDE_SUB = 16.0

LINE_HEIGHT = 1.30      # 行高系数（保守）
BODY_FRACTION_WITH_FIGURES = 0.42  # 图文同页时正文占内容区高度比例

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


def file_sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def text_width_em(text):
    """估算文本宽度（em）：CJK 全角约 1，西文约 0.52，避免英文被过度缩字。"""
    width = 0.0
    for ch in str(text):
        if ch == "\t":
            width += 2.0
        elif ch.isspace():
            width += 0.28
        elif unicodedata.east_asian_width(ch) in ("W", "F"):
            width += 1.0
        elif ch.isupper():
            width += 0.60
        elif ch.isdigit():
            width += 0.56
        else:
            width += 0.50
    return width


def estimate_lines(text, width_in, size_pt):
    """按混排宽度与可用版心保守估算折行数。"""
    if not text or not width_in or not size_pt:
        return 0
    capacity = max(1.0, width_in * 72.0 / size_pt)
    total = 0
    for seg in str(text).split("\n"):
        total += max(1, int(math.ceil(text_width_em(seg) / capacity))) if seg else 1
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
        "source_sha256": file_sha256(path),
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


def _data_hash(value):
    payload = json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def extract_chart(shape):
    """提取可编辑 category chart 的真实系列；不凭图片猜数。"""
    try:
        chart = shape.chart
        categories = [str(c.label) for c in chart.plots[0].categories]
        series = []
        for ser in chart.series:
            values = [None if v is None else float(v) for v in ser.values]
            series.append({"name": str(ser.name), "values": values})
        spec = {"status": "ok", "type": int(chart.chart_type),
                "type_name": str(chart.chart_type), "categories": categories,
                "series": series, "legend": bool(chart.has_legend)}
        if chart.has_title:
            spec["title"] = chart.chart_title.text_frame.text
        if len(chart.plots) > 1:
            spec["warning"] = "multi_plot_chart_requires_manual_review"
        spec["data_sha256"] = _data_hash({"categories": categories, "series": series})
        return spec
    except Exception as exc:
        return {"status": "unsupported", "error": str(exc),
                "note": "该图表需回查内嵌工作簿或原始数据，不得凭图猜数"}


def starting_text(report):
    """把起始稿提取结果写成按页分隔的纯文本，供锚点与数字核验。"""
    chunks = []
    for slide in report.get("slides", []):
        lines = ["Slide %s" % slide.get("page")]
        lines.extend(t.get("text", "") for t in slide.get("texts", []))
        for table in slide.get("tables", []):
            lines.extend(" | ".join(str(cell) for cell in row) for row in table.get("rows", []))
        for chart in slide.get("charts", []):
            if chart.get("status") == "ok":
                lines.append("Chart: " + " | ".join(str(c) for c in chart.get("categories", [])))
                for series in chart.get("series", []):
                    lines.append("%s | %s" % (series.get("name"), " | ".join(
                        "" if v is None else str(v) for v in series.get("values", []))))
        if slide.get("notes"):
            lines.append(slide["notes"])
        chunks.append("\n".join(lines))
    return "\f".join(chunks)


def extract_deck(path, out_path, media_dir, text_out=None):
    """提取起始稿的文字、备注、图片、表格和原生图表；不修改原稿。"""
    prs = Presentation(path)
    os.makedirs(media_dir, exist_ok=True)
    report = {"source": os.path.abspath(path), "source_sha256": file_sha256(path),
              "slide_size": "%s x %s in" % (emu(prs.slide_width), emu(prs.slide_height)),
              "slides": [], "warnings": []}
    for si, slide in enumerate(prs.slides, 1):
        item = {"page": si, "layout": _layout_index_of(slide), "texts": [],
                "pictures": [], "tables": [], "charts": [], "notes": ""}
        for sj, sh in enumerate(slide.shapes, 1):
            if sh.has_text_frame and sh.text_frame.text.strip():
                item["texts"].append({"shape": sh.name, "text": sh.text_frame.text.strip(),
                                      "left_in": emu(sh.left), "top_in": emu(sh.top),
                                      "width_in": emu(sh.width), "height_in": emu(sh.height)})
            if getattr(sh, "has_table", False):
                item["tables"].append({"shape": sh.name,
                                       "rows": [[cell.text for cell in row.cells]
                                                for row in sh.table.rows]})
            if getattr(sh, "has_chart", False):
                chart_rec = extract_chart(sh)
                chart_rec["shape"] = sh.name
                chart_rec["box"] = {"left_in": emu(sh.left), "top_in": emu(sh.top),
                                    "width_in": emu(sh.width), "height_in": emu(sh.height)}
                item["charts"].append(chart_rec)
            if sh.shape_type == 13:  # PICTURE
                rec = {"shape": sh.name, "left_in": emu(sh.left), "top_in": emu(sh.top),
                       "width_in": emu(sh.width), "height_in": emu(sh.height)}
                try:
                    img = sh.image
                    fn = "slide-%03d-shape-%03d.%s" % (si, sj, img.ext or "png")
                    dest = os.path.join(media_dir, fn)
                    with open(dest, "wb") as f:
                        f.write(img.blob)
                    rec.update({"src": os.path.abspath(dest), "pixel_size": list(img.size),
                                "sha256": file_sha256(dest), "status": "ok"})
                except Exception as e:
                    rec.update({"status": "error", "error": str(e)})
                item["pictures"].append(rec)
        try:
            if slide.has_notes_slide:
                item["notes"] = slide.notes_slide.notes_text_frame.text.strip()
        except Exception as e:
            report["warnings"].append({"page": si, "warning": "notes_read_failed", "detail": str(e)})
        report["slides"].append(item)
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    if text_out:
        with open(text_out, "w", encoding="utf-8") as f:
            f.write(starting_text(report))
    print("extract ok -> %s (slides=%d, media=%s%s)" % (
        out_path, len(report["slides"]), media_dir, ", text=%s" % text_out if text_out else ""))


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
    """为每种页型选一个版式 index；通用内容页优先回退到标题+正文版式。"""
    layouts = list(prs.slide_masters[0].slide_layouts)
    content_fallback = None
    title_fallback = None
    for i, lo in enumerate(layouts):
        types = {ph.placeholder_format.type for ph in lo.placeholders}
        if content_fallback is None and PP_PLACEHOLDER.TITLE in types \
                and types & {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT}:
            content_fallback = i
        if title_fallback is None and PP_PLACEHOLDER.CENTER_TITLE in types:
            title_fallback = i
    if content_fallback is None:
        # 无标题+正文版式时，退到普通 TITLE 版式，最后才使用封面。
        for i, lo in enumerate(layouts):
            if any(ph.placeholder_format.type == PP_PLACEHOLDER.TITLE for ph in lo.placeholders):
                content_fallback = i
                break
    if content_fallback is None:
        content_fallback = title_fallback if title_fallback is not None else 0
    mapping = {}
    for t in slide_types:
        chosen = None
        for i, lo in enumerate(layouts):
            if _match_layout(lo, t):
                chosen = i
                break
        mapping[t] = chosen if chosen is not None else content_fallback
    return mapping, layouts


def select_layout_index(spec, kind, layout_map, layouts):
    """优先使用 plan 的 layout_hint（精确名优先，其次大小写无关包含）。"""
    hint = str(spec.get("layout_hint") or "").strip()
    if hint:
        for i, layout in enumerate(layouts):
            if (layout.name or "").strip().lower() == hint.lower():
                return i, "hint_exact"
        for i, layout in enumerate(layouts):
            if hint.lower() in (layout.name or "").lower():
                return i, "hint_partial"
    return layout_map.get(kind, 0), "type_fallback" if hint else "type"


def _ph(shape):
    return shape.placeholder_format


def find_placeholder(slide, ptype=None, idx=None):
    for sh in slide.placeholders:
        if idx is not None and sh.placeholder_format.idx == idx:
            return sh
        if ptype is not None and sh.placeholder_format.type == ptype:
            return sh
    return None


def find_body_placeholder(slide):
    return (find_placeholder(slide, PP_PLACEHOLDER.BODY)
            or find_placeholder(slide, PP_PLACEHOLDER.OBJECT)
            or find_placeholder(slide, idx=1))


def find_secondary_content_box(slide, body_ph):
    """双栏版式使用正文的另一个内容占位符，避免图表与正文重叠。"""
    for sh in slide.placeholders:
        if body_ph is not None and sh == body_ph:
            continue
        try:
            if sh.placeholder_format.type in (PP_PLACEHOLDER.OBJECT, PP_PLACEHOLDER.PICTURE,
                                              PP_PLACEHOLDER.CHART, PP_PLACEHOLDER.TABLE):
                return (emu(sh.left), emu(sh.top), emu(sh.width), emu(sh.height))
        except Exception:
            continue
    return None


# ----------------------------------------------------------------------------
# 内容写入
# ----------------------------------------------------------------------------
def _set_run(run, size, bold=False, color=None, name=None):
    run.font.size = Pt(size)
    run.font.bold = bold
    if color:
        try:
            run.font.color.rgb = RGBColor.from_string(color.lstrip("#"))
        except Exception:
            pass
    if name:  # 仅在需要显式回退字体时设置
        run.font.name = name


def write_title(slide, text, kind, title_ph=None, sw_in=10.0):
    ph = title_ph or find_placeholder(slide, PP_PLACEHOLDER.TITLE) or find_placeholder(slide, idx=0)
    if ph is None:
        # 缺失占位符时的显式替代形状；调用方会记录 change_log。
        ph = slide.shapes.add_textbox(Inches(0.5), Inches(0.3),
                                      Inches(max(1.0, sw_in - 1.0)), Inches(0.9))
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


def _bullet_level(bullet):
    try:
        return max(0, int(bullet.get("level", 0) or 0))
    except (TypeError, ValueError):
        return 0


def write_body(slide, bullets, title_shape=None, body_ph=None):
    ph = body_ph or find_body_placeholder(slide)
    if ph is None:
        return None, []
    bullets = [{"level": 0, "text": b} if isinstance(b, str) else b for b in bullets]
    bullets = [b for b in bullets if isinstance(b, dict)]
    tf = ph.text_frame
    tf.word_wrap = True
    tf.clear()
    width_in = emu(ph.width) or 6.0
    height_in = emu(ph.height) or 4.0

    size = BODY_DEFAULT
    total_h = 0.0
    # 溢出阶梯：降字号至硬下限；仍溢出则如实返回，交给模型精简或拆页。
    for attempt in range(8):
        total_h = 0.0
        for b in bullets:
            lvl = _bullet_level(b)
            s = size - (2.0 if lvl >= 1 else 0.0)
            s = max(s, SUB_MIN if lvl >= 1 else BODY_MIN)
            total_h += est_height(b.get("text", ""), width_in, s) + 0.06
        if total_h <= height_in * 0.98:
            break
        size -= 1.0
        if size < BODY_MIN:
            size = BODY_MIN
            break

    overflows = []
    if bullets and total_h > height_in * 0.98:
        overflows.append({"estimated_height_in": round(total_h, 3),
                          "available_height_in": round(height_in, 3),
                          "font_size_pt": size, "action": "精简要点或拆页后重建"})

    first = True
    for b in bullets:
        lvl = max(0, int(b.get("level", 0) or 0))
        s = size - (2.0 if lvl >= 1 else 0.0)
        s = max(s, SUB_MIN if lvl >= 1 else BODY_MIN)
        p = tf.paragraphs[0] if first else tf.add_paragraph()
        first = False
        p.text = str(b.get("text", ""))
        p.level = min(lvl, 4)
        for run in p.runs:
            _set_run(run, s, bold=bool(b.get("bold")),
                     color=b.get("color"), name=b.get("font"))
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
    cw, ch = max(0.1, cw), max(0.1, ch)
    ratio = ih / iw if iw else 0.75
    ratio = ratio if ratio > 0 else 0.75
    w, h = cw, cw * ratio
    if h > ch:
        h, w = ch, ch / ratio
    return w, h


def _add_caption(slide, x, y, w, h, caption):
    cap = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    cap.name = "Visual Caption"
    tf = cap.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = caption
    p.alignment = PP_ALIGN.CENTER
    for run in p.runs:
        _set_run(run, CAPTION)


def _picture_evidence(index, src, pic, iw, ih, w, h, caption, mode):
    rec = {"index": index, "status": "ok", "src": os.path.abspath(src),
           "source_sha256": file_sha256(src), "pixel_size": [iw, ih],
           "placed_w_in": round(w, 3), "placed_h_in": round(h, 3),
           "aspect": round(ih / iw, 4) if iw else None, "caption": caption,
           "mode": mode}
    try:
        rec["embedded_sha256"] = hashlib.sha256(pic.image.blob).hexdigest()
        rec["effective_dpi_x"] = round(iw / w, 1) if w else None
    except Exception as exc:
        rec["hash_warning"] = str(exc)
    return rec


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
        # insert_picture 可能为填满占位符而裁切；重置裁切后再等比适配完整图像。
        for attr in ("crop_left", "crop_right", "crop_top", "crop_bottom"):
            try:
                setattr(pic, attr, 0.0)
            except Exception:
                pass
        iw, ih = _img_size(src)
        cw, ch = bw, bh - cap_h
        w, h = _fit_into(iw, ih, cw, ch)
        pic.left = Inches(bx + (cw - w) / 2.0)
        pic.top = Inches(by + (ch - h) / 2.0)
        pic.width = Inches(w)
        pic.height = Inches(h)
        if caption:
            _add_caption(slide, bx, by + ch + 0.02, bw, cap_h, caption)
        return [_picture_evidence(0, src, pic, iw, ih, w, h, caption, "placeholder")]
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
    figures = [{"src": f} if isinstance(f, str) else f for f in figures]
    figures = [f for f in figures if isinstance(f, dict)]
    n = len(figures)
    if n == 0:
        return info
    gap = 0.2
    cols = n if n <= 3 else 2
    rows = int(math.ceil(n / float(cols)))
    cell_w = max(0.2, (bw - gap * (cols - 1)) / cols)
    cell_h = max(0.2, (bh - gap * (rows - 1)) / rows)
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
            row, col = divmod(i, cols)
            cx, cy, cw, ch = bx + col * (cell_w + gap), by + row * (cell_h + gap), cell_w, cell_h
        ch = max(0.1, ch - cap_h)
        try:
            iw, ih = _img_size(src)
            w, h = _fit_into(iw, ih, cw, ch)
            # 每个网格内水平居中、顶部对齐；4 图以上自动使用两列多行。
            pic = slide.shapes.add_picture(src, Inches(cx + (cw - w) / 2.0),
                                           Inches(cy),
                                           width=Inches(w), height=Inches(h))
            if caption:
                _add_caption(slide, cx, cy + ch + 0.02, cw, cap_h, caption)
            info.append(_picture_evidence(i, src, pic, iw, ih, w, h, caption, "grid"))
        except Exception as e:
            info.append({"index": i, "status": "error", "src": src, "error": str(e)})
    return info


def _resolve_figure_box(slide, sw_in, sh_in, has_bullets):
    """默认图表容器：正文/内容占位符区域；无正文则标题下方区域。"""
    body = find_body_placeholder(slide)
    if body is not None:
        return (emu(body.left), emu(body.top), emu(body.width), emu(body.height))
    title = find_placeholder(slide, PP_PLACEHOLDER.TITLE) or find_placeholder(slide, idx=0)
    top = (emu(title.top) + emu(title.height) + 0.15) if title is not None else 1.4
    return (0.6, top, sw_in - 1.2, max(1.0, sh_in - top - 0.6))


def prepare_content_regions(slide, body_ph, has_bullets, has_visuals, explicit_box,
                            sw_in, sh_in):
    """返回 (body_ph, visual_box, actions)。同页图文自动分区，禁止默认重叠。"""
    actions = []
    if body_ph is None and has_bullets:
        title = find_placeholder(slide, PP_PLACEHOLDER.TITLE) or find_placeholder(slide, idx=0)
        top = (emu(title.top) + emu(title.height) + 0.15) if title is not None else 1.4
        body_ph = slide.shapes.add_textbox(Inches(0.6), Inches(top),
                                           Inches(sw_in - 1.2), Inches(max(1.0, sh_in - top - 0.7)))
        actions.append("body_placeholder_substituted")
    if explicit_box:
        box = (explicit_box.get("left_in", 0.6), explicit_box.get("top_in", 1.4),
               explicit_box.get("width_in", sw_in - 1.2), explicit_box.get("height_in", 4.0))
        return body_ph, box, actions
    if has_visuals and body_ph is not None:
        secondary = find_secondary_content_box(slide, body_ph) if has_bullets else None
        if secondary is not None:
            return body_ph, secondary, actions
        bx, by, bw, bh = (emu(body_ph.left), emu(body_ph.top),
                          emu(body_ph.width), emu(body_ph.height))
        if has_bullets:
            body_h = max(0.7, bh * BODY_FRACTION_WITH_FIGURES)
            body_ph.height = Inches(body_h)
            box = (bx, by + body_h + 0.18, bw, max(0.5, bh - body_h - 0.18))
            actions.append("split_body_visual_regions")
            return body_ph, box, actions
        return body_ph, (bx, by, bw, bh), actions
    return body_ph, _resolve_figure_box(slide, sw_in, sh_in, has_bullets), actions


def add_table(slide, spec, box, table_ph=None):
    """把 plan.table 建成真实可编辑表格；可用时填充原生表格占位符。"""
    if not isinstance(spec, dict):
        return {"status": "error", "error": "table 必须是对象"}
    columns = [str(x) for x in (spec.get("columns") or [])]
    raw_rows = spec.get("rows") or []
    if any(not isinstance(row, list) for row in raw_rows):
        return {"status": "error", "error": "table.rows 的每一行都必须是数组"}
    rows = [["" if v is None else str(v) for v in row] for row in raw_rows]
    ncols = max([len(columns)] + [len(r) for r in rows] + [0])
    if ncols <= 0 or (not columns and not rows):
        return {"status": "error", "error": "表格缺少 columns/rows"}
    columns = (columns + [""] * ncols)[:ncols]
    rows = [(r + [""] * ncols)[:ncols] for r in rows]
    bx, by, bw, bh = box
    caption = str(spec.get("caption") or "")
    cap_h = 0.25 if caption else 0.0
    th = max(0.5, bh - cap_h)
    try:
        if table_ph is not None and hasattr(table_ph, "insert_table"):
            shape = table_ph.insert_table(len(rows) + 1, ncols)
            shape.left, shape.top = Inches(bx), Inches(by)
            shape.width, shape.height = Inches(bw), Inches(th)
        else:
            shape = slide.shapes.add_table(len(rows) + 1, ncols, Inches(bx), Inches(by),
                                           Inches(bw), Inches(th))
        table = shape.table
        size = float(spec.get("font_size_pt") or 12.0)
        size = max(10.0, min(16.0, size))
        for ri, values in enumerate([columns] + rows):
            for ci, value in enumerate(values):
                cell = table.cell(ri, ci)
                cell.text = value
                for p in cell.text_frame.paragraphs:
                    for run in p.runs:
                        _set_run(run, size, bold=(ri == 0))
        if caption:
            _add_caption(slide, bx, by + th + 0.02, bw, cap_h, caption)
        info = {"status": "ok", "rows": len(rows), "columns": ncols,
                "font_size_pt": size, "caption": caption, "editable": True,
                "data_sha256": _data_hash({"columns": columns, "rows": rows}),
                "mode": "placeholder" if table_ph is not None else "shape"}
        row_height = th / float(len(rows) + 1)
        if row_height < 0.28:
            info["warning"] = "dense_table"
            info["row_height_in"] = round(row_height, 3)
        return info
    except Exception as e:
        return {"status": "error", "error": str(e)}


def add_chart(slide, spec, box, chart_ph=None):
    """按真实 categories/series 重建原生可编辑图表，支持原生图表占位符。"""
    if not isinstance(spec, dict):
        return {"status": "error", "error": "chart 必须是对象"}
    categories = [str(x) for x in (spec.get("categories") or [])]
    series = spec.get("series") or []
    if not categories or not series:
        return {"status": "error", "error": "chart 缺少 categories/series"}
    clean_series = []
    for ser in series:
        if not isinstance(ser, dict) or not isinstance(ser.get("values"), list):
            return {"status": "error", "error": "chart.series 每项必须含 values 数组"}
        values = ser.get("values")
        if len(values) != len(categories):
            return {"status": "error", "error": "图表系列长度必须等于 categories 数量",
                    "series": ser.get("name")}
        clean_series.append({"name": str(ser.get("name") or "Series"),
                             "values": [None if v is None else float(v) for v in values]})
    try:
        raw_type = spec.get("type", spec.get("type_name", "COLUMN_CLUSTERED"))
        if isinstance(raw_type, str) and not raw_type.isdigit():
            raw_type = raw_type.split()[0].upper()
            chart_type = XL_CHART_TYPE[raw_type]
        else:
            chart_type = XL_CHART_TYPE(int(raw_type))
        data = CategoryChartData()
        data.categories = categories
        for ser in clean_series:
            data.add_series(ser["name"], ser["values"])
        bx, by, bw, bh = box
        caption = str(spec.get("caption") or "")
        cap_h = 0.25 if caption else 0.0
        ch = max(0.5, bh - cap_h)
        if chart_ph is not None and hasattr(chart_ph, "insert_chart"):
            shape = chart_ph.insert_chart(chart_type, data)
            shape.left, shape.top = Inches(bx), Inches(by)
            shape.width, shape.height = Inches(bw), Inches(ch)
        else:
            shape = slide.shapes.add_chart(chart_type, Inches(bx), Inches(by),
                                           Inches(bw), Inches(ch), data)
        chart = shape.chart
        title = str(spec.get("title") or "")
        chart.has_title = bool(title)
        if title:
            chart.chart_title.text_frame.text = title
        chart.has_legend = bool(spec.get("legend", len(clean_series) > 1))
        for axis_name, spec_key in (("category_axis", "x_axis_title"),
                                    ("value_axis", "y_axis_title")):
            axis_title = str(spec.get(spec_key) or "")
            if axis_title:
                try:
                    axis = getattr(chart, axis_name)
                    axis.has_title = True
                    axis.axis_title.text_frame.text = axis_title
                except Exception:
                    pass
        if caption:
            _add_caption(slide, bx, by + ch + 0.02, bw, cap_h, caption)
        return {"status": "ok", "editable": True, "type": int(chart_type),
                "categories_count": len(categories), "series_count": len(clean_series),
                "data_sha256": _data_hash({"categories": categories, "series": clean_series}),
                "mode": "placeholder" if chart_ph is not None else "shape"}
    except Exception as exc:
        return {"status": "error", "error": str(exc)}


def allocate_visual_boxes(box, has_figures, has_table, has_chart):
    """把图组、表格、原生图表分配到不重叠的列。"""
    groups = [name for name, enabled in (("figures", has_figures),
                                         ("table", has_table), ("chart", has_chart)) if enabled]
    if not groups:
        return {}
    bx, by, bw, bh = box
    gap = 0.2
    width = max(0.2, (bw - gap * (len(groups) - 1)) / len(groups))
    return {name: (bx + i * (width + gap), by, width, bh)
            for i, name in enumerate(groups)}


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
        else:
            tb = slide.shapes.add_textbox(Inches(0.5), Inches(sh_in - 0.55),
                                          Inches(max(2.0, sw_in - 2.0)), Inches(0.35))
            tb.name = "Footer Text"
            tb.text_frame.paragraphs[0].text = footer_text
            for run in tb.text_frame.paragraphs[0].runs:
                _set_run(run, FOOTER_SIZE)
    # 页码（独立处理）
    sp = find_placeholder(slide, PP_PLACEHOLDER.SLIDE_NUMBER)
    if sp is not None:
        sp.text_frame.clear()
        sp.text_frame.paragraphs[0].text = str(page_num)
    else:
        tb2 = slide.shapes.add_textbox(Inches(sw_in - 1.0), Inches(sh_in - 0.55),
                                       Inches(0.6), Inches(0.35))
        tb2.name = "Page Number"
        tb2.text_frame.paragraphs[0].text = str(page_num)
        for run in tb2.text_frame.paragraphs[0].runs:
            _set_run(run, FOOTER_SIZE)


# ----------------------------------------------------------------------------
# 构建主流程
# ----------------------------------------------------------------------------
def build(plan, template_path, out_pptx, out_evidence):
    prs = Presentation(template_path)
    slides = plan.get("slides", [])
    if not isinstance(slides, list):
        raise ValueError("plan.slides 必须是数组")
    expected = plan.get("slide_count")
    if isinstance(expected, int) and expected != len(slides):
        raise ValueError("plan.slide_count=%s，但 slides 实际为 %d 页" % (expected, len(slides)))
    slide_types = sorted({s.get("type", "content") for s in slides})
    layout_map, layouts = build_layout_map(prs, slide_types)
    if not layouts:
        raise ValueError("目标模板不含可用版式")
    footer_text = plan.get("footer", "")
    sw_in = emu(prs.slide_width) or 13.333
    sh_in = emu(prs.slide_height) or 7.5

    evidence = []
    change_log = []
    for i, spec in enumerate(slides):
        if not isinstance(spec, dict):
            raise ValueError("第 %d 页 plan 项必须是对象" % (i + 1))
        kind = spec.get("type", "content")
        li, selection = select_layout_index(spec, kind, layout_map, layouts)
        layout = layouts[li]
        if selection == "type_fallback":
            change_log.append({"page": i + 1, "action": "layout_hint_not_matched",
                               "detail": str(spec.get("layout_hint"))})
        slide = prs.slides.add_slide(layout)

        title_ph = find_placeholder(slide, PP_PLACEHOLDER.TITLE) or find_placeholder(slide, idx=0)
        if title_ph is None:
            change_log.append({"page": i + 1, "action": "title_placeholder_substituted",
                               "detail": "版式无标题占位符，已用显式替代形状"})
        write_title(slide, str(spec.get("title", "")), kind, title_ph=title_ph, sw_in=sw_in)

        bullets = spec.get("bullets", []) or []
        figures = spec.get("figures", []) or []
        if isinstance(bullets, (str, dict)):
            bullets = [bullets]
        if isinstance(figures, (str, dict)):
            figures = [figures]
        if not isinstance(bullets, list) or not isinstance(figures, list):
            raise ValueError("第 %d 页 bullets/figures 必须是数组或单个对象" % (i + 1))
        table_spec = spec.get("table")
        chart_spec = spec.get("chart")
        has_table = table_spec is not None
        has_chart = chart_spec is not None
        body_ph = find_body_placeholder(slide)
        explicit_box = spec.get("figure_box") or spec.get("visual_box")
        body_ph, visual_box, actions = prepare_content_regions(
            slide, body_ph, bool(bullets), bool(figures or has_table or has_chart),
            explicit_box, sw_in, sh_in)
        for action in actions:
            change_log.append({"page": i + 1, "action": action})
        _body_ph, overflows = write_body(slide, bullets, body_ph=body_ph)

        visual_boxes = allocate_visual_boxes(visual_box, bool(figures), has_table, has_chart)
        if set(visual_boxes) == {"figures", "table"}:
            # 图 + 表：沿用已验证的上下分区，避免窄列压缩坐标轴与表格。
            bx, by, bw, bh = visual_box
            th = max(0.6, bh * 0.48)
            visual_boxes = {"table": (bx, by, bw, th),
                            "figures": (bx, by + th + 0.15, bw, max(0.5, bh - th - 0.15))}
            change_log.append({"page": i + 1, "action": "split_table_figure_regions"})
        elif len(visual_boxes) > 1:
            change_log.append({"page": i + 1, "action": "split_visual_groups",
                               "groups": list(visual_boxes.keys())})
        single_visual = len(visual_boxes) == 1 and not explicit_box
        pic_ph = find_placeholder(slide, PP_PLACEHOLDER.PICTURE) if single_visual and figures else None
        table_ph = find_placeholder(slide, PP_PLACEHOLDER.TABLE) if single_visual and has_table else None
        chart_ph = find_placeholder(slide, PP_PLACEHOLDER.CHART) if single_visual and has_chart else None
        figure_box = visual_boxes.get("figures", visual_box)
        table_box = visual_boxes.get("table", visual_box)
        chart_box = visual_boxes.get("chart", visual_box)
        if isinstance(table_spec, dict) and table_spec.get("box"):
            b = table_spec["box"]
            table_box = (b.get("left_in", table_box[0]), b.get("top_in", table_box[1]),
                         b.get("width_in", table_box[2]), b.get("height_in", table_box[3]))
        if isinstance(chart_spec, dict) and chart_spec.get("box"):
            b = chart_spec["box"]
            chart_box = (b.get("left_in", chart_box[0]), b.get("top_in", chart_box[1]),
                         b.get("width_in", chart_box[2]), b.get("height_in", chart_box[3]))
        fig_info = place_figures(slide, figures, figure_box, picture_ph=pic_ph)
        table_info = add_table(slide, table_spec, table_box, table_ph=table_ph) if has_table else None
        chart_info = add_chart(slide, chart_spec, chart_box, chart_ph=chart_ph) if has_chart else None

        notes_text = str(spec.get("notes", "") or "")
        raw_evidence = spec.get("evidence_items", spec.get("evidence", [])) or []
        if isinstance(raw_evidence, dict):
            evidence_items = [raw_evidence]
        elif isinstance(raw_evidence, list):
            evidence_items = [e for e in raw_evidence if isinstance(e, dict)]
        else:
            evidence_items = []
        for ev_item in evidence_items:
            anchor = ev_item.get("anchor", "")
            source_obj = ev_item.get("source") or {}
            src_ref = source_obj.get("ref", "") if isinstance(source_obj, dict) else str(source_obj)
            if src_ref:
                notes_text = notes_text.rstrip() + "\n\n[证据] %s — %s" % (src_ref, anchor)
        try:
            slide.notes_slide.notes_text_frame.text = notes_text.strip()
        except Exception as e:
            change_log.append({"page": i + 1, "action": "notes_failed", "detail": str(e)})

        add_footer(slide, footer_text, i + 1, show=kind not in ("title", "section"),
                   sw_in=sw_in, sh_in=sh_in)

        evidence.append({
            "page": i + 1,
            "type": kind,
            "layout": {"index": li, "name": layout.name, "selection": selection},
            "title": spec.get("title", ""),
            "claim": spec.get("claim", ""),
            "figures": fig_info,
            "table": table_info,
            "chart": chart_info,
            "evidence": evidence_items[0] if len(evidence_items) == 1 else {},
            "evidence_items": evidence_items,
        })
        if overflows:
            change_log.append({"page": i + 1, "action": "residual_overflow", "detail": overflows})
        if bullets and _body_ph is None:
            change_log.append({"page": i + 1, "action": "bullets_not_written",
                               "detail": "正文区域创建失败，必须回修"})
        if table_info and table_info.get("status") != "ok":
            change_log.append({"page": i + 1, "action": "table_failed", "detail": table_info})
        elif table_info and table_info.get("warning"):
            change_log.append({"page": i + 1, "action": table_info["warning"], "detail": table_info})
        if chart_info and chart_info.get("status") != "ok":
            change_log.append({"page": i + 1, "action": "chart_failed", "detail": chart_info})

    prs.save(out_pptx)
    with open(out_evidence, "w", encoding="utf-8") as f:
        json.dump({
            "case_id": plan.get("case_id"),
            "title": plan.get("title"),
            "footer": footer_text,
            "template": os.path.abspath(template_path),
            "template_sha256": file_sha256(template_path),
            "slide_size": "%s x %s in" % (sw_in, sh_in),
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

    p3 = sub.add_parser("extract", help="提取起始稿文字/图片/表格/备注")
    p3.add_argument("--pptx", required=True)
    p3.add_argument("--out", required=True)
    p3.add_argument("--media-dir", required=True)
    p3.add_argument("--text-out", help="可选：写出按页分隔的纯文本，供锚点核验")

    a = ap.parse_args()
    if a.cmd == "inspect":
        inspect_pptx(a.pptx, a.out)
    elif a.cmd == "extract":
        extract_deck(a.pptx, a.out, a.media_dir, a.text_out)
    elif a.cmd == "build":
        with open(a.plan, "r", encoding="utf-8") as f:
            plan = json.load(f)
        os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
        os.makedirs(os.path.dirname(os.path.abspath(a.evidence)), exist_ok=True)
        build(plan, a.template, a.out, a.evidence)


if __name__ == "__main__":
    main()
