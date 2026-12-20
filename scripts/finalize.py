#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
结果汇总（finalize.py）
======================
把各阶段产物汇总为 result.json，覆盖 case.json 的 output_contract 全部字段 + case_id，
并补充标准字段（状态、产物路径、页计划、证据映射、模板使用、渲染、变更记录、来源、不确定性）。

用法：
  python finalize.py --case /input/case.json --out-dir /app/output \
      --work /app/work [--plan /app/work/plan.json] [--template /app/work/template.json]

原则：诚实记录，不编造。无法判定的字段填 null 并写入 uncertainty。
"""
import argparse
import json
import os
import re


def load(path):
    if path and os.path.exists(path):
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return None
    return None


def find_files(out_dir, prefix, ext):
    out = []
    if not os.path.isdir(out_dir):
        return out
    for f in sorted(os.listdir(out_dir)):
        if f.startswith(prefix) and f.endswith(ext):
            out.append(os.path.join(out_dir, f))
    return out


def guess_value(field_name, ctx):
    """根据字段名做最佳猜测，猜不到返回 None。"""
    n = (field_name or "").lower()
    if re.search(r"pptx|presentation|deck|slides?$", n) and "count" not in n and "num" not in n:
        return ctx["artifacts"].get("pptx")
    if "pdf" in n:
        return ctx["artifacts"].get("pdf")
    if re.search(r"png|preview|image|render", n):
        return ctx["artifacts"].get("previews")
    if "evidence" in n:
        return ctx["evidence_map"]
    if re.search(r"slide.?count|page.?count|num.?slide|num.?page", n):
        return ctx["slide_count"]
    if re.search(r"page.?plan|outline|structure", n):
        return ctx["page_plan"]
    if "status" in n:
        return ctx["status"]
    if re.search(r"template|layout", n):
        return ctx["template_usage"]
    if re.search(r"render|export", n):
        return ctx["rendering"]
    if re.search(r"change.?log|log", n):
        return ctx["change_log"]
    if re.search(r"source|input", n):
        return ctx["sources"]
    return None


def extract_contract(case):
    """从 case.json 提取 output_contract 字段名（dict/list 两种形式）。"""
    if not isinstance(case, dict):
        return []
    for key in ("output_contract", "outputs_contract", "contract", "output_fields",
                "expected_outputs", "result_schema"):
        v = case.get(key)
        if isinstance(v, dict):
            return list(v.keys())
        if isinstance(v, list):
            return [x if isinstance(x, str) else (x.get("name") if isinstance(x, dict) else None) for x in v]
    return []


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--case", required=True)
    ap.add_argument("--out-dir", required=True)
    ap.add_argument("--work", default="/tmp")
    ap.add_argument("--plan", default=None)
    ap.add_argument("--template", default=None)
    a = ap.parse_args()

    case = load(a.case) or {}
    case_id = case.get("case_id") or case.get("id") or os.path.basename(a.case)
    plan = load(a.plan) or {}
    template = load(a.template) or {}
    evidence = load(os.path.join(a.out_dir, "evidence_map.json")) or {}
    rendering = load(os.path.join(a.out_dir, "render_report.json")) or {}

    # 自动识别产物
    artifacts = {}
    pptx = os.path.join(a.out_dir, "deck.pptx")
    pdf = os.path.join(a.out_dir, "deck.pdf")
    artifacts["pptx"] = pptx if os.path.exists(pptx) else None
    artifacts["pdf"] = pdf if os.path.exists(pdf) else None
    previews = [f for f in find_files(a.out_dir, "deck-", ".png") if "slide" not in os.path.basename(f)]
    if not previews:
        previews = [f for f in find_files(a.out_dir, "", ".png") if "slide" in os.path.basename(f) or "deck" in os.path.basename(f)]
    artifacts["previews"] = previews or None
    artifacts["evidence"] = os.path.join(a.out_dir, "evidence_map.json")
    artifacts["render_report"] = os.path.join(a.out_dir, "render_report.json")

    slides = evidence.get("slides", []) or []
    slide_count = len(slides) or rendering.get("summary", {}).get("slide_count")

    # 状态判定
    render_ok = rendering.get("summary", {}).get("all_checks_pass")
    ev_ok = bool(slides) and (not rendering.get("checks", {}).get("evidence_complete")
                              or rendering["checks"]["evidence_complete"].get("pass"))
    if not artifacts["pptx"] or not os.path.exists(artifacts["pptx"]):
        status = "failed"
    elif render_ok is False or not ev_ok:
        status = "partial"
    else:
        status = "success"

    ctx = {
        "case_id": case_id, "status": status, "artifacts": artifacts,
        "slide_count": slide_count,
        "page_plan": plan.get("slides") or slides,
        "evidence_map": slides,
        "template_usage": {
            "slide_size": evidence.get("slide_size"),
            "fonts": evidence.get("fonts"),
            "accent": evidence.get("accent"),
            "layout_map": evidence.get("layout_map"),
            "template_report": template,
        },
        "rendering": rendering.get("summary") or rendering,
        "change_log": evidence.get("change_log", []),
        "sources": case.get("inputs") or case.get("input_files") or case.get("files") or case.get("resources"),
        "uncertainty": {},
    }

    # 聚合不确定性
    unc = []
    for s in slides:
        u = (s.get("evidence") or {}).get("uncertainty")
        if u:
            unc.append({"page": s.get("page"), "uncertainty": u})
    if unc:
        ctx["uncertainty"]["pages"] = unc
    if rendering.get("checks"):
        fails = [k for k, c in rendering["checks"].items() if not c.get("pass")]
        if fails:
            ctx["uncertainty"]["render_check_failed"] = fails

    result = {
        "case_id": case_id,
        "status": status,
        "artifacts": artifacts,
        "slide_count": slide_count,
        "page_plan": ctx["page_plan"],
        "evidence_map": slides,
        "template_usage": ctx["template_usage"],
        "rendering": ctx["rendering"],
        "change_log": ctx["change_log"],
        "sources": ctx["sources"],
        "uncertainty": ctx["uncertainty"],
    }

    # 覆盖 output_contract 全部字段（猜不到填 null，不遗漏）
    for field in extract_contract(case):
        if field and field not in result:
            result[field] = guess_value(field, ctx)

    out = os.path.join(a.out_dir, "result.json")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(result, f, ensure_ascii=False, indent=2)
    print("finalize -> %s" % out)
    print("  case_id=%s status=%s slide_count=%s pptx=%s" % (
        case_id, status, slide_count, bool(artifacts["pptx"])))


if __name__ == "__main__":
    main()
