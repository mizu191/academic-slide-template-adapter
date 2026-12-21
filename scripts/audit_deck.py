#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""结构与证据审计（audit_deck.py）。

用法：
  python audit_deck.py --pptx deck.pptx --plan plan.json \
    --evidence evidence_map.json --case /input/case.json \
    --result /app/output/result.json --source-text /app/work/paper.txt \
    --out /app/output/audit_report.json

核心检查与警告分开报告；本脚本不猜测 output_contract 的值，也不自动改写运行状态。
"""
import argparse
import hashlib
import json
import os
import re
import unicodedata
import zipfile

try:
    from pptx import Presentation
    from pptx.enum.shapes import PP_PLACEHOLDER
except Exception as e:
    raise SystemExit("FATAL: python-pptx 不可用: %s" % e)


def load_json(path, required=False):
    if not path:
        return None
    if not os.path.exists(path):
        if required:
            raise FileNotFoundError(path)
        return None
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def norm(value):
    text = unicodedata.normalize("NFKC", str(value or "")).lower()
    return re.sub(r"\s+", "", text)


def emu(value):
    return value / 914400.0 if isinstance(value, (int, float)) else None


def ph_type(shape):
    try:
        return shape.placeholder_format.type
    except Exception:
        return None


def contract_fields(case):
    if not isinstance(case, dict):
        return []
    contract = case.get("output_contract") or case.get("outputs_contract") or {}
    if isinstance(contract, dict) and "fields" in contract:
        contract = contract["fields"]
    if isinstance(contract, dict) and isinstance(contract.get("properties"), dict):
        required = contract.get("required")
        return list(required) if isinstance(required, list) else list(contract["properties"].keys())
    if isinstance(contract, dict):
        return list(contract.keys())
    if isinstance(contract, list):
        return [x if isinstance(x, str) else x.get("name") for x in contract
                if isinstance(x, (str, dict))]
    return []


def slide_constraint(plan, case):
    raw = None
    for obj in (plan or {}, (plan or {}).get("constraints") or {},
                case or {}, (case or {}).get("constraints") or {}):
        for key in ("slide_count", "slides", "page_count"):
            if key in obj and not isinstance(obj[key], list):
                raw = obj[key]
                break
            if key == "slide_count" and key in obj:
                raw = obj[key]
                break
        if raw is not None:
            break
    if raw is None:
        return None
    if isinstance(raw, int):
        return {"min": raw, "max": raw, "raw": raw}
    if isinstance(raw, str) and raw.strip().isdigit():
        value = int(raw.strip())
        return {"min": value, "max": value, "raw": raw}
    if isinstance(raw, (list, tuple)) and len(raw) == 2:
        return {"min": int(raw[0]), "max": int(raw[1]), "raw": raw}
    if isinstance(raw, dict):
        exact = raw.get("exact", raw.get("count"))
        if exact is not None:
            return {"min": int(exact), "max": int(exact), "raw": raw}
        lo = raw.get("min", raw.get("minimum"))
        hi = raw.get("max", raw.get("maximum"))
        return {"min": int(lo) if lo is not None else None,
                "max": int(hi) if hi is not None else None, "raw": raw}
    return {"raw": raw, "unparsed": True}


def page_evidence_items(item):
    raw = item.get("evidence_items")
    if raw is None:
        raw = item.get("evidence") or []
    if isinstance(raw, dict):
        return [raw]
    return [e for e in raw if isinstance(e, dict)] if isinstance(raw, list) else []


def data_hash(value):
    payload = json.dumps(value, ensure_ascii=False, sort_keys=True, separators=(",", ":"))
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def numeric_claims(slide):
    """提取计划中的关键数字，跳过路径、版式、层级和样式参数。"""
    found = []
    skip = {"src", "box", "evidence", "evidence_items", "layout_hint", "notes",
            "type", "type_name", "status", "mode", "level", "font_size_pt", "left_in", "top_in",
            "width_in", "height_in", "slide_count"}
    pattern = re.compile(r"(?<![A-Za-z])[-+]?\d+(?:\.\d+)?(?:[eE][-+]?\d+)?\s*%?")

    def walk(value, key=""):
        if key in skip:
            return
        if isinstance(value, dict):
            for k, v in value.items():
                walk(v, k)
        elif isinstance(value, list):
            for v in value:
                walk(v, key)
        elif isinstance(value, (int, float)) and key == "values":
            text = str(value)
            found.append({"token": text, "context": text})
        elif isinstance(value, str):
            for match in pattern.finditer(value):
                token = match.group(0).strip()
                digits = re.sub(r"\D", "", token)
                if not any(c in token for c in ".%eE") and len(digits) < 2:
                    continue
                found.append({"token": token,
                              "context": value[max(0, match.start() - 30):match.end() + 30]})
    walk(slide)
    return found


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--pptx", required=True)
    ap.add_argument("--plan", required=True)
    ap.add_argument("--evidence", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--case")
    ap.add_argument("--result")
    ap.add_argument("--source-text", action="append", default=[])
    args = ap.parse_args()

    plan = load_json(args.plan, required=True)
    evidence = load_json(args.evidence, required=True)
    case = load_json(args.case)
    result = load_json(args.result)
    checks = {}

    def record(name, passed, severity="core", **detail):
        checks[name] = dict({"pass": passed, "severity": severity}, **detail)

    # 文件与页数
    try:
        with zipfile.ZipFile(args.pptx) as z:
            bad = z.testzip()
        prs = Presentation(args.pptx)
        slides = list(prs.slides)
        record("pptx_readable", bad is None, slide_count=len(slides), corrupt_member=bad)
    except Exception as e:
        record("pptx_readable", False, detail=str(e))
        write_and_exit(args.out, checks)
        return

    planned = plan.get("slides") or []
    record("plan_page_count", len(slides) == len(planned), expected=len(planned), actual=len(slides))
    constraint = slide_constraint(plan, case)
    if constraint and not constraint.get("unparsed"):
        lo, hi = constraint.get("min"), constraint.get("max")
        ok = ((lo is None or len(slides) >= lo) and (hi is None or len(slides) <= hi))
        record("slide_count_constraint", ok, constraint=constraint, actual=len(slides))
    elif constraint:
        record("slide_count_constraint", None, "warning", detail="无法解析约束", raw=constraint.get("raw"))

    # 模板真实继承：重新打开目标模板，比较每页实际版式名。
    template_path = evidence.get("template")
    ev_slides = evidence.get("slides") or []
    if template_path and os.path.exists(template_path):
        try:
            target = Presentation(template_path)
            target_layouts = {lo.name for m in target.slide_masters for lo in m.slide_layouts}
            actual = [s.slide_layout.name for s in slides]
            outside = [{"page": i + 1, "layout": name} for i, name in enumerate(actual)
                       if name not in target_layouts]
            mismatch = []
            for i, name in enumerate(actual):
                if i < len(ev_slides) and ev_slides[i].get("layout", {}).get("name") != name:
                    mismatch.append(i + 1)
            record("template_layout_inheritance", not outside and not mismatch,
                   target_layout_count=len(target_layouts), outside_target=outside,
                   evidence_mismatch_pages=mismatch)
            wrong_page_layouts = []
            for i, slide in enumerate(slides):
                kind = ev_slides[i].get("type") if i < len(ev_slides) else "content"
                lname = (slide.slide_layout.name or "").strip().lower()
                if kind not in ("title",) and lname in ("title slide", "cover", "标题幻灯片"):
                    wrong_page_layouts.append({"page": i + 1, "type": kind,
                                               "layout": slide.slide_layout.name})
            record("page_type_layout_sanity", not wrong_page_layouts,
                   violations=wrong_page_layouts)
            expected_hash = evidence.get("template_sha256")
            if expected_hash:
                record("template_version_match", sha256(template_path) == expected_hash,
                       expected=expected_hash, actual=sha256(template_path))
        except Exception as e:
            record("template_layout_inheritance", False, detail=str(e))
    else:
        record("template_layout_inheritance", False,
               detail="evidence_map.json 缺少可访问的 template 路径")

    # 字号、边界与备注
    small_runs, outside_shapes, empty_notes, notes_without_evidence = [], [], [], []
    sw, sh = emu(prs.slide_width), emu(prs.slide_height)
    for si, slide in enumerate(slides, 1):
        note_text = ""
        try:
            note_text = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        except Exception:
            pass
        kind = ev_slides[si - 1].get("type") if si <= len(ev_slides) else "content"
        if kind not in ("title", "section", "thank_you") and not note_text:
            empty_notes.append(si)
        if kind not in ("title", "section", "thank_you") and "[证据]" not in note_text:
            notes_without_evidence.append(si)
        for shape in slide.shapes:
            left, top = emu(shape.left), emu(shape.top)
            width, height = emu(shape.width), emu(shape.height)
            if None not in (left, top, width, height):
                if left < -0.02 or top < -0.02 or left + width > sw + 0.02 or top + height > sh + 0.02:
                    outside_shapes.append({"page": si, "shape": shape.name})
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    for cell in row.cells:
                        for para in cell.text_frame.paragraphs:
                            for run in para.runs:
                                if run.font.size and run.text.strip() and run.font.size.pt < 10.0:
                                    small_runs.append({"page": si, "shape": shape.name,
                                                       "text": run.text[:40], "size_pt": run.font.size.pt,
                                                       "floor": 10.0})
            if not shape.has_text_frame:
                continue
            pht = ph_type(shape)
            is_title = pht in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)
            is_footer = pht in (PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER,
                                PP_PLACEHOLDER.DATE) or shape.name in ("Footer Text", "Page Number")
            is_caption = shape.name == "Visual Caption"
            for para in shape.text_frame.paragraphs:
                for run in para.runs:
                    if not run.font.size or not run.text.strip():
                        continue
                    size = run.font.size.pt
                    floor = 8.0
                    if is_caption:
                        floor = 10.0
                    elif not is_title and not is_footer:
                        floor = 14.0
                    if size + 1e-6 < floor:
                        small_runs.append({"page": si, "shape": shape.name,
                                           "text": run.text[:40], "size_pt": size, "floor": floor})
    record("font_floors", not small_runs, violations=small_runs)
    record("shapes_within_slide", not outside_shapes, violations=outside_shapes)
    record("speaker_notes_present", not empty_notes, "warning", pages=empty_notes)
    record("notes_include_evidence", not notes_without_evidence, "warning",
           pages=notes_without_evidence)

    # 图片与可编辑视觉对象状态
    missing_figures, failed_tables, failed_charts = [], [], []
    for item in ev_slides:
        for fig in item.get("figures") or []:
            if fig.get("status") != "ok":
                missing_figures.append({"page": item.get("page"), "figure": fig})
        table = item.get("table")
        if table and table.get("status") != "ok":
            failed_tables.append({"page": item.get("page"), "table": table})
        chart = item.get("chart")
        if chart and chart.get("status") != "ok":
            failed_charts.append({"page": item.get("page"), "chart": chart})
    record("figure_assets", not missing_figures, failures=missing_figures)
    record("editable_tables", not failed_tables, failures=failed_tables)
    record("editable_charts", not failed_charts, "warning", failures=failed_charts)

    # 独立核对成品图片比例与证据记录，并检查图片是否被裁切。
    aspect_issues, image_hash_issues = [], []
    for si, slide in enumerate(slides):
        expected = [f for f in (ev_slides[si].get("figures") or []) if f.get("status") == "ok"] \
            if si < len(ev_slides) else []
        pictures = [sh for sh in slide.shapes if sh.shape_type == 13 or hasattr(sh, "image")]
        if len(pictures) != len(expected):
            aspect_issues.append({"page": si + 1, "issue": "picture_evidence_count_mismatch",
                                  "actual": len(pictures), "expected": len(expected)})
        for pic, fig in zip(pictures, expected):
            actual_ratio = pic.height / pic.width if pic.width else None
            expected_ratio = fig.get("aspect")
            if actual_ratio is not None and expected_ratio and abs(actual_ratio - expected_ratio) > 0.01:
                aspect_issues.append({"page": si + 1, "issue": "aspect_ratio_changed",
                                      "actual": round(actual_ratio, 4), "expected": expected_ratio})
            crops = [getattr(pic, attr, 0.0) for attr in ("crop_left", "crop_right", "crop_top", "crop_bottom")]
            if any(abs(v) > 1e-6 for v in crops):
                aspect_issues.append({"page": si + 1, "issue": "picture_cropped", "crop": crops})
            try:
                embedded_hash = hashlib.sha256(pic.image.blob).hexdigest()
                if fig.get("embedded_sha256") and embedded_hash != fig.get("embedded_sha256"):
                    image_hash_issues.append({"page": si + 1, "issue": "embedded_image_changed"})
                if fig.get("source_sha256") and embedded_hash != fig.get("source_sha256"):
                    image_hash_issues.append({"page": si + 1, "issue": "source_embedded_hash_mismatch"})
                src = fig.get("src")
                if src and os.path.exists(src) and fig.get("source_sha256") and sha256(src) != fig.get("source_sha256"):
                    image_hash_issues.append({"page": si + 1, "issue": "source_file_changed_after_build", "src": src})
            except Exception as exc:
                image_hash_issues.append({"page": si + 1, "issue": "image_hash_unavailable", "detail": str(exc)})
    record("figure_aspect_and_crop", not aspect_issues, issues=aspect_issues)
    record("figure_source_hash", not image_hash_issues, "warning", issues=image_hash_issues)

    # 原生表格/图表：独立读取成品数据并重算哈希，防止对象替换或数据错配。
    native_issues = []
    for si, slide in enumerate(slides):
        ev = ev_slides[si] if si < len(ev_slides) else {}
        tables = [sh.table for sh in slide.shapes if getattr(sh, "has_table", False)]
        charts = [sh.chart for sh in slide.shapes if getattr(sh, "has_chart", False)]
        expected_tables = 1 if (ev.get("table") or {}).get("status") == "ok" else 0
        expected_charts = 1 if (ev.get("chart") or {}).get("status") == "ok" else 0
        if len(tables) != expected_tables:
            native_issues.append({"page": si + 1, "object": "table", "issue": "count_mismatch",
                                  "actual": len(tables), "expected": expected_tables})
        if len(charts) != expected_charts:
            native_issues.append({"page": si + 1, "object": "chart", "issue": "count_mismatch",
                                  "actual": len(charts), "expected": expected_charts})
        table_ev = ev.get("table") or {}
        if tables and table_ev.get("data_sha256") and tables[0].rows:
            matrix = [[cell.text for cell in row.cells] for row in tables[0].rows]
            actual = {"columns": matrix[0], "rows": matrix[1:]}
            if data_hash(actual) != table_ev.get("data_sha256"):
                native_issues.append({"page": si + 1, "object": "table", "issue": "data_hash_mismatch"})
        chart_ev = ev.get("chart") or {}
        if charts and chart_ev.get("data_sha256"):
            try:
                chart = charts[0]
                categories = [str(c.label) for c in chart.plots[0].categories]
                series = [{"name": str(ser.name), "values": [None if v is None else float(v) for v in ser.values]}
                          for ser in chart.series]
                if data_hash({"categories": categories, "series": series}) != chart_ev.get("data_sha256"):
                    native_issues.append({"page": si + 1, "object": "chart", "issue": "data_hash_mismatch"})
            except Exception as exc:
                native_issues.append({"page": si + 1, "object": "chart",
                                      "issue": "chart_data_unreadable", "detail": str(exc)})
    record("native_object_data_fidelity", not native_issues, "warning", issues=native_issues)

    # 页级证据与原文锚点（锚点问题属于警告，需模型回查，不自动判整册失败）。
    sources = []
    for path in args.source_text:
        if os.path.exists(path):
            with open(path, "r", encoding="utf-8", errors="replace") as f:
                text = f.read()
            sources.append({"path": path, "text": text, "pages": text.split("\f")})
    evidence_issues, anchor_issues = [], []
    for item in ev_slides:
        page, kind = item.get("page"), item.get("type")
        items = page_evidence_items(item)
        if kind not in ("title", "section", "thank_you") and not items:
            evidence_issues.append({"page": page, "issue": "missing_evidence_items"})
        for ev in items:
            source = ev.get("source") or {}
            if not isinstance(source, dict):
                source = {"ref": str(source)}
            anchor = str(ev.get("anchor") or "").strip()
            if kind not in ("title", "section", "thank_you") and not source.get("ref"):
                evidence_issues.append({"page": page, "issue": "missing_source_ref"})
            if kind not in ("title", "section", "thank_you") and not anchor:
                evidence_issues.append({"page": page, "issue": "missing_anchor"})
            if anchor and sources:
                n_anchor = norm(anchor)
                global_found = any(n_anchor in norm(src["text"]) for src in sources)
                page_no = source.get("page")
                page_found = None
                if isinstance(page_no, int):
                    for src in sources:
                        if 1 <= page_no <= len(src["pages"]):
                            page_found = n_anchor in norm(src["pages"][page_no - 1])
                            if page_found:
                                break
                if not global_found:
                    anchor_issues.append({"page": page, "issue": "anchor_not_found", "anchor": anchor[:80]})
                elif page_found is False:
                    anchor_issues.append({"page": page, "issue": "anchor_page_mismatch",
                                          "source_page": page_no, "anchor": anchor[:80]})
    record("page_evidence_complete", not evidence_issues, "warning", issues=evidence_issues)
    if sources:
        record("anchors_match_source", not anchor_issues, "warning",
               issues=anchor_issues, source_files=[s["path"] for s in sources])
    else:
        record("anchors_match_source", None, "warning", detail="未提供 --source-text，未核验")

    # 数字声明独立核验：找不到完全一致的来源表示需要回查，不自动推断其必然错误。
    numeric_issues, numeric_total = [], 0
    plan_slides = plan.get("slides") or []
    source_haystack = norm("\n".join(src["text"] for src in sources))
    for si, slide_spec in enumerate(plan_slides):
        anchors = " ".join(str(e.get("anchor") or "") for e in page_evidence_items(ev_slides[si])) \
            if si < len(ev_slides) else ""
        allowed = source_haystack + norm(anchors)
        for claim in numeric_claims(slide_spec):
            numeric_total += 1
            if sources and norm(claim["token"]) not in allowed:
                numeric_issues.append({"page": si + 1, "token": claim["token"],
                                       "context": claim["context"]})
    if sources:
        record("numeric_claims_match_source", not numeric_issues, "warning",
               checked=numeric_total, unverified=numeric_issues)
    else:
        record("numeric_claims_match_source", None, "warning",
               checked=0, detail="未提供 --source-text，未核验数字声明")

    # 六类内容覆盖（页型缺失为警告，固定页数少时由模型说明取舍）。
    kinds = {item.get("type") for item in ev_slides}
    coverage = {
        "paper_storyline": bool(kinds & {"motivation", "methods", "results", "conclusion"}),
        "problem": "motivation" in kinds,
        "methods": "methods" in kinds,
        "results": "results" in kinds,
        "limitations": "limitation" in kinds,
        "conclusion": "conclusion" in kinds,
    }
    record("main_page_types_covered", all(coverage.values()), "warning", coverage=coverage)

    # result.json 原始契约：只验证存在性、case_id 与记录，不猜字段值。
    if args.result:
        if result is None:
            record("result_json_readable", False, path=args.result)
        else:
            record("result_json_readable", True)
            record("result_case_id", bool(result.get("case_id")) and
                   (not case or result.get("case_id") == case.get("case_id", result.get("case_id"))),
                   result_case_id=result.get("case_id"), case_id=(case or {}).get("case_id"))
            fields = [f for f in contract_fields(case) if f]
            missing = [f for f in fields if f not in result]
            nulls = [f for f in fields if f in result and result[f] is None]
            record("output_contract_fields", not missing, required=fields,
                   missing=missing, null_fields=nulls)
            record("change_and_source_records", isinstance(result.get("change_log"), list)
                   and bool(result.get("sources")), "warning",
                   has_change_log=isinstance(result.get("change_log"), list),
                   has_sources=bool(result.get("sources")))
            record("uncertainty_recorded", isinstance(result.get("uncertainty"), dict), "warning",
                   has_uncertainty=isinstance(result.get("uncertainty"), dict))
            core_failures_so_far = [name for name, c in checks.items()
                                    if c.get("severity") == "core" and c.get("pass") is False]
            if result.get("status") == "success":
                record("success_status_supported", not core_failures_so_far,
                       existing_core_failures=core_failures_so_far)

    residual = [c for c in evidence.get("change_log", [])
                if c.get("action") in ("residual_overflow", "bullets_not_written", "table_failed",
                                       "chart_failed", "dense_table", "layout_hint_not_matched")]
    record("build_change_log_reviewed", not residual, "warning", unresolved=residual)
    write_and_exit(args.out, checks)


def write_and_exit(out_path, checks):
    core_failed = [name for name, c in checks.items()
                   if c.get("severity") == "core" and c.get("pass") is False]
    warning_failed = [name for name, c in checks.items()
                      if c.get("severity") == "warning" and c.get("pass") is False]
    not_checked = [name for name, c in checks.items() if c.get("pass") is None]
    report = {"checks": checks,
              "summary": {"core_pass": not core_failed, "core_failed": core_failed,
                          "warnings": warning_failed, "not_checked": not_checked,
                          "note": "core_pass 不等于科学质量认证；警告必须逐项回查原文或说明。"}}
    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    print("audit -> %s" % out_path)
    print("  core_pass=%s core_failed=%s warnings=%s not_checked=%s" % (
        not core_failed, core_failed, warning_failed, not_checked))


if __name__ == "__main__":
    main()
