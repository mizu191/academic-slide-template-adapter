#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""学术 PPT 适配统一流水线。

bootstrap：读取实际 case 和输入文件，识别材料角色，提取模板/起始稿/PDF 文本，
           生成 input_manifest.json 与 plan_scaffold.json；不生成研究结论。
finish：读取模型编写的 plan.json，构建、渲染、装配 result、独立审计并写输出哈希。

所有路径均为显式参数；脚本不知道也不猜测任何正式案例的科学内容。
"""
import argparse
import datetime
import hashlib
import json
import os
import shutil
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
BUILD = os.path.join(HERE, "build_deck.py")
RENDER = os.path.join(HERE, "render_check.py")
AUDIT = os.path.join(HERE, "audit_deck.py")


def now():
    return datetime.datetime.now(datetime.timezone.utc).isoformat()


def read_json(path, required=True):
    if not os.path.exists(path):
        if required:
            raise FileNotFoundError(path)
        return None
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def write_json(path, value):
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(value, f, ensure_ascii=False, indent=2)


def sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def environment_report():
    tools = {}
    for name in ("soffice", "pdftotext", "pdftoppm", "pdfinfo", "pdffonts", "pdfimages", "fc-list"):
        tools[name] = shutil.which(name)
    return {"python": sys.executable, "tools": tools,
            "python_pptx_available": _module_available("pptx"),
            "pillow_available": _module_available("PIL")}


def _module_available(name):
    try:
        __import__(name)
        return True
    except Exception:
        return False


def case_references(value, input_root, prefix="", context=""):
    """收集真实文件引用；兼容 {role: template, path: ...} 的角色上下文。"""
    found = []
    if isinstance(value, dict):
        local_context = context
        for role_key in ("role", "kind", "type"):
            if isinstance(value.get(role_key), str):
                local_context = value[role_key]
                break
        for key, item in value.items():
            child_context = local_context if str(key).lower() in (
                "path", "file", "file_path", "filepath", "source", "pptx", "pdf") else context
            found.extend(case_references(item, input_root, prefix + "." + str(key), child_context))
    elif isinstance(value, list):
        for i, item in enumerate(value):
            found.extend(case_references(item, input_root, prefix + "[%d]" % i, context))
    elif isinstance(value, str) and len(value) < 4096 and "://" not in value:
        candidates = [value]
        if not os.path.isabs(value):
            candidates.extend([os.path.join(input_root, value),
                               os.path.join(input_root, os.path.basename(value))])
        for candidate in candidates:
            path = os.path.abspath(candidate)
            if os.path.isfile(path):
                found.append({"key": (prefix + "." + context).lower() if context else prefix.lower(),
                              "path": path})
                break
    return found


def inventory_files(input_root):
    records = []
    for root, dirs, names in os.walk(input_root):
        dirs[:] = sorted(d for d in dirs if not d.startswith(".") and d != "__pycache__")
        for name in sorted(names):
            path = os.path.abspath(os.path.join(root, name))
            try:
                records.append({"path": path,
                                "relative_path": os.path.relpath(path, input_root).replace("\\", "/"),
                                "name": name, "extension": os.path.splitext(name)[1].lower(),
                                "bytes": os.path.getsize(path), "sha256": sha256(path)})
            except OSError as exc:
                records.append({"path": path, "name": name, "error": str(exc)})
    return records


def _name_score(path, words):
    name = os.path.basename(path).lower()
    return sum(1 for word in words if word in name)


def choose_roles(files, references):
    pptx = [f["path"] for f in files if f.get("extension") == ".pptx" and "sha256" in f]
    pdfs = [f["path"] for f in files if f.get("extension") == ".pdf" and "sha256" in f]
    roles, reasons = {}, {}

    def referenced(words, candidates):
        for ref in references:
            if ref["path"] in candidates and any(word in ref["key"] for word in words):
                return ref["path"], "case key: " + ref["key"]
        return None, None

    template, reason = referenced(("template", "master", "layout", "模板"), pptx)
    if not template:
        scored = sorted(pptx, key=lambda p: _name_score(p, ("template", "master", "layout", "模板")), reverse=True)
        if scored and _name_score(scored[0], ("template", "master", "layout", "模板")):
            template, reason = scored[0], "filename heuristic"
    starting, start_reason = referenced(("starting", "start_deck", "old_deck", "draft", "source_deck",
                                                "presentation", "原稿", "起始"), pptx)
    if starting == template:
        starting = None
    if not starting:
        candidates = [p for p in pptx if p != template]
        scored = sorted(candidates, key=lambda p: _name_score(
            p, ("starting", "old", "draft", "deck", "presentation", "原稿", "起始")), reverse=True)
        if scored and _name_score(scored[0], ("starting", "old", "draft", "deck", "presentation", "原稿", "起始")):
            starting, start_reason = scored[0], "filename heuristic"
    if not template:
        remaining = [p for p in pptx if p != starting]
        if remaining:
            template, reason = remaining[0], "remaining pptx after starting-deck selection"
    if not starting and len(pptx) > 1 and template:
        remaining = [p for p in pptx if p != template]
        if remaining:
            starting, start_reason = remaining[0], "additional pptx; confirm role before planning"
    paper, paper_reason = referenced(("paper", "manuscript", "article", "论文"), pdfs)
    if not paper and pdfs:
        paper, paper_reason = pdfs[0], "first pdf; confirm if multiple PDFs exist"
    roles.update({"template": template, "starting_deck": starting, "paper": paper})
    reasons.update({"template": reason, "starting_deck": start_reason, "paper": paper_reason})
    return roles, reasons


def starting_text(report):
    chunks = []
    for slide in report.get("slides", []):
        lines = ["Slide %s" % slide.get("page")]
        lines.extend(t.get("text", "") for t in slide.get("texts", []))
        for table in slide.get("tables", []):
            lines.extend(" | ".join(str(cell) for cell in row) for row in table.get("rows", []))
        for chart in slide.get("charts", []):
            lines.append("Chart: " + " | ".join(chart.get("categories", [])))
            for series in chart.get("series", []):
                lines.append(str(series.get("name")) + " | " +
                             " | ".join("" if v is None else str(v) for v in series.get("values", [])))
        if slide.get("notes"):
            lines.append(slide["notes"])
        chunks.append("\n".join(lines))
    return "\f".join(chunks)


def contract_fields(case):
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


def run_step(name, argv, log, timeout=240):
    entry = {"step": name, "started_at": now(), "command": argv}
    try:
        child_env = dict(os.environ)
        child_env.update({"PYTHONIOENCODING": "utf-8", "PYTHONUTF8": "1"})
        proc = subprocess.run(argv, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                              text=True, encoding="utf-8", errors="replace", timeout=timeout,
                              env=child_env)
        entry.update({"returncode": proc.returncode, "stdout": proc.stdout[-12000:],
                      "stderr": proc.stderr[-12000:]})
    except Exception as exc:
        entry.update({"returncode": 127, "stdout": "", "stderr": str(exc)})
    entry["finished_at"] = now()
    log.append(entry)
    return entry


def bootstrap(args):
    case = read_json(args.case)
    input_root = os.path.abspath(args.input_root or os.path.dirname(args.case))
    os.makedirs(args.work, exist_ok=True)
    os.makedirs(args.out_dir, exist_ok=True)
    files = inventory_files(input_root)
    refs = case_references(case, input_root)
    roles, reasons = choose_roles(files, refs)
    env = environment_report()
    steps, warnings = [], []

    if not roles.get("template"):
        warnings.append("未唯一识别目标模板；finish 必须显式提供 --template")
    pdf_count = sum(1 for f in files if f.get("extension") == ".pdf")
    pptx_count = sum(1 for f in files if f.get("extension") == ".pptx")
    if pdf_count > 1:
        warnings.append("存在多个 PDF；必须核实主论文与附件，不得把首个 PDF 当作唯一来源")
    if pptx_count > 2:
        warnings.append("存在多个 PPTX；必须核实目标模板、起始稿与其他演示材料")
    template_report = None
    if roles.get("template"):
        template_report = os.path.join(args.out_dir, "template_report.json")
        steps.append(run_step("inspect_template",
                              [sys.executable, BUILD, "inspect", "--pptx", roles["template"],
                               "--out", template_report], []))
    starting_report = None
    starting_media = None
    source_texts = []
    if roles.get("starting_deck"):
        starting_report = os.path.join(args.work, "starting_deck.json")
        starting_media = os.path.join(args.work, "starting_media")
        steps.append(run_step("extract_starting_deck",
                              [sys.executable, BUILD, "extract", "--pptx", roles["starting_deck"],
                               "--out", starting_report, "--media-dir", starting_media], []))
        if os.path.exists(starting_report):
            text_path = os.path.join(args.work, "starting_text.txt")
            with open(text_path, "w", encoding="utf-8") as f:
                f.write(starting_text(read_json(starting_report)))
            source_texts.append(text_path)
    if roles.get("paper"):
        text_path = os.path.join(args.work, "paper.txt")
        if env["tools"].get("pdftotext"):
            steps.append(run_step("extract_pdf_text",
                                  [env["tools"]["pdftotext"], "-layout", roles["paper"], text_path], []))
            if os.path.exists(text_path):
                source_texts.append(text_path)
        else:
            warnings.append("pdftotext 不可用；模型须用可用 PDF 解析器生成 paper.txt 并记录方法")
    fields = [f for f in contract_fields(case) if f]
    constraints = case.get("constraints") or {}
    scaffold = {"case_id": case.get("case_id"), "title": "",
                "slide_count": case.get("slide_count", constraints.get("slide_count")),
                "audience": constraints.get("audience", case.get("audience")),
                "duration_min": (case.get("constraints") or {}).get("duration_min", case.get("duration_min")),
                "slides": [], "result_fields": {field: None for field in fields},
                "uncertainty": {}, "status_override": None}
    scaffold_path = os.path.join(args.work, "plan_scaffold.json")
    write_json(scaffold_path, scaffold)
    manifest = {"schema_version": "academic-slide-pipeline/v4", "created_at": now(),
                "case_path": os.path.abspath(args.case), "case_sha256": sha256(args.case),
                "case_id": case.get("case_id"), "input_root": input_root, "files": files,
                "references": refs, "roles": roles, "role_reasons": reasons,
                "template_report": template_report, "starting_report": starting_report,
                "starting_media": starting_media, "source_texts": source_texts,
                "environment": env, "steps": steps, "warnings": warnings,
                "output_contract_fields": fields, "plan_scaffold": scaffold_path}
    manifest_path = os.path.join(args.work, "input_manifest.json")
    write_json(manifest_path, manifest)
    write_json(os.path.join(args.out_dir, "input_manifest.json"), manifest)
    print(json.dumps({"manifest": manifest_path, "plan_scaffold": scaffold_path,
                      "roles": roles, "source_texts": source_texts, "warnings": warnings},
                     ensure_ascii=False, indent=2))
    print("NEXT: 阅读真实材料和 plan_scaffold，填写 slides/result_fields 后执行 pipeline.py finish")


def _base_result(case, plan, manifest, args, render_report, evidence, log):
    out = os.path.abspath(args.out_dir)
    pngs = sorted(os.path.join(out, f) for f in os.listdir(out)
                  if f.startswith("slide-") and f.lower().endswith(".png"))
    render_summary = (render_report or {}).get("summary") or {}
    render_ok = bool(render_summary.get("core_pass"))
    status = "success" if render_ok else "partial"
    if plan.get("status_override") == "partial":
        status = "partial"
    result = {
        "case_id": case.get("case_id"), "status": status,
        "artifacts": {"pptx": os.path.join(out, "deck.pptx"),
                      "pdf": os.path.join(out, "deck.pdf") if os.path.exists(os.path.join(out, "deck.pdf")) else None,
                      "png": pngs,
                      "evidence_map": os.path.join(out, "evidence_map.json"),
                      "template_report": os.path.join(out, "template_report.json"),
                      "render_report": os.path.join(out, "render_report.json"),
                      "audit_report": os.path.join(out, "audit_report.json"),
                      "input_manifest": os.path.join(out, "input_manifest.json")},
        "slide_count": len(plan.get("slides") or []), "page_plan": plan.get("slides") or [],
        "evidence_map": os.path.join(out, "evidence_map.json"),
        "template_usage": {"path": manifest["roles"].get("template"),
                           "sha256": evidence.get("template_sha256"),
                           "report": os.path.join(out, "template_report.json")},
        "rendering": render_summary or {"core_pass": False, "reason": "render report unavailable"},
        "change_log": list(evidence.get("change_log") or []) +
                      [{"action": s["step"], "returncode": s["returncode"]} for s in log],
        "sources": [{"path": f.get("path"), "sha256": f.get("sha256"),
                     "role": next((role for role, path in manifest.get("roles", {}).items()
                                   if path == f.get("path")), "input")}
                    for f in manifest.get("files", []) if f.get("sha256")],
        "uncertainty": dict(plan.get("uncertainty") or {}),
    }
    supplied = plan.get("result_fields") or {}
    missing_values = []
    for field in manifest.get("output_contract_fields", []):
        if field in result:
            continue
        if field in supplied and supplied[field] is not None:
            result[field] = supplied[field]
        else:
            result[field] = None
            missing_values.append(field)
    if missing_values:
        result["uncertainty"]["missing_contract_values"] = missing_values
        result["status"] = "partial"
    return result


def validate_plan(plan, case):
    fatal, warnings = [], []
    if plan.get("case_id") != case.get("case_id"):
        fatal.append("plan.case_id 与 case.case_id 不一致")
    slides = plan.get("slides")
    if not isinstance(slides, list) or not slides:
        fatal.append("plan.slides 必须是非空数组")
        slides = []
    for i, slide in enumerate(slides, 1):
        if not isinstance(slide, dict):
            fatal.append("第 %d 页不是对象" % i)
            continue
        if not str(slide.get("title") or "").strip():
            warnings.append({"page": i, "warning": "missing_title"})
        if "notes" not in slide:
            warnings.append({"page": i, "warning": "missing_notes"})
        if slide.get("type") not in ("title", "section", "thank_you"):
            raw = slide.get("evidence_items", slide.get("evidence"))
            items = [raw] if isinstance(raw, dict) else raw if isinstance(raw, list) else []
            if not items:
                warnings.append({"page": i, "warning": "missing_evidence"})
            for item in items:
                source = item.get("source") if isinstance(item, dict) else None
                if not isinstance(source, dict) or not source.get("ref") or not item.get("anchor"):
                    warnings.append({"page": i, "warning": "incomplete_evidence_item"})
    if "result_fields" in plan and not isinstance(plan.get("result_fields"), dict):
        fatal.append("plan.result_fields 必须是对象")
    return {"fatal": fatal, "warnings": warnings}


def finish(args):
    case = read_json(args.case)
    plan = read_json(args.plan)
    os.makedirs(args.out_dir, exist_ok=True)
    validation = validate_plan(plan, case)
    write_json(os.path.join(args.out_dir, "plan_validation.json"), validation)
    if validation["fatal"]:
        write_json(os.path.join(args.out_dir, "pipeline_status.json"),
                   {"status": "failed", "failed_step": "plan_validation", "detail": validation})
        raise SystemExit("plan 结构验证失败；详见 plan_validation.json")
    manifest_path = os.path.join(args.work, "input_manifest.json")
    manifest = read_json(manifest_path)
    if args.template:
        manifest["roles"]["template"] = os.path.abspath(args.template)
    template = manifest.get("roles", {}).get("template")
    if not template or not os.path.exists(template):
        raise SystemExit("目标模板不可用；请重新 bootstrap 或传入 --template")
    write_json(manifest_path, manifest)
    write_json(os.path.join(args.out_dir, "input_manifest.json"), manifest)
    os.makedirs(args.out_dir, exist_ok=True)
    log = []
    deck = os.path.join(args.out_dir, "deck.pptx")
    evidence_path = os.path.join(args.out_dir, "evidence_map.json")
    step = run_step("build_deck", [sys.executable, BUILD, "build", "--template", template,
                                   "--plan", os.path.abspath(args.plan), "--out", deck,
                                   "--evidence", evidence_path], log)
    if step["returncode"] != 0 or not os.path.exists(deck):
        write_json(os.path.join(args.out_dir, "pipeline_status.json"),
                   {"status": "failed", "failed_step": "build_deck", "steps": log})
        raise SystemExit("build_deck 失败；详见 pipeline_status.json")
    render_step = run_step("render_check",
                           [sys.executable, RENDER, "--pptx", deck, "--out-dir",
                            os.path.abspath(args.out_dir), "--work", os.path.abspath(args.work),
                            "--plan", os.path.abspath(args.plan)],
                           log, timeout=300)
    render_path = os.path.join(args.out_dir, "render_report.json")
    render_report = read_json(render_path, required=False)
    if render_report is None:
        render_report = {"summary": {"core_pass": False, "core_failed": ["render_step"]},
                         "pipeline_error": render_step}
        write_json(render_path, render_report)
    evidence = read_json(evidence_path)
    result = _base_result(case, plan, manifest, args, render_report, evidence, log)
    result_path = os.path.join(args.out_dir, "result.json")
    write_json(result_path, result)
    audit_cmd = [sys.executable, AUDIT, "--pptx", deck, "--plan", os.path.abspath(args.plan),
                 "--evidence", evidence_path, "--case", os.path.abspath(args.case),
                 "--result", result_path, "--out", os.path.join(args.out_dir, "audit_report.json")]
    for path in manifest.get("source_texts", []):
        if os.path.exists(path):
            audit_cmd.extend(["--source-text", path])
    run_step("audit_deck", audit_cmd, log)
    audit = read_json(os.path.join(args.out_dir, "audit_report.json"), required=False) or {}
    audit_summary = audit.get("summary") or {}
    if audit_summary.get("core_pass") is False:
        result["status"] = "partial"
    result["uncertainty"]["audit_warnings"] = audit_summary.get("warnings", [])
    result["audit"] = audit_summary
    result["rendering"] = (render_report or {}).get("summary") or result["rendering"]
    result["change_log"] = list(evidence.get("change_log") or []) + [
        {"action": s["step"], "returncode": s["returncode"]} for s in log]
    write_json(result_path, result)
    final = {"status": result["status"], "case_id": case.get("case_id"),
             "render_core_pass": bool((render_report or {}).get("summary", {}).get("core_pass")),
             "audit_core_pass": audit_summary.get("core_pass"),
             "audit_warnings": audit_summary.get("warnings", []),
             "missing_contract_values": result["uncertainty"].get("missing_contract_values", []),
             "steps": log}
    write_json(os.path.join(args.out_dir, "pipeline_status.json"), final)
    inventory = []
    for root, dirs, names in os.walk(args.out_dir):
        dirs[:] = [d for d in dirs if d != "__pycache__"]
        for name in sorted(names):
            path = os.path.join(root, name)
            if os.path.abspath(path) == os.path.abspath(os.path.join(args.out_dir, "output_manifest.json")):
                continue
            if os.path.isfile(path):
                inventory.append({"path": os.path.abspath(path), "bytes": os.path.getsize(path),
                                  "sha256": sha256(path)})
    write_json(os.path.join(args.out_dir, "output_manifest.json"),
               {"created_at": now(), "case_id": case.get("case_id"), "files": inventory})
    print(json.dumps(final, ensure_ascii=False, indent=2))
    print("DONE: 即使 partial 也返回 0 以保留产物；必须阅读 audit_report 和 uncertainty，不得伪报 success")


def main():
    ap = argparse.ArgumentParser(description="学术 PPT 模板适配统一流水线 v4")
    sub = ap.add_subparsers(dest="cmd", required=True)
    boot = sub.add_parser("bootstrap", help="盘点真实输入并生成计划脚手架")
    boot.add_argument("--case", required=True)
    boot.add_argument("--input-root")
    boot.add_argument("--work", required=True)
    boot.add_argument("--out-dir", required=True)
    fin = sub.add_parser("finish", help="构建、渲染、装配结果并审计")
    fin.add_argument("--case", required=True)
    fin.add_argument("--plan", required=True)
    fin.add_argument("--work", required=True)
    fin.add_argument("--out-dir", required=True)
    fin.add_argument("--template", help="bootstrap 未能唯一识别时显式指定")
    doc = sub.add_parser("doctor", help="检查运行依赖")
    doc.add_argument("--out")
    args = ap.parse_args()
    if args.cmd == "doctor":
        report = environment_report()
        if args.out:
            write_json(args.out, report)
        print(json.dumps(report, ensure_ascii=False, indent=2))
    elif args.cmd == "bootstrap":
        bootstrap(args)
    else:
        finish(args)


if __name__ == "__main__":
    main()
