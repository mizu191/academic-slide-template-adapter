# 最小调用示例（minimal call example）

> 本文件是**示意示例**，用于说明接口与完整流程，不冒充任何正式案例结果。所有数字/标题为虚构占位内容。

## 输入

假设案例输入位于 `/input`：

- `/input/case.json`：含 `case_id`、`paper`（论文 PDF）、`template`（模板 pptx）、`slide_count`、`output_contract`。
- `/input/paper.pdf`：论文原文。
- `/input/template.pptx`：目标模板（含母版/版式/占位符）。

## 调用步骤

```bash
# 1) 读输入契约
cat /input/case.json          # 记录 case_id、文件路径、slide_count、output_contract
ls -R /input

# 2) 解析论文（提取主线与证据）
pdftotext -layout /input/paper.pdf /app/work/paper.txt
# 需要图时：pdfimages -png /input/paper.pdf /app/work/img 或 pdftoppm 整页渲染

# 3) 剖析模板
python /app/submission/scripts/build_deck.py inspect \
  --pptx /input/template.pptx --out /app/work/template.json

# 4) 由模型写 plan.json（页计划：type/title/claim/bullets/figures/notes/evidence）
#    （示意：仅展示结构，内容为虚构）
cat > /app/work/plan.json <<'EOF'
{
  "case_id": "demo-case",
  "title": "示例研究汇报",
  "audience": "课题组", "duration_min": 15,
  "slides": [
    {"type": "title", "title": "示例研究：方法与结论", "claim": "",
     "notes": "开场一句话说明主题。"},
    {"type": "motivation", "title": "研究问题",
     "claim": "现有方法在 X 上存在空白。",
     "bullets": [{"level": 0, "text": "背景与空白（示意）"}],
     "evidence": {"source": {"kind": "section", "ref": "Introduction", "page": 1},
                  "anchor": "（示意锚点）", "uncertainty": "low"}},
    {"type": "results", "title": "主要结果",
     "claim": "方法 A 在指标 M 上优于基线。",
     "figures": [{"src": "/app/work/fig1.png", "caption": "图 1 主要结果（示意）", "fit": "fit"}],
     "notes": "先讲结论，再指图 1。",
     "evidence": {"source": {"kind": "figure", "ref": "Figure 1", "page": 5},
                  "anchor": "p=0.003", "uncertainty": "low"}}
  ]
}
EOF

# 5) 构建 pptx + 证据映射
python /app/submission/scripts/build_deck.py build \
  --template /input/template.pptx --plan /app/work/plan.json \
  --out /app/output/deck.pptx --evidence /app/output/evidence_map.json

# 6) 导出与渲染校验（批量一致性/溢出估算/证据完整性一并校验）
python /app/submission/scripts/render_check.py \
  --pptx /app/output/deck.pptx --out-dir /app/output --work /app/work \
  --evidence /app/output/evidence_map.json

# 7) 汇总 result.json（覆盖 output_contract 字段 + case_id，见 SKILL.md §10）
python /app/submission/scripts/finalize.py \
  --case /input/case.json --out-dir /app/output --work /app/work \
  --plan /app/work/plan.json --template /app/work/template.json
```

## 示意输出（虚构）

`/app/output/` 下得到：`deck.pptx`、`deck.pdf`、`deck-1.png`…、`evidence_map.json`、`render_report.json`、`result.json`。

`evidence_map.json` 片段（示意）：

```json
{
  "case_id": "demo-case",
  "slides": [
    {"page": 3, "type": "results", "layout": {"index": 2, "name": "Title and Content"},
     "title": "主要结果", "claim": "方法 A 在指标 M 上优于基线。",
     "figures": [{"index": 0, "status": "ok", "aspect": 1.5}],
     "evidence": {"source": {"ref": "Figure 1", "page": 5}, "anchor": "p=0.003"}}
  ]
}
```

## 失败与回退

- 脚本报错时读报错信息，按 `SKILL.md` 规则用内联 python-pptx 重建；同一失败不重复第三次。
- 图源缺失：`status=missing` 并 `uncertainty=high`，保留占位，不编造。
