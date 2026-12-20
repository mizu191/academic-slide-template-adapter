# 最小调用示例

> 以下标题、数字、路径和内容均为**合成接口示意**，不是正式案例答案，也不是真实渲染结果。正式任务必须覆盖题目要求的完整研究主线，两页示例不构成内容质量模板。

## 输入

假设 `/input/case.json` 引用 `paper.pdf` 和 `template.pptx`，并要求两页，原始 `output_contract` 为：

```json
{
  "pptx_path": {"type": "string"},
  "delivery_note": {"type": "string"}
}
```

## 1. 盘点真实材料

```bash
python /skills/weekly-skill/scripts/pipeline.py doctor \
  --out /app/work/environment.json

python /skills/weekly-skill/scripts/pipeline.py bootstrap \
  --case /input/case.json --input-root /input \
  --work /app/work --out-dir /app/output
```

阅读 `/app/work/input_manifest.json`、`/app/output/template_report.json` 和实际源文本。若角色识别不唯一，先核实文件，不能按名称猜论文内容。

## 2. 编写合成示意 plan

将 `/app/work/plan_scaffold.json` 复制为 `/app/work/plan.json` 并填写：

```json
{
  "case_id": "demo-case",
  "title": "合成研究",
  "slide_count": 2,
  "slides": [
    {"type": "title", "title": "合成研究：方法与结果", "notes": "一句话开场。"},
    {"type": "results", "title": "主要结果", "claim": "方法 A 改善指标 M",
     "figures": [{"src": "/app/work/fig1.png", "caption": "图 1 合成结果"}],
     "notes": "先讲结论，再指出图 1。",
     "evidence_items": [
       {"source": {"kind": "figure", "ref": "paper.pdf Figure 1", "page": 5},
        "anchor": "p=0.003", "uncertainty": "low", "supports": "结果主张"}
     ]}
  ],
  "result_fields": {
    "pptx_path": "/app/output/deck.pptx",
    "delivery_note": "按实际生成结果填写；此字符串仅为示意"
  },
  "uncertainty": {"example": "synthetic"},
  "status_override": null
}
```

起始稿任务还需把 `starting_deck.json` 中的图片、表格和原生 `chart.categories/series` 逐页迁入，不得只保留文字。

## 3. 构建、真实渲染、装配与审计

```bash
python /skills/weekly-skill/scripts/pipeline.py finish \
  --case /input/case.json --plan /app/work/plan.json \
  --work /app/work --out-dir /app/output
```

如果 bootstrap 未唯一识别模板，追加 `--template /input/实际模板.pptx`。

随后阅读：

```text
/app/output/pipeline_status.json
/app/output/audit_report.json
/app/output/render_report.json
/app/output/result.json
```

`partial` 也保留产物并返回 0，目的是不丢失可恢复成果；不能把返回码 0 当作质量通过。核心失败须修复后重跑，警告须回查来源或写明理由。

## 4. 输出

`/app/output` 应包含：

- `deck.pptx`，以及真实工具可用时的 `deck.pdf`、`slide-1.png`、`slide-2.png`；
- `evidence_map.json`、`template_report.json`、`render_report.json`、`audit_report.json`；
- `input_manifest.json`、`output_manifest.json`、`plan_validation.json`、`pipeline_status.json`；
- 覆盖原始契约字段的 `result.json`。

缺图、缺原生图表数据或缺导出工具时保留不确定性和失败日志，不编造图片、数据、PDF 或软件状态。
