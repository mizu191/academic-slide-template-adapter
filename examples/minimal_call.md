# 最小调用示例

> 本文件仅说明接口与流程。标题、数字、输入路径和输出片段均为**合成示意**，不是正式案例结果，也不是真实导出证据。

## 输入

- `/input/case.json`：含 `case_id`、实际材料路径、固定页数和 `output_contract`。
- `/input/paper.pdf`：合成示例路径；真实运行时以 case.json 为准。
- `/input/template.pptx`：目标模板。

## 调用流程

```bash
cat /input/case.json
ls -R /input

# 论文提取；若要求适配起始稿，还必须执行后面的 extract
pdftotext -layout /input/paper.pdf /app/work/paper.txt

# 可选但起始稿任务必做：导出原稿文字、图片、表格与备注
python /skills/weekly-skill/scripts/build_deck.py extract \
  --pptx /input/starting.pptx --out /app/work/starting_deck.json \
  --media-dir /app/work/starting_media

# 模板剖析
python /skills/weekly-skill/scripts/build_deck.py inspect \
  --pptx /input/template.pptx --out /app/output/template_report.json
```

由模型根据真实原文写 `plan.json`。以下为合成结构示例：

```json
{
  "case_id": "demo-case",
  "title": "示例研究汇报",
  "slide_count": 3,
  "audience": "课题组",
  "duration_min": 10,
  "slides": [
    {"type": "title", "title": "示例研究：方法与结论", "notes": "开场"},
    {"type": "motivation", "title": "研究问题", "claim": "现有方法存在空白",
     "bullets": [{"level": 0, "text": "背景与空白（示意）"}], "notes": "先讲问题",
     "evidence": {"source": {"kind": "section", "ref": "Introduction", "page": 1},
                   "anchor": "（示意锚点）", "uncertainty": "low"}},
    {"type": "results", "title": "主要结果", "claim": "方法 A 改善指标 M",
     "figures": [{"src": "/app/work/fig1.png", "caption": "图 1 主要结果（示意）"}],
     "notes": "先结论后图",
     "evidence": {"source": {"kind": "figure", "ref": "Figure 1", "page": 5},
                   "anchor": "p=0.003", "uncertainty": "low"}}
  ]
}
```

构建、真实导出、写草稿结果并审计：

```bash
python /skills/weekly-skill/scripts/build_deck.py build \
  --template /input/template.pptx --plan /app/work/plan.json \
  --out /app/output/deck.pptx --evidence /app/output/evidence_map.json

python /skills/weekly-skill/scripts/render_check.py \
  --pptx /app/output/deck.pptx --out-dir /app/output --work /app/work \
  --plan /app/work/plan.json

# 此处由模型逐字段读取 output_contract，先写 /app/output/result.json，禁止猜值。
python /skills/weekly-skill/scripts/audit_deck.py \
  --pptx /app/output/deck.pptx --plan /app/work/plan.json \
  --evidence /app/output/evidence_map.json --case /input/case.json \
  --result /app/output/result.json --source-text /app/work/paper.txt \
  --out /app/output/audit_report.json
```

## 示意输出

`/app/output` 应包含 `deck.pptx`、`deck.pdf`、`slide-1.png` 等真实预览，以及 `evidence_map.json`、`template_report.json`、`render_report.json`、`audit_report.json`、`result.json`。

`evidence_map.json` 片段（合成示意）：

```json
{
  "case_id": "demo-case",
  "template": "/input/template.pptx",
  "slides": [
    {"page": 3, "type": "results",
     "layout": {"index": 1, "name": "Title and Content", "selection": "type"},
     "title": "主要结果", "claim": "方法 A 改善指标 M",
     "figures": [{"index": 0, "status": "ok", "aspect": 0.625}],
     "evidence": {"source": {"ref": "Figure 1", "page": 5}, "anchor": "p=0.003"}}
  ]
}
```

## 失败与回退

- 固定页数不符时先修 plan，再重建；不能用空白页凑数。
- 缺图时记录 `missing` 与高不确定性，不编造图片。
- 锚点找不到时回查原文并修正，不删除不利证据。
- 导出工具不可用时保留 pptx 和日志、标 `partial`，不能用合成 PNG 冒充真实预览。
