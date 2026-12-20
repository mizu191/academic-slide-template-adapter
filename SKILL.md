---
name: academic-slide-template-adapter
description: 将真实论文、研究材料或起始 PPT 适配到指定 PowerPoint 模板，交付可编辑演示稿、真实 PDF/PNG、逐页多来源证据和独立审计。适用于学术汇报、组会、开题、答辩、旧稿迁移、母版/版式/占位符继承、固定页数、原生图表/表格重建、图文排版与导出核验。不用于从零绘画、论文代写、通用海报或没有实际材料的模板推荐。
---

# 学术 PPT 模板与格式适配

## 0. 验收底线

最终成果必须同时满足：

1. **内容忠于实际材料**：研究问题、方法、结果、限制和结论不改写；数字、图号、图表数据与来源一致。
2. **模板真实继承**：每页实际使用目标模板的版式；不能只修封面或用全页文本框绕过母版。
3. **对象可编辑**：文字、表格、原生图表可编辑；图片保持完整比例，起始稿媒体不丢失。
4. **结果可复核**：真实 PDF/PNG、页级来源、原文锚点、审计、变更记录、输入/输出哈希齐全。
5. **状态诚实**：缺材料、缺工具、契约缺值、渲染失败和科学不确定性分别说明，不自动猜值或伪报 `success`。

正文不得小于 14pt，图注不得小于 10pt，来源不得小于 8pt。不得拉伸图片、默认重叠图文、删除不利结果或用空白页凑固定页数。

## 1. 运行环境与预算

- 输入：`/input/case.json`、`/input/task.md` 及其实际引用文件。
- Skill：`/skills/weekly-skill`；脚本使用自身目录定位，不依赖当前工作目录。
- 中间文件：`/app/work`；最终产物：`/app/output`。
- 预算：64 次模型请求、900 秒、单次响应 16384 token。先完成全流程，再回修；渲染回修最多两轮。
- 任务书和 case 约束优先于本说明。不得提交预制答案或把合成测试当成官方案例。

## 2. 第一步：统一盘点输入

```bash
python /skills/weekly-skill/scripts/pipeline.py doctor \
  --out /app/work/environment.json

python /skills/weekly-skill/scripts/pipeline.py bootstrap \
  --case /input/case.json --input-root /input \
  --work /app/work --out-dir /app/output
```

`bootstrap` 只做机械处理，不生成研究结论：

- 递归盘点实际文件并计算 SHA-256；保留 case 中的引用键路径。
- 识别 `template`、`starting_deck`、`paper` 及选择理由；角色不唯一时写警告。
- `inspect` 目标模板，记录母版、版式、占位符、主题字体/颜色和模板哈希。
- `extract` 起始稿逐页文字、图片、表格、原生 category chart 和备注，生成 `starting_text.txt`。
- 可用时以 `pdftotext -layout` 生成 `paper.txt`。
- 生成 `/app/work/input_manifest.json`、`plan_scaffold.json` 和 `/app/output/template_report.json`。

必须阅读 `input_manifest.json` 的 `roles`、`role_reasons`、`warnings`、`environment`。若模板识别错误，在 `finish` 显式传 `--template`；不要按文件名猜论文内容。扫描 PDF 无文本层时使用可用 OCR，并记录方法与限制。

## 3. 第二步：模型完成学术计划

复制 `plan_scaffold.json` 为 `/app/work/plan.json`，按 `reference/plan_schema.json` 填写。模型负责研究主线、页级主张、证据和讲稿；脚本不负责判断科学结论。

### 3.1 页结构

- 从实际材料提炼“问题 → 方法 → 结果 → 限制 → 结论”，每页一个主张。
- 页型使用 `title/motivation/methods/results/limitation/conclusion`；需要时加 `section/two_content/picture_caption`。
- 严格遵守任务书页数、听众、时长和语言；`slide_count` 与 slides 数组一致。
- `layout_hint` 填写 `template_report.json` 中真实存在的版式名；未命中会记录并回退。
- `notes` 写 2–4 句实际讲稿，先结论后依据，不把来源列表当讲稿。

### 3.2 起始稿与图表

- 起始稿任务必须逐页检查 `starting_deck.json`，保留必需文字、图片、表格、图表和备注。
- 图片使用提取后的 `pictures[].src`；表格转成 `table.columns/rows`。
- 原生图表使用 `charts[].categories/series/type`，可原样转入 `slide.chart` 后核对；脚本重建为可编辑图表，并优先填充 chart 占位符。
- `status=unsupported`、多plot或内嵌工作簿不可读时，不得凭图猜数；回查原始数据，或保留原图并标高不确定性。
- 单页可放 `figures + table + chart`，脚本自动分列；4 图以上自动两列多行。信息过密仍应拆页。
- 从 PDF 取图时优先原始图或高分辨率裁剪，保留完整坐标轴、图例和图号；记录 PDF 页码与区域。不能用示意图替代原结果图。

### 3.3 多来源证据

单来源用 `evidence`，多来源用 `evidence_items`：

```json
"evidence_items": [
  {"source": {"kind": "figure", "ref": "paper.pdf Figure 2", "page": 6},
   "anchor": "原文中与结果图对应的精确短句或数值", "uncertainty": "low",
   "supports": "本页结果主张"},
  {"source": {"kind": "starting_slide", "ref": "starting.pptx slide 4", "page": 4},
   "anchor": "原始图表系列或表格行", "uncertainty": "low",
   "supports": "图表数据"}
]
```

- `anchor` 必须能在实际源文本中检索；页码是源文件页码，不是新 PPT 页码。
- 每个关键数字、图号、表格和图表系列都应有支持来源；不能把整篇论文当作一个模糊锚点。
- 材料冲突时保留双方定位，说明采用哪一项及理由；不得静默平均或改写。
- 脚本会逐页检查锚点、显示文本和计划中的关键数字。警告必须回查，不得直接忽略。

### 3.4 原始 output_contract

`plan_scaffold.json.result_fields` 已列出原始契约字段，值初始为 `null`。

- 标准字段由 `finish` 从真实产物生成：`case_id/status/artifacts/slide_count/page_plan/evidence_map/template_usage/rendering/change_log/sources/uncertainty`。
- 其余字段必须在 `result_fields` 中显式给出有依据的值，例如契约明确要求的文件路径或交付说明。
- 不得根据 `pptx_path`、`summary` 等字段名猜值。无法确定的字段保留 `null`，流水线会标 `partial` 并写入 `missing_contract_values`。
- `status_override` 只能为 `null` 或 `partial`，不能强制升级为 `success`。

## 4. 第三步：一条命令完成构建与审计

```bash
python /skills/weekly-skill/scripts/pipeline.py finish \
  --case /input/case.json --plan /app/work/plan.json \
  --work /app/work --out-dir /app/output
```

仅当 bootstrap 未唯一识别模板时追加：

```bash
  --template /input/实际模板.pptx
```

`finish` 自动执行：

1. 计划结构验证；`case_id` 不一致或 slides 为空会停止，证据缺项保留为警告。
2. `build_deck.py`：模板继承、占位符、图文/表图/chart 分区、字号下限、可编辑表格和原生图表、图片哈希、页级证据。
3. `render_check.py`：LibreOffice 真实导出 PDF、pdftoppm 逐页 PNG、非空白页、PDF 页数、逐页标题和显示文本、字体/图片工具清单。
4. 装配草稿 `result.json`，只使用真实产物与 `result_fields`。
5. `audit_deck.py`：重新打开模板和成品，独立核验实际版式、模板哈希、页数、图片源/嵌入哈希、表格/图表数据哈希、备注、多来源锚点和数字声明。
6. 写 `pipeline_status.json` 与 `output_manifest.json`。即使结果为 `partial` 也保留产物并返回 0；构建或计划结构失败才非零退出。

## 5. 必须阅读并回修的报告

按顺序阅读：

1. `/app/output/pipeline_status.json`
2. `/app/output/audit_report.json`
3. `/app/output/render_report.json`
4. `/app/output/plan_validation.json`
5. `/app/output/result.json`

- `core_pass=false`：修复对应核心问题后重跑 `finish`；不能仅改状态字段。
- 警告：逐项回查原文、模板或渲染页；接受警告时在 `uncertainty` 说明具体理由。
- 图片比例/哈希、表格/图表数据哈希失败：重建，不得手工改 evidence 让检查通过。
- 数字或锚点未找到：回查原文并修正计划；若只是合理舍入，保留原值、说明舍入规则。
- PDF/PNG 缺失：检查实际工具日志。缺少 LibreOffice 时保持 `partial`，不得用合成图冒充真实预览。
- 渲染成功后仍须逐页查看 PNG，检查溢出、图例、字体、留白和一致性；`core_pass` 不认证科学质量或视觉完美。

## 6. 最终输出

至少包括：

- `deck.pptx`：可编辑并真实继承目标模板。
- `deck.pdf`、`slide-*.png`：真实导出预览；失败时如实缺失并记录。
- `evidence_map.json`：每页版式、图表、来源、锚点和文件/数据哈希。
- `template_report.json`、`render_report.json`、`audit_report.json`。
- `input_manifest.json`、`output_manifest.json`、`plan_validation.json`、`pipeline_status.json`。
- `result.json`：原始 output_contract 全部字段、正确 case_id、诚实状态、sources、uncertainty 和 change_log。

`result.artifacts` 必须指向实际文件；源文件路径、模板哈希、版本和变更记录须允许第三人复跑。不得删除失败日志来制造成功假象。

## 7. 资源索引

- `scripts/pipeline.py`：统一入口，优先使用。
- `scripts/build_deck.py`：可单独执行 `inspect/extract/build` 以定位问题。
- `scripts/render_check.py`：可单独重跑真实渲染与逐页文本检查。
- `scripts/audit_deck.py`：可单独重跑独立审计。
- `reference/plan_schema.json`：计划字段机器可读定义。
- `reference/layout_mapping.md`：版式与视觉对象布局规则。
- `reference/typography_scale.md`：字号、字体和颜色边界。
- `reference/quality_checklist.md`：最终人工复核清单。
- `examples/minimal_call.md`：合成最小示例，不是正式答案。
