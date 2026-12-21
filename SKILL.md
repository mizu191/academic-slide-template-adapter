---
name: academic-slide-template-adapter
description: 把学术论文或研究材料组织成可编辑演示稿，并真实套用指定 PowerPoint 模板，交付可核验的 pptx、PDF/PNG、页级证据映射和结构审计。适用于学术汇报、组会、开题、答辩及起始演示稿迁移。覆盖母版/版式/占位符继承、固定页数、图文分区、字号阶梯、图表等比适配、原生图表/表格重建、批量一致性、原文锚点与导出渲染核对。输入是 /input/case.json 指定的实际材料，输出位于 /app/output。不用于从零绘画、论文代写或没有实际材料的模板推荐。
---

# 学术 PPT 模板与格式适配 Skill

## 0. 目标与不可违反的规则

你要交付能进入真实科研流程的演示产物。验收只看三件事：

1. **模板真实套用**：每页实际继承目标模板的母版、版式和占位符，主题字体与主题色不被整体覆盖。
2. **内容忠于来源**：页内文字、数字、图号、图和表与实际论文或起始稿一致，事实不被改写。
3. **能够复跑核对**：源文件哈希、模板、导出件、逐页证据、审计报告和变更记录齐全。

禁止：

- 用默认模板或全页 `add_textbox` 绕过目标母版；只修前几页。
- 正文小于 14pt、图注小于 10pt、来源行小于 8pt；用缩字硬塞溢出内容。
- 拉伸图片、默认让图文重叠、让图号与正文引用错位。
- 用字段名猜测 `output_contract` 的值、编造科学数据/文献定位/软件状态。
- 把“脚本能运行”当作科学内容正确，把估算检查当作真实渲染。

## 1. 运行边界与预算

- 原始输入：`/input/case.json` 和 `/input/task.md`；实际文件以磁盘为准，不从文件名猜内容。
- 中间文件：`/app/work`；最终产物：`/app/output`。
- 预算：64 次模型请求、900 秒、单次响应 16384 token。先完成一套可打开、可导出的诚实版本，再回修；渲染回修最多两轮。
- 任务书与案例约束优先于本文件默认值，尤其是听众、时长、固定页数、必须保留的材料和输出字段。
- `plan.json` 保持精简：每页 2–4 句讲稿、要点不超过 5 条、只给真正需要的证据；单次写不完时先写前半部分再用追加方式补全，避免响应被截断。

## 2. 第一步：读取真实输入与契约

1. 读取 `case.json`，原样记录 `case_id`、`output_contract`、输入文件、听众/时长/页数约束。
2. 读取 `task.md`，记录案例特要求。若要求编辑/适配起始稿，**起始稿是主内容源**，不得用论文摘要替代其内容。
3. `ls -R /input`、按需 `file <path>`，确认论文 PDF、目标模板 `.pptx`、起始稿 `.pptx`、图表和附件的真实路径。多个 PDF/PPTX 时逐一确认角色，不按“第一个文件”猜测。
4. 检查 `python -c "import pptx,PIL"`、`soffice --version`、`fc-list`。缺少 python-pptx/Pillow 时先安装；无法安装则保存已有产物、记录限制，不谎称完成。
5. 定位本 Skill 脚本：`ls /skills/weekly-skill/scripts /app/submission/scripts 2>/dev/null`，以下命令中的 `scripts/` 指向该目录。脚本不可用时按本文规则用 python-pptx 实现。

将约束写入 `/app/work/plan.json`，包括顶层 `case_id`、`slide_count`（固定值时）和 `constraints`；不要凭记忆填写契约字段。字段结构可参考 `reference/plan_schema.json`。

## 3. 总流程

1. 读取输入与契约（§2）。
2. 提取论文/起始稿内容与定位（§4）。
3. 剖析目标模板（§5）。
4. 写逐页 `plan.json`（§6）。
5. 构建可编辑 `deck.pptx` 和 `evidence_map.json`（§7）。
6. 导出 PDF、逐页 PNG，运行渲染检查（§8）。
7. 写草稿 `result.json`，运行结构/证据/契约审计（§9）。
8. 回修并重跑受影响检查，写最终 `result.json` 与变更记录（§10）。

## 4. 提取源材料：先保全证据，再组织主线

### 4.1 论文 PDF

路径以 `case.json` 为准，以下 `<paper.pdf>` 是占位符：

```bash
pdftotext -layout <paper.pdf> /app/work/paper.txt
pdfimages -list <paper.pdf>
pdfimages -png <paper.pdf> /app/work/img
pdftoppm -png -r 200 -f <图所在页> -l <图所在页> <paper.pdf> /app/work/figpage
```

`paper.txt` 保留分页符，供锚点页码核验。案例直接提供图/表文件时优先使用原文件。矢量图可整页高分辨率渲染；不要裁掉坐标轴、图例或误差线。扫描件无文本层时用可用 OCR，并记录方法与限制。

提炼研究问题、方法、结果、限制。每个准备上页的数字、结论、图号都记录：

- `source.ref`：原文 Figure/Table/Section 或起始稿页码；
- `source.page`：实际 PDF 页码或起始稿页码；
- `anchor`：原文连续短句或精确数字，建议 6–80 个字符，必须能在提取文本中逐字定位；
- `uncertainty`：低/中/高及具体原因。

### 4.2 起始演示稿（若案例要求适配，必做）

```bash
python scripts/build_deck.py extract --pptx <starting.pptx> \
  --out /app/work/starting_deck.json --media-dir /app/work/starting_media \
  --text-out /app/work/starting_text.txt
python scripts/build_deck.py inspect --pptx <starting.pptx> --out /app/work/starting_layout.json
```

`extract` 导出逐页文字、备注、图片、表格、原生图表数据和源文件 SHA-256。迁移时：
- 逐项对照起始稿，保留任务要求的科学材料、数字、图、表和备注，不只保留封面与前三页。
- `plan.figures[].src` 可引用 `starting_media` 中的原图；表格用 `plan.table` 重建为可编辑表格。
- 内嵌 chart 数据可读时（`charts[].status == "ok"`），把 `categories/series/type` 原样写入 `plan.chart`，脚本重建为可编辑原生图表。`status == "unsupported"` 时回查内嵌工作簿/原始数据；仍无法读取则标不确定，不从图中猜数。
- 起始稿与论文冲突时记录双方定位，不静默选择方便的一份。

## 5. 剖析目标模板

```bash
python scripts/build_deck.py inspect --pptx <template.pptx> \
  --out /app/output/template_report.json
```

报告包含源文件 SHA-256、页面尺寸、母版、版式、占位符几何、主题字体与主题色。建立页型到版式的映射：

- 封面：Title Slide / 标题幻灯片；
- 章节：Section Header / 节标题；
- 正文：Title and Content / 标题和内容；
- 多图对照：Two Content / 双栏；单图：Picture with Caption；
- 需要精确指定时在页计划写 `layout_hint`，脚本优先精确匹配版式名，再做包含匹配。

通用内容页不得回退到封面版式。占位符缺失时使用版式内的替代形状并在 `change_log` 记录，不得静默丢标题或正文。模板没有可用版式时保存输入与报告，标 `partial` 并说明限制。

## 6. 逐页计划 plan.json

固定页数必须同时写入 `slide_count` 并与 `slides` 数组长度一致。每页一个主张；保留封面、问题、方法、结果、局限、结论等主要页型。页数不足以覆盖时按任务书优先级取舍，并在 `uncertainty` 说明，不能悄悄缺页。

```json
{
  "case_id": "与 case.json 完全一致",
  "title": "演示题目",
  "slide_count": 7,
  "audience": "课题组",
  "duration_min": 12,
  "footer": "短页脚",
  "slides": [
    {
      "type": "results",
      "layout_hint": "Title and Content",
      "title": "页标题",
      "claim": "能被本页证据支持的一句话主张",
      "bullets": [{"level": 0, "text": "要点"}],
      "figures": [{"src": "/app/work/fig1.png", "caption": "图 1 …"}],
      "table": {"columns": ["组别", "数值"], "rows": [["A", "42"]], "caption": "表 1 …"},
      "notes": "2–4 句讲稿，先结论后依据",
      "evidence": {"source": {"kind": "figure", "ref": "Figure 1", "page": 5},
                    "anchor": "p=0.003", "uncertainty": "low"}
    }
  ]
}
```

约束：
- `bullets` 可为对象数组；`figures`、`table` 都是可编辑内容的来源，不要把文字表格截图化。
- 图文同页未指定 `figure_box` 时脚本自动上下分区；双栏版式使用另一个内容占位符。图与表同页上下分区；图/表/原生图表三类同页时自动分列。信息过多时应拆页。
- 4 张及以上图片自动两列多行；每图等比、顶部对齐。
- 一页确有多个来源时，用 `evidence_items`（数组，结构同 `evidence`）替代单个 `evidence`；每个关键数字、图表系列都应有支持来源。
- 原生图表示例：`"chart": {"type": "COLUMN_CLUSTERED", "categories": ["A","B"], "series": [{"name":"对照","values":[1.2,2.3]}], "title": "…", "caption": "图 2 …"}`。`type` 也可用 `extract` 给出的 `type_name`。
- `claim` 不得超出证据强度。图号尽量沿用原文；重编号时在 evidence 中写映射。
- 讲稿必须适合规定时长；脚本会把每条 `[证据] ref — anchor` 加入该页备注。

## 7. 构建与格式规则

```bash
python scripts/build_deck.py build --template <template.pptx> \
  --plan /app/work/plan.json --out /app/output/deck.pptx \
  --evidence /app/output/evidence_map.json
```

构建规则：
- 用目标模板 `slide_layout` 建页并写入占位符；`evidence_map.json` 记录每页实际版式、选择依据、模板哈希、图片源/嵌入哈希和表格/图表数据哈希。
- 封面标题 28–36pt；页标题 20–28pt；正文一级 16–20pt、二级 14–16pt；图注 10–12pt；新增页脚/页码 10pt。
- 正文 <14pt、图注 <10pt、来源 <8pt 绝不允许。混排宽度估算区分 CJK 与西文，达到下限仍溢出时写 `residual_overflow`，由你精简或拆页后重建。
- 图片始终等比；图片占位符会重置裁切，保留完整坐标轴与图例；多图水平居中、顶部对齐。
- `table` 生成真实 PowerPoint 表格，表格文字默认 12pt、不得小于 10pt；`chart` 用真实数据重建为可编辑图表。
- 脚本失败时读报错并修复输入；同一策略失败两次后换方法，不反复重试。

## 8. 导出 PDF/PNG 与渲染核验

```bash
python scripts/render_check.py --pptx /app/output/deck.pptx \
  --out-dir /app/output --work /app/work --plan /app/work/plan.json
```

等价手工命令：

```bash
soffice --headless --convert-to pdf --outdir /app/output /app/output/deck.pptx
pdftoppm -png -r 150 /app/output/deck.pdf /app/output/slide
pdftotext -layout /app/output/deck.pdf /app/work/deck.pdf.txt
```

检查：
- PDF 页数等于 pptx 页数，`slide-*.png` 齐全且非空白；
- 每页标题在 PDF 文本中出现（核心检查按整册文本定位）；`title_on_matching_page`、`slide_text_fidelity`、`pdf_page_count` 作为警告，提示逐页核对显示文本是否在对应页出现；
- 逐页 PNG 目检文字溢出、图像缺失、图例可读性、页脚页码和整册一致性；
- `fc-list`、`pdffonts` 与模板字体比对，记录回退，不硬编码不存在的字体。

`render_report.json` 的 `core_pass` 只覆盖文件/导出/渲染/整册标题检查；字体风险和逐页文本核对单列，不自动把整册判失败。LibreOffice 不可用时核心导出检查应失败，状态如实写 `partial`，不能用模拟图冒充真实预览。

## 9. 结构、证据与契约审计

先按 §10 写草稿 `result.json`，再运行：

```bash
python scripts/audit_deck.py --pptx /app/output/deck.pptx \
  --plan /app/work/plan.json --evidence /app/output/evidence_map.json \
  --case /input/case.json --result /app/output/result.json \
  --source-text /app/work/paper.txt --out /app/output/audit_report.json
```

起始稿适配可重复传入 `--source-text /app/work/starting_text.txt`。审计包括：

- 核心检查：固定页数、pptx 可读性、实际版式属于目标模板、内容页未误用封面、模板哈希、字号下限、形状越界、图片缺失与成品图片比例/裁切、表格构建失败、`result.json` 的 `case_id` 与原始 `output_contract` 字段；
- 警告检查：图片源/嵌入哈希、表格与原生图表数据哈希、讲稿与证据、多来源锚点、关键数字是否能于原文定位、主要页型覆盖、变更记录中未解决的溢出。

`core_pass=false` 必须回修或标 `partial`；警告也要逐项解决或写明可接受理由。审计通过不认证科学质量，仍须对照源材料复核关键数字和图表。

## 10. 最终产物与 result.json

`/app/output` 至少包含：

- `deck.pptx`、`deck.pdf`、`slide-*.png`；
- `evidence_map.json`、`template_report.json`、`render_report.json`、`audit_report.json`；
- `result.json`。

**逐字段读取原始 `output_contract` 并填写，不得按字段名猜值，不得用自动生成的 `null` 代替可读结果。** 能从真实产物得到的路径、页数、状态必须填实际值；无法提供的字段填 `null`，同时在 `uncertainty` 说明原因。保留契约原有字段，再补充：

```json
{
  "case_id": "与输入完全一致",
  "status": "success | partial | failed",
  "artifacts": {"pptx": "/app/output/deck.pptx", "pdf": "/app/output/deck.pdf",
                 "previews": ["/app/output/slide-1.png"], "evidence": "/app/output/evidence_map.json"},
  "slide_count": 7,
  "page_plan": [],
  "evidence_map": [],
  "template_usage": {},
  "rendering": {},
  "change_log": [],
  "sources": [],
  "uncertainty": {}
}
```

状态：
- `success`：契约字段完整，主要页型齐全，真实导出和核心审计通过，警告已解决或有依据地说明；
- `partial`：存在可打开产物，但有明确的材料缺失、未解决检查或未完成页；
- `failed`：无法生成可打开的 pptx。

材料缺失、无法判断、运行失败分别记录。`sources` 写实际路径与哈希；`change_log` 写动作、原因、影响页，不编造版本或分数。

## 11. 提交前逐项自检

- [ ] 实际听众、时长、语言、固定页数与任务书一致。
- [ ] 起始稿要求适配时，其全部必需文字、图、表、数字和备注均已迁移。
- [ ] 每页实际版式属于目标模板，内容页未误用封面，母版/主题未被整体覆盖。
- [ ] 每个数字、图号、结论都有原文锚点和页码；图表与数据对应。
- [ ] 无图文重叠、拉伸、缺图、越界、低于字号下限或未说明的残余溢出。
- [ ] 封面到结论页型完整，讲稿适配时长，页脚/页码/标题位置一致。
- [ ] PDF/PNG 为真实导出，页数一致，字体替换与偏差已记录。
- [ ] `result.json` 逐字段满足原始契约，`case_id` 正确，状态与不确定性诚实。
- [ ] 第三人可按脚本、源文件、哈希和报告复跑并逐页核对。

## 12. 异常处理

| 异常 | 处置 |
|-|-|
| 起始稿图片/表格遗漏 | 重跑 `extract`，逐页对照并补入 plan |
| 模板缺版式/占位符 | 选择合适替代版式/形状，记录 change_log，不丢内容 |
| 页数不符 | 修正 plan 后重建；不得靠隐藏页或空白页凑数 |
| 文本溢出 | 精简→拆页→重渲染；字号不降破下限 |
| 字体缺失 | 选择可用回退并记录；验证 PDF 文本与版式 |
| 图源失效 | 从原 PDF/起始稿重抽取；仍缺失则标不确定 |
| 原生图表数据不可读 | 回查原始数据；否则保留原图并标高不确定性 |
| 导出失败 | 检查 soffice 与路径，保留 pptx 和日志，标 partial |
| 锚点不符 | 回查原文并修正定位/表述；不得删除不利证据 |
| 契约缺字段 | 打开 case.json 逐字段补齐，禁止猜值 |
| plan.json 过大 | 精简讲稿与要点，或分两次写入文件，避免响应截断 |

## 13. 资源

- `scripts/build_deck.py`：`inspect`、`extract`、`build`。
- `scripts/render_check.py`：真实导出与渲染核心检查。
- `scripts/audit_deck.py`：结构、证据、页数和原始契约审计。
- `reference/plan_schema.json`：plan 字段的机器可读定义。
- `reference/typography_scale.md`：字号与颜色规则。
- `reference/layout_mapping.md`：版式映射和占位符替代。
- `reference/quality_checklist.md`：逐项自查。
- `examples/minimal_call.md`：合成输入的最小调用示例，非正式案例结果。
