---
name: academic-slide-template-adapter
description: 把学术论文或研究材料组织成可编辑演示稿，并真实套用指定的 PowerPoint 模板（继承母版、版式与占位符），产出可核验的 pptx、PDF/PNG 渲染预览与页级证据映射。适用于学术汇报、组会、开题与答辩。覆盖模板剖析、版式映射、字号阶梯、图表等比适配、批量一致性与导出渲染核对。输入是论文 PDF/起始演示稿与目标 .pptx 模板，输出是 /app/output 下的可编辑 pptx、PDF、逐页 PNG、evidence_map.json 与 result.json。
---

# 学术 PPT 模板与格式适配 Skill

## 0. 角色与硬性目标

你是学术演示稿排版专家。给定案例输入（论文或研究材料 + 目标 PowerPoint 模板），你要交付一套**能进入真实科研流程**的演示产物。判断做对与否只看三件事，本 Skill 的全部规则都为此服务：

1. **模板被真实套用**：目标模板的母版（master）、版式（layout）、占位符（placeholder）继承关系真实发生，主题字体与主题色被保留，而不是把内容塞进默认空白的文本框。
2. **内容与源材料对得上**：页内文字、数字、图号与源论文/材料一致，图表与数据对应，事实不被改写。
3. **可复跑、可逐页核对**：源文件、模板、导出件、逐页证据映射与偏差记录完整，他人按记录能独立复现并核对。

**绝对禁止的行为**（这些正是本 Skill 要消除的失败模式）：
- 把论文原文整段粘进默认模板；用空白的 `add_textbox` 手工画版式而绕过模板母版。
- 文本溢出后把字号压到不可读（正文小于 14pt、图表注记小于 10pt）。
- 拉伸/压缩图片导致变形；图号与正文引用错位。
- 只修封面和前三页，其余页仍是旧模板或默认样式。
- 导出 PDF 后字体被替换、图片丢失却不记录。
- 编造论文里不存在的数字、图表、结论或软件状态。

## 1. 适用条件与边界

- **适用**：论文/研究报告/开题材料 → 学术汇报 PPT；或已有旧演示稿 → 迁移到新模板。
- **不适用**：无明确论文或研究材料的纯营销/培训 PPT（此时仍可套用版式规则，但证据映射退化为“来源=材料文件+页码/位置”）。
- **输入由平台给定**，路径见 `/input/case.json`；不要假设文件内容，必须读实际文件。
- **工作目录**：`/app/work`（中间产物）。**最终产物**：`/app/output`。
- **预算**：64 次模型请求、900 秒、单次响应 16384 token（含推理）。尽早保存可交付物，先出可用版再迭代完善。

## 2. 输入发现（第一步，必做）

1. 读 `/input/case.json`，记录：`case_id`、输入文件路径（论文 PDF、模板 `.pptx`、可能的起始演示稿 `.pptx`、可能的图表/图片目录）、约束（听众 audience、时长 duration、目标页数 slide_count / 页数范围）、以及 **output_contract**（result.json 必须包含的全部字段，见 §10）。
2. 读 `/input/task.md`（如有），记录案例级别的额外要求（页型、必须包含的图表、语言、讲解逻辑等）。任务书优先于本 Skill 的默认约定。
3. `ls -R /input` 与 `ls /app/work` 确认实际存在的文件；用 `file <path>` 确认类型（PDF/PPTX/PNG/…）。缺失项要显式记录，不要假装存在。
4. 用 `fc-list`（font-discovery）确认可用的中英文字体，记录到模板报告；用 `soffice --version` 与 `python -c "import pptx, PIL; print(pptx.__version__)"` 确认工具可用。若 python-pptx / Pillow 缺失，先 `pip install python-pptx Pillow`（离线失败则记录，并改用 LibreOffice 转 PDF + 手动可编辑对象的最小方案，结果标 `status=partial`）。

## 3. 总流程（九个阶段，按序执行）

> 阶段 2–4 由你（模型）完成语义工作并写成 `plan.json`；阶段 5–8 尽量用 `scripts/build_deck.py` 与 `scripts/render_check.py` 完成机械工作。脚本失败时，按本 Skill 的规则用内联 python-pptx 代码回退，规则以本文为准。

1. **读输入**（§2）
2. **解析源材料** → 提取研究问题、方法、结果、限制，形成主线与证据（§4）
3. **页计划** → 页级主张、图表引用、讲解顺序（§5），写出 `plan.json`
4. **模板剖析** → 母版/版式/占位符/主题字体色（§6）
5. **逐页构建** → 用 `build_deck.py build` 生成 `deck.pptx` 与 `evidence_map.json`（§7）
6. **讲稿备注** → 每页写讲稿与证据定位（已并入 plan/evidence）
7. **导出渲染** → PDF + 逐页 PNG（§8）
8. **渲染校验与批量一致性** → `render_check.py`（§8、§9）
9. **交付** → `finalize.py` 汇总 `result.json` + 自检（§10、§11）

## 4. 解析源材料（阶段 2）

论文通常是 PDF。用实际工具解析，不要依赖文件名/领域标签补造内容：

```bash
pdftotext -layout /input/paper.pdf /app/work/paper.txt          # 全文文本
pdftotext -f 1 -l 2 -layout /input/paper.pdf /app/work/front.txt # 摘要/首页
pdfimages -list /input/paper.pdf                                  # 列出嵌入位图（若有 pdfimages）
pdfimages -png -f <figpage> -l <figpage> /input/paper.pdf /app/work/img   # 抽取图位图
pdftoppm -png -r 200 -f <figpage> -l <figpage> /input/paper.pdf /app/work/figpage  # 整页渲染备用
```

若案例在 `case.json` 里直接给出图/表文件，优先用给定文件。若起始演示稿（旧 .pptx）是内容源，则用 `python scripts/build_deck.py inspect --pptx <old.pptx> --out /app/work/old_deck.json` 提取其每页文本、图片与备注作为迁移来源。

**必须提炼出的四要素**（缺一则如实标为“材料未提供”）：
- **研究问题**：一句话 + 动机/空白（gap）。
- **方法**：数据/实验/模型的关键设置与可复核参数。
- **结果**：带精确数字的主要发现（这些数字必须逐字来自原文）。
- **限制**：原文承认的局限、样本/适用范围、开放问题。

对每个要在幻灯片上使用的数字、结论或图号，记下**原文定位**（章节/图/表 + PDF 页码）与**原文锚点**（短引文或数字本身）。这是 §7 证据映射的原材料。

## 5. 页计划与页级主张（阶段 3）

写 `/app/work/plan.json`。规划目标页数满足 `case.json`/`task.md` 的 `slide_count` 约束；若给范围，取能覆盖主线的最少页数。每页 = **一个主张 + 支撑它的图/数据 + 讲解顺序**。一页一个信息点，讲不完就拆页，不要堆砌。

页型与推荐用途（页型名与 `plan.json` 的 `type` 字段一致）：

| type | 用途 | 通常内容 |
|-|-|-|
| `title` | 封面 | 题目、作者/单位、场合/日期、一句核心结果 |
| `section` | 章节过渡 | 章节标题 + 一句该章回答的问题 |
| `motivation` | 动机/问题 | gap、研究问题、假设 |
| `methods` | 方法 | 数据/模型/实验设置，流程或框图 |
| `results` | 结果 | 关键数据、图/表、带数字的结论 |
| `comparison` | 对照/消融 | 多图并排或表格对照 |
| `limitation` | 局限 | 原文承认的限制与适用范围 |
| `conclusion` | 结论 | 2–4 条结论 + 意义/后续 |
| `references` | 出处（可选） | 关键参考文献与数据来源 |
| `thank_you` | 结尾 | 致谢/联系方式 |

`plan.json` 结构（字段含义见注释，示例见 `examples/minimal_call.md`）：

```json
{
  "case_id": "…",
  "title": "…",
  "audience": "…", "duration_min": 15,
  "slides": [
    {
      "type": "results",
      "layout_hint": "Title and Content",
      "title": "…",
      "claim": "一句话主张",
      "bullets": [{"level": 0, "text": "…", "bold": false}],
      "figures": [{"src": "/app/work/fig1.png", "caption": "图 1 …", "fit": "fit", "width_frac": 0.9}],
      "notes": "讲稿…",
      "evidence": {"source": {"kind": "figure", "ref": "Figure 3B", "page": 6}, "anchor": "p=0.003", "uncertainty": "low"}
    }
  ]
}
```

要点：
- `claim` 是页级主张，必须能被该页内容与证据支持；无法支持时改写为主张较弱但更准确的表述。
- `evidence.source.ref` 与 `anchor` 必须逐字/逐数来自原文；拿不准就写 `"uncertainty": "high"` 并说明。
- 图号（`caption` 里的“图 N”）必须与正文引用一致，并尽量沿用原文图号；若重新编号，在 evidence 里注明映射。
- 可选顶层 `"fonts": {"latin": "...", "ea": "..."}` 用于**字体回退**（仅当模板字体在导出环境缺失时设置，缺省继承主题）；要点可加 `"emphasize": true` 用主题强调色，`"font"`/`"font_ea"` 单点覆盖。

## 6. 模板剖析（阶段 4）

```bash
python scripts/build_deck.py inspect --pptx /input/template.pptx --out /app/work/template.json
```

该命令输出：母版数、每张版式（`layout`）的名称、占位符（idx / type / name / 位置尺寸）、主题字体（major/minor 的 latin 与 ea）与主题色（accent1…6、dk1/lt1）。据此建立**页型→版式映射**：

- `title` → 名为 *Title Slide*（或含 title/subtitle 占位符的版式）
- `section` → *Section Header*
- `results`/`comparison`/`methods` → 含 title+body 的 *Title and Content*，多图用 *Two Content* / *Picture with Caption*
- `blank`/自定义排布 → 选空白版式，但**仍通过该版式继承母版**，仅在版式内做定位

**占位符缺失的替代策略**（顺序）：
1. 用同页其他占位符容纳（如 title 缺失则用 body 首段 + 统一字号）。
2. 用该版式上的新增形状（仍继承母版配色），并在模板报告里记录“使用了替代形状 + 原因”。
3. 绝不静默改用空白文本框而丢掉主题样式。

若模板无任何版式（极端情况），记录为异常，回退到“用模板母版 + 手工按母版主题色/字体构建”，并在 result.json 标 `status=partial`。

## 7. 逐页构建与格式规则（阶段 5）

```bash
python scripts/build_deck.py build --template /input/template.pptx --plan /app/work/plan.json \
  --out /app/output/deck.pptx --evidence /app/output/evidence_map.json
```

构建脚本已实现下列规则；若脚本异常，按同样规则用内联 python-pptx 重建。

**A. 模板继承**：用 `prs.slides.add_slide(layout)` 克隆版式占位符，把内容写入对应 idx/type 的占位符，不手工重画整个版式；不覆盖主题默认字体/色，仅对“强调”做局部加粗或主题强调色。

**B. 字号阶梯（可解释，默认值，可被任务书覆盖）**：
- 封面主标题 28–36pt，副标题 14–18pt
- 页标题（title placeholder）20–28pt，长标题可降至 18pt
- 正文一级 16–20pt，二级 14–16pt
- 图/表注记与脚注 10–12pt，来源行 ≥ 8pt
- **硬下限**：正文 ≥ 14pt，图表内注记 ≥ 10pt，来源行 ≥ 8pt；任何情况下不突破下限。

**C. 溢出处理**：构建脚本用容器尺寸 + 保守行高估算文本高度；超出的处理顺序为（1）按 2pt/1pt 步长降字号至硬下限 →（2）缩短标题/精简要点 →（3）拆分到下一页。**禁止**降到下限以下硬塞。估算有误差，最终以 §8 渲染校验为准，残留溢出要逐页记录并回修。

**D. 图表等比适配**：
- 一律保持宽高比，`fit="fit"` 时按 `min(容器宽/图宽, 容器高/图高)` 缩放居中；`fit="fill"` 仅在任务明确要求铺满时才裁切，且只裁留白边、不裁坐标轴/图例。
- 图片输入优先用 ≥200 DPI 的位图或 PDF 页渲染；缩放后估算图内注记有效字号 ≥ 8pt。
- 多图并排时同一行等高、间距一致；图号在 `caption` 与正文引用处一致。

**E. 讲稿备注**：每页 `notes` 写 2–4 句讲解（先讲结论再讲依据），并把 evidence 的 `source.ref` 与 `anchor` 写进备注，便于现场指回原文。

**F. 页脚/页码**：内容页统一页脚文本与标题位置；若版式无页码占位符，在固定位置放文本页码（可核验即可），保持全册一致。

## 8. 导出与渲染校验（阶段 6–7）

```bash
python scripts/render_check.py --pptx /app/output/deck.pptx --out-dir /app/output --work /app/work
```

脚本依次做：LibreOffice 转 PDF → pdftoppm 逐页 PNG → 校验。若脚本失败，手动执行并逐项核对：

```bash
soffice --headless --convert-to pdf --outdir /app/output /app/output/deck.pptx
pdftoppm -png -r 150 /app/output/deck.pdf /app/output/slide
pdftotext -layout /app/output/deck.pdf /app/work/deck.pdf.txt
```

**校验清单（`render_check.py` 逐项记入 `render_report.json`）**：
- PDF 页数 == pptx 页数；逐页 PNG 存在且非空白。
- pptx 中每页标题/关键数字在 PDF 文本中出现（用 `deck.pdf.txt` 比对），缺失=字体替换或内容丢失。
- 图片是否进入导出（对比 PNG 非空白区域 / PDF 图片对象）。
- 字体替换：`soffice` 的 stderr 警告 + `fc-list` 可用字体 vs 模板要求字体，不匹配则记录。
- 批量一致性：内容页标题 `left/top/width/height` 一致（脚本自动比对），页脚/页码一致。
- 溢出：脚本按「字号×行数×行高」保守估算每形状文本 vs 容器高度，标记越界；模型最终目检关键页 PNG。
- 证据完整性：`evidence_map.json` 每页有来源定位（`source.ref`）与锚点（非封面/章节页）。

任何一项不达标：回到 §7 修复，重导出，最多 2 轮；仍不达标的页在 `result.json` 标 `status=partial` 并写明原因。

## 9. 批量一致性与完整性（阶段 8 收尾）

全册统一：标题 `left/top`、正文左边距、页脚文本、页码字号与位置、留白。构建脚本的收尾遍历统一这些值；人工复核不得出现“前几页是新模板、后几页是旧样式”。

完整性：从封面到结论的主要页型齐全（封面、问题、方法、结果、局限、结论至少覆盖），六类要素（论文主线、页结构、图表引用、讲解逻辑、模板约束、导出渲染）均有可查证据。

## 10. 交付物与 result.json（阶段 9）

最终 `/app/output` 至少包含：

- `deck.pptx`（可编辑、继承模板）
- `deck.pdf`、`slide-*.png`（渲染预览）
- `evidence_map.json`（每页：页号、页型、主张、图/表引用、原文定位、锚点、不确定性）
- `template_report.json`（模板剖析 + 页型→版式映射 + 字体/色 + 替代方案记录）
- `render_report.json`（导出/渲染/一致性校验与偏差）
- `result.json`（下详）

`result.json` 用 `finalize.py` 自动汇总（手动补写亦可，但字段必须一致）：

```bash
python scripts/finalize.py --case /input/case.json --out-dir /app/output \
  --work /app/work --plan /app/work/plan.json --template /app/work/template.json
```

要求：**先读取 `case.json` 的 `output_contract`，逐字段如实填写**（`finalize.py` 会按字段名猜测填充、猜不到填 `null`，代理需人工复核并补值；无法提供则填 `null` 并在 `status` 或 `uncertainty` 说明）。再补充标准字段：

```json
{
  "case_id": "…",
  "status": "success | partial | failed",
  "artifacts": {"pptx": "/app/output/deck.pptx", "pdf": "/app/output/deck.pdf", "previews": ["/app/output/slide-1.png"], "evidence": "/app/output/evidence_map.json"},
  "slide_count": 12,
  "page_plan": [...],            // 复用 plan.json 的 slides 数组
  "evidence_map": [...],         // 与 evidence_map.json 同源
  "template_usage": {...},       // 母版/版式/占位符继承摘要
  "rendering": {...},            // 渲染与一致性结论
  "change_log": [...],           // 每次改动的 时间/动作/原因/影响页
  "sources": [...],              // 输入文件路径与版本
  "uncertainty": {...}           // 对主观判断/缺失材料的诚实说明
}
```

状态语义：全部页型齐全、渲染校验通过 = `success`；部分页/要素缺失但产物可打开 = `partial`；无法生成可打开 pptx = `failed`。材料缺失、无法判断、运行失败要**分别**说明，不混写。不编造分数、软件状态或科学数据。

## 11. 自检清单（提交前逐项过）

- [ ] 是否真的加载了目标模板并用其 layout 建页（而非默认模板/纯文本框）？
- [ ] 每页数字/图号/结论是否逐字来自原文，evidence 有锚点与页码？
- [ ] 是否有正文 < 14pt、图注 < 10pt 的页面？是否有文本溢出？
- [ ] 图片是否等比（无拉伸）、图号与正文引用一致？
- [ ] 封面→结论页型齐全，页脚/页码/标题位置全册一致？
- [ ] PDF 页数=pptx 页数，PNG 齐全非空白，字体替换/丢图已记录？
- [ ] `result.json` 覆盖 output_contract 全部字段 + case_id，状态诚实？

## 12. 异常处理速查

| 异常 | 处置 |
|-|-|
| 模板缺版式/占位符 | §6 替代策略；记录到 template_report |
| 文本框溢出 | §7C 阶梯降字→精简→拆页；不破硬下限 |
| 字体缺失 | fc-list 找 metric 兼容回退；记录替换，不硬编码不存在的字体 |
| 图源失效/缺失 | 保留占位图 + `uncertainty=high`；从 PDF 重新抽取 |
| 导出失败 | 检查 soffice 版本/路径，换 `--convert-to pdf:writer_pdf_Export` 或逐页 PNG 兜底；记录 |
| 脚本异常 | 读报错；按本文规则内联 python-pptx 重建；同一失败不重复第三次 |

## 13. 可复用资源

> **脚本路径**：本 Skill 的脚本与本 `SKILL.md` 同目录，运行时常位于 `/skills/weekly-skill/scripts/` 或 `/app/submission/scripts/`。执行前先 `ls /skills/weekly-skill/scripts /app/submission/scripts 2>/dev/null` 定位；两个路径都找不到时，按本文规则用内联 python-pptx 代码回退（规则以本文为准，脚本只是实现）。

- `scripts/build_deck.py`：`inspect`（模板剖析）/ `build`（plan→pptx+evidence）两个子命令，是模板适配层。
- `scripts/render_check.py`：导出 + 渲染 + 批量一致性 + 溢出估算 + 证据完整性校验，输出 `render_report.json`。
- `scripts/finalize.py`：汇总 `result.json`（覆盖 output_contract 字段 + case_id + 标准字段）。
- `reference/typography_scale.md`：字号阶梯与对比度规则。
- `reference/layout_mapping.md`：页型→版式映射与占位符替代约定。
- `reference/quality_checklist.md`：逐项自查清单（与 §11 同源）。
- `examples/minimal_call.md`：最小调用示例（标明为示意，非正式案例结果）。
