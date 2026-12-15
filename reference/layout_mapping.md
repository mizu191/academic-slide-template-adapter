# 页型 → 版式映射与占位符替代约定（layout mapping）

## 目标

把每页「页型」映射到目标模板的「版式（layout）」，并真实写入占位符，保证母版/主题继承真实发生。判断标准：`deck.pptx` 每页的 `layout` 字段来自模板（`build_deck.py inspect` 输出的版式名），而非默认模板或纯文本框。

## 页型 → 版式关键词（`build_deck.py` 内建匹配顺序）

| 页型 | 优先匹配版式名关键词 | 需要的关键占位符 |
|-|-|-|
| `title` | title slide / cover / 标题幻灯片 | title + subtitle |
| `section` | section header / divider / 章节 | title（居中标题） |
| `picture_caption` | picture with caption / title and picture / 图片 | title + picture |
| `two_content` | two content / comparison / 双栏 | title + body + (object/第二个 content) |
| `blank` | blank / 空白 | 无（但仍继承母版） |
| `title_only` | title only / 仅标题 | title |
| `content`（默认） | title and content / title and text / 内容 | title + body |

匹配规则：对版式名做小写包含匹配，按上表顺序取第一个命中；未命中回退到「首个含 title 占位符（idx=0 或 type=title）的版式」。

## 占位符定位（写入规则）

- **标题**：`type == PP_PLACEHOLDER.TITLE` 或 `idx == 0`。
- **正文**：`type == PP_PLACEHOLDER.BODY` 或 `idx == 1`。
- **图片**：`type == PP_PLACEHOLDER.PICTURE`；单图优先 `insert_picture` 真正填充占位符。
- **页脚/页码**：`type == PP_PLACEHOLDER.FOOTER` / `SLIDE_NUMBER`；缺失时在固定位置加文本框（仅内容页）。

## 占位符缺失的替代策略（按序）

1. 用同页其他占位符容纳（如 title 缺失则用 body 首段 + 统一大字号）。
2. 在该版式上新增形状，仍继承母版配色/字体；在 `template_report.json` 记录「页 N：占位符 X 缺失，改用替代形状 + 原因」。
3. 绝不静默改用 `add_textbox` 手画整页而丢掉主题样式；确需自定义排布时选空白版式并在其内定位。

## 母版/版式继承的自证方法（写入 template_report.json）

- `inspect` 输出模板的母版数、版式清单与占位符几何。
- `build` 输出的 `evidence_map.json` 每页记录 `layout.index` + `layout.name`。
- 复核命令：`python build_deck.py inspect --pptx /app/output/deck.pptx --out /app/work/built.json`，对比每页 `slides[].layout_index` 是否落在目标模板版式名集合内。

## 多图 / 图文混排

- 单图：优先图片占位符；无则正文区。
- 多图并排：同一行等高、间距 0.2 in，按 `min(宽约束, 高约束)` 等比缩放，不拉伸。
- 图文同页且版式无 picture 占位符：显式在 plan.json 用 `figure_box`（left_in/top_in/width_in/height_in）指定图区，避免与正文重叠；未指定时脚本记录 `figure_may_overlap_body` 警告。
