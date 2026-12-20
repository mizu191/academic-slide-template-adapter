# 版式映射、视觉对象与占位符规则

## 模板继承自证

`build_deck.py` 在 `evidence_map.json` 记录模板路径/SHA-256、每页实际 `layout.index/name` 和选择原因。`audit_deck.py` 重新打开目标模板与成品，检查实际版式是否属于目标模板、是否与 evidence 一致，以及内容页是否误用封面。

## 版式选择

`layout_hint` 优先，先精确匹配再做大小写不敏感的包含匹配；未命中记录 `layout_hint_not_matched`。

| 页型 | 版式名关键词 | 关键占位符 |
|-|-|-|
| `title` | title slide / cover / 标题幻灯片 | title + subtitle |
| `section` | section header / divider / 章节 / 节标题 | title |
| `picture_caption` | picture with caption / title and picture / 图片 | title + picture |
| `two_content` | two content / comparison / 双栏 | title + 两个 content |
| `blank` | blank / 空白 | 无，但仍继承母版 |
| `title_only` | title only / 仅标题 | title |
| 其他内容页 | title and content / title and text / 标题和内容 | title + body |

通用内容页回退到真正含 `TITLE` 与 `BODY/OBJECT` 的版式，不得把仅有标题/副标题的封面当正文版式。

## 占位符规则

- 标题：`TITLE`，兼容 `idx=0`；封面 `CENTER_TITLE` 由 `idx=0` 命中。
- 正文：优先 `BODY`，其次 `OBJECT`、`idx=1`。
- 图片：`PICTURE`；单图用 `insert_picture` 后重置 crop，再等比缩放。
- 表格：`TABLE`；单一表格可用 `insert_table` 填充原生占位符。
- 图表：`CHART`；单一原生图表可用 `insert_chart` 填充原生占位符。
- 页脚/页码：优先模板占位符；缺失时仅内容页新增固定位置文本框。

标题或正文占位符缺失时，在页面内创建替代形状并记录 `title_placeholder_substituted` 或 `body_placeholder_substituted`。不得静默丢内容或全册绕开模板手画。

## 图片布局

- 1–3 图：默认单排，每个网格水平居中、顶部对齐。
- 4 图及以上：自动两列多行；不再把全部图片挤在一排。
- 图片保持完整宽高比，记录源文件 SHA-256、嵌入图片 SHA-256、像素尺寸、放置尺寸与有效 DPI。
- 审计独立比较实际图片比例、crop 和嵌入哈希；源图片在构建后被替换也会报告。

## 图、表、原生图表同页

视觉对象按三个组分配：`figures`、`table`、`chart`。单组独占视觉区；多组自动分列并记录 `split_visual_groups`，避免默认重叠。各组仍可通过 `box` 显式指定英寸坐标。

- 有正文时，普通内容版式先将正文限制在内容区约 42%，视觉组放在下方。
- 双栏版式优先把正文和视觉组分置两个 content 区域。
- 多组同页时不使用单一图片/表格/chart 占位符，以免其他组越界；此时新增对象仍继承目标版式。
- 自动分区只防重叠，不证明可读。对象过多、表过密或图例太小时必须拆页。

## 原生图表与表格

`chart` 使用真实 `categories` 和 `series.values`，不得从图片猜数。构建器支持 python-pptx category charts，并记录系列数据哈希；不支持的多plot/XY/复杂图表须回查原始数据或保留原图并标不确定。

`table.columns/rows` 生成可编辑 PowerPoint 表格。行比表头宽时扩展列，不截断；非法行和空表格显式报错。表格与图表数据哈希由审计重新读取成品后重算。

## 起始稿迁移

`pipeline.py bootstrap` 调用 `build_deck.py extract`，导出文字、图片、表格、原生图表和备注。`starting_text.txt` 同时包含表格行和图表系列，供锚点与数字核验。起始稿和论文冲突时须保留双方定位，不得静默选择方便的一项。
