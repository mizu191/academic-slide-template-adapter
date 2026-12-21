# 页型 → 版式映射与占位符替代约定

## 目标与自证

每页必须真实使用目标模板的版式。`build_deck.py` 在 `evidence_map.json` 记录模板路径/SHA-256、每页 `layout.index`、`layout.name` 和选择依据；`audit_deck.py` 重新打开目标模板与成品，核对实际版式是否属于目标模板、是否与证据一致，以及内容页是否误用封面。

## 匹配规则

`layout_hint` 优先：先精确匹配版式名（大小写不敏感），再做包含匹配。未提供或未命中时按页型匹配：

| 页型 | 版式名关键词 | 关键占位符 |
|-|-|-|
| `title` | title slide / cover / 标题幻灯片 | title + subtitle |
| `section` | section header / divider / 章节 / 节标题 | title |
| `picture_caption` | picture with caption / title and picture / 图片 | title + picture |
| `two_content` | two content / comparison / 双栏 | title + 两个 content |
| `blank` | blank / 空白 | 无，但仍继承母版 |
| `title_only` | title only / 仅标题 | title |
| `content` 及其他内容页 | title and content / title and text / 标题和内容 | title + body |

通用内容页未命中时回退到首个真正含 `TITLE` 与 `BODY/OBJECT` 的版式，不得把封面或仅副标题的版式当作正文版式。

## 占位符定位与替代

- 标题：`TITLE`，兼容 `idx=0`；封面 `CENTER_TITLE` 由 `idx=0` 命中。
- 正文：优先 `BODY`，其次 `OBJECT`、`idx=1`。
- 图片：`PICTURE`；单图用 `insert_picture` 填充后重置四处 crop，再等比缩放，防止坐标轴/图例被裁。
- 页脚/页码：优先模板占位符；缺失时仅内容页新增 `Footer Text`/`Page Number`，10pt。

标题或正文占位符缺失时，脚本在该版式页面内创建替代形状并写 `title_placeholder_substituted` 或 `body_placeholder_substituted`。这属于显式降级，必须保留在变更记录中；不得静默丢内容，也不得全册绕开模板手画。

## 图文与多图

- 双栏版式：正文与图表分别使用两个内容占位符。
- 普通版式图文同页：未指定 `figure_box` 时，正文占内容区约 42%，图表放在下方剩余区域，写 `split_body_visual_regions`。
- 图与表同页：视觉区再上下分区并记录；信息过多应拆页。
- 多图并排：间距 0.2 in，逐图等比缩放，水平居中、顶部对齐，图号位置一致。
- 表格：`plan.table` 用 `add_table` 生成真实可编辑表格，不能用截图代替文字表格。
- 原生图表：`plan.chart` 用 `categories/series` 真实数据重建为可编辑 PowerPoint 图表，不从图片猜数。
- 4 张及以上图片自动两列多行；每图等比、顶部对齐。图/表/原生图表三类同页时自动分列。

## 起始稿迁移

`build_deck.py extract` 导出起始稿逐页文字、图片、表格、原生图表数据与备注。重排时把图片路径写入 `plan.figures`，表格数据写入 `plan.table`，可读的图表数据写入 `plan.chart`，来源页码写入 `evidence.source.page`。这样目标模板、可编辑内容与页级来源可以同时核查。

`evidence_map.json` 额外记录图片源/嵌入哈希与表格、图表数据哈希，`audit_deck.py` 会重新读取成品核对；这些核对属于警告级检查，用于发现对象被替换或数据错配，需回查后决定是否重建。
