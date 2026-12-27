# 使用指南

## 工作流程

1. 模型调用 `ppt_init` 初始化 `decks/<deck>/`，再通过 `ppt_apply` 批量添加页面与元素。
2. 每次 `ppt_apply` 成功后，自动重建 `out/deck.pptx`、`out/review.html` 与 `out/build.json`。
3. 需要检查视觉效果时，调用 `ppt_snapshot` 生成单页 PNG，再用 `read` 工具查看图片。
4. 开发者在评审页点选元素或子目标写批注，批注保存在 `decks/<deck>/annotations.json`。
5. 模型用 `ppt_annotations` 读取批注，一次 `ppt_apply` 批量修改，再 `resolve` 已处理的批注。

产物目录：

```text
decks/<deck>/
├── deck.json          # Deck Spec（唯一真源）
├── annotations.json   # 批注队列
└── out/
    ├── deck.pptx      # 原生可编辑 PPTX
    ├── deck.pdf       # 可选，需要 LibreOffice
    ├── review.html    # 自包含静态评审页
    ├── build.json     # { revision, builtAt, pluginVersion, slideCount, elementCount }
    └── snapshots/     # ppt_snapshot 生成的单页 PNG
```

`out/` 下的文件由 `deck.json` 编译生成；更新内容请修改 `deck.json` 或通过评审页批注。

## 工具

工具命名空间为 `ppt`：

| 工具 | 作用 |
|---|---|
| `ppt_init` | 初始化 deck 工作区（`deck.json`、`annotations.json`、`out/`）。默认 deck 名 `main`；`overwrite: true` 可重置已有 deck。 |
| `ppt_inspect` | 紧凑读取 deck：每页元素 id/type/role、坐标、文本/数据摘要、样式要点与未解决批注数；支持 `slide`、`element`、`query` 过滤。 |
| `ppt_apply` | 批量编辑：一次提交一组 ops，原子校验并应用，随后自动重建 PPTX 与评审页。支持 `dryRun`、`pdf`。 |
| `ppt_snapshot` | 把指定一页渲染为 PNG（默认 1920×1080，`scale` 0.5–3），返回路径供 `read` 查看。 |
| `ppt_render` | 从当前 `deck.json` 重建输出；`pdf: true` 时在可用情况下生成 `out/deck.pdf`。 |
| `ppt_annotations` | 管理批注：`list`、`add`、`reply`、`resolve`、`delete`。 |

## `ppt_apply` 的 ops

坐标单位为英寸，画布为 13.333 × 7.5（16:9）；颜色可写 `RRGGBB` 或主题 token（`bg`、`fg`、`muted`、`accent`、`accent2`、`accent3`、`card`、`border`）。

| op | 参数与说明 |
|---|---|
| `add` | `{ slide, element }`：在指定页添加完整元素 |
| `remove` | `{ id }`：删除元素 |
| `set_text` | `{ id, text }`：文本内容，字符串或字符串数组 |
| `set_geometry` | `{ id, x?, y?, w?, h? }`：位置与尺寸 |
| `set_style` | `{ id \| ids \| selector, set }`：目标方式三选一；`selector` 支持 `{ slide?, type?, role? }` |
| `set_data` | `{ id, rows?/colW?/rowH? }`（表格）或 `{ labels?/values?/seriesName? }`（图表） |
| `set_chart_point` | `{ id, index, value?, label? }`：修改图表单个数据点（`index` 从 0 开始） |
| `set_table_cell` | `{ id, row, col, text }`：修改表格单个单元格（表头行为 0） |
| `set_notes` | `{ slide, notes }`：演讲者备注 |
| `set_slide` | `{ slide, background?, notes? }`：`background` 为颜色值或 `null`（恢复主题背景） |
| `move_element` | `{ id, index }`：调整图层顺序（0 = 最底层） |
| `set_theme` | `{ set: { token: "RRGGBB" \| font: "Font Name" } }`：修改主题 token |
| `add_slide` | `{ slide: { id, elements?, notes?, background? }, index? }`：添加页面 |
| `remove_slide` | `{ slide }`：删除页面 |
| `move_slide` | `{ slide, index }`：移动页面到指定位置（从 0 开始） |

`set_style` 的 `set` 字段按元素类型：

- `text`：`fontSize`、`bold`、`italic`、`underline`、`color`、`align`、`valign`、`bullet`、`margin`、`fontFace`、`lineSpacing`、`lineSpacingMultiple`、`paraSpaceBefore`、`paraSpaceAfter`
- `rect`：`fill`、`line`、`lineWidth`、`transparency`
- `table`：`fontSize`、`color`、`fill`、`headerFill`、`headerColor`
- `chart`：`chartType`、`seriesName`、`showLegend`、`showValue`、`showPercent`、`showCategoryName`、`showSeriesName`、`chartColors`、`legendFontSize`、`dataLabelFontSize`、`legendColor`、`dataLabelColor`
- `image`：`alt`

示例：

```jsonc
[
  { "op": "add_slide", "slide": { "id": "s01", "notes": "开场", "elements": [] } },
  { "op": "add", "slide": "s01", "element": { "id": "s01.title", "type": "text", "role": "title", "x": 0.9, "y": 2.2, "w": 11.5, "h": 1.0, "text": "年度技术路线图", "fontSize": 40, "bold": true } },
  { "op": "set_style", "selector": { "type": "text", "role": "title" }, "set": { "fontSize": 34 } },
  { "op": "set_chart_point", "id": "s02.chart", "index": 1, "value": 25, "label": "编辑" },
  { "op": "set_slide", "slide": "s01", "background": "0F172A" }
]
```

- 一批 ops 要么全部成功，要么报错且不写盘，错误会定位到 `ops[i]`。
- 图层顺序等于 `elements` 数组顺序，背景矩形应放在前景文字之前。
- `set_chart_point` / `set_table_cell` 与评审页子目标 `part` 对应：`value:1` / `label:1` → `index: 1`，`cell:2,1` → `row: 2, col: 1`。

## Deck Spec

公共字段：`id`（全局唯一）、`type`、`role?`、`x`、`y`、`w`、`h`。

| type | 主要字段 |
|---|---|
| `text` | `text`（字符串或字符串数组，每项一行）；`fontSize`、`bold`、`italic`、`underline`、`color`、`align`、`valign`、`bullet`、`margin`、`fontFace`；行距 `lineSpacing`(pt) 或 `lineSpacingMultiple`（二选一）；段间距 `paraSpaceBefore` / `paraSpaceAfter`(pt) |
| `rect` | `fill`、`line`、`lineWidth`、`transparency` |
| `table` | `rows`（第一行为表头）、`colW`、`rowH`、`fontSize`、`color`、`fill`、`headerFill`、`headerColor` |
| `chart` | `chartType`（`bar` / `line` / `pie`）、`labels`、`values`；`seriesName`、`showLegend`、`showValue`、`showPercent`、`showCategoryName`、`showSeriesName`、`chartColors`、`legendFontSize`、`dataLabelFontSize`、`legendColor`、`dataLabelColor` |
| `image` | `path`（相对 deck 目录的路径，正斜杠）或 `data`（`data:image/...`）；`alt` |

默认主题：`bg=FFFFFF`、`fg=0F172A`、`muted=64748B`、`accent=2563EB`、`accent2=10B981`、`accent3=F59E0B`、`card=F1F5F9`、`border=CBD5E1`、`font=Microsoft YaHei`。

图表参数补充：

- `showValue`：柱状/折线图默认显示数据点数值；饼图默认关闭数值、显示百分比。
- `showPercent`：饼图扇区百分比，默认开启；可关闭。
- `showCategoryName` / `showSeriesName`：数据标签是否显示类别 / 系列名（默认关闭；`showCategoryName` 仅对饼图生效）。
- `chartColors`：默认 `accent, accent2, accent3, muted`；单系列柱状图逐柱取色，折线图使用首色，饼图逐扇区取色。
- `legendFontSize` / `dataLabelFontSize`：单位 pt，默认 10；`legendColor` / `dataLabelColor`：默认 `fg`。
- 柱状图与折线图的数值轴由插件按数据统一计算刻度（如 `0..20`、步长 5），并同时写入 PPTX 与预览。

## 单页截图

`ppt_snapshot({ slide: "s02", scale: 1.5 })` 将指定页从 `deck.json` 渲染为 PNG：

- 默认 `scale=1.5` → 1920×1080；`scale=1` → 1280×720；范围 0.5–3；
- 输出路径：`decks/<deck>/out/snapshots/<slide>.png`；
- 返回路径后，用 OpenCode 的 `read` 工具读取该 PNG 即可在模型侧查看图片；
- 截图由 SVG + resvg 生成，不依赖 LibreOffice、Chromium 或 Python。

## 预览与导出一致性

- 每次 `ppt_apply` / `build` 都会从 `deck.json` 重新生成 `deck.pptx`、`review.html` 与 `build.json`。
- `build.json` 记录当前 `deck.json` 的 10 位 revision；同一 revision 写入 PPTX subject 元数据与评审页顶栏（`rev <10hex> · 与 PPTX 同步`）。
- 若 `deck.json` 已更新但尚未重新编译，评审页顶栏显示红色“已过期”并出现警告条，重新 `ppt_apply` 或 `build` 后恢复同步。
- 配色、数据标签、图例/标签字号颜色、文本行距段距、数值坐标轴与分类标签由同一套参数与算法生成，预览与导出 PPTX 保持一致。
