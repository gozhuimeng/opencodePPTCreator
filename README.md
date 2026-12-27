# @zephyr.m/opencode-ppt-creator

OpenCode V2 插件：用结构化的 `deck.json` 创建、编辑和评审**原生可编辑**的 PowerPoint（`.pptx`）。

- 模型通过 6 个原生工具批量建稿、改稿，并截取单页 PNG 做视觉检查。
- 开发者在本地评审页点选元素（精确到图表数据点、图例、表格单元格）写批注。
- 模型读取批注后一次批量落实，自动重新生成 `deck.pptx` 与 `review.html`。
- 文本、矩形、表格、图表（柱状/折线/饼图）、图片均为 PowerPoint 原生对象，对象名就是元素 ID。

---

## 环境要求

- OpenCode `>=2.0.20 <3.0.0`（已在 `2.6.7` 验证）
- Node.js `>=20`
- 安装依赖时不要使用 `--omit=optional`（`@resvg/resvg-js` 需要安装对应平台的预编译二进制）
- 可选：`soffice` / `libreoffice`，仅 `pdf: true` 或 `build --pdf` 导出 PDF 时使用

---

## 安装

### 在 OpenCode 中使用

在 OpenCode 项目的 `opencode.json(c)` 中加入插件：

```jsonc
{
  "$schema": "https://opencode.ai/config.json",
  "plugins": ["@zephyr.m/opencode-ppt-creator"]
}
```

插件 id 为 `opencode-ppt-creator`，工具命名空间为 `ppt`。

> 本地开发时也可以把 `plugins` 写成插件目录的绝对路径；修改源码后执行 `npm run build`，并重启 OpenCode 或重载会话以加载新的工具定义。

### 评审页 CLI

包内提供 `opencode-ppt` 命令，可用 `npx` 直接运行：

```bash
npx -y -p @zephyr.m/opencode-ppt-creator opencode-ppt review --base <项目目录> --deck main
```

或安装后运行：

```bash
opencode-ppt review --base <项目目录> --deck main
```

---

## 快速开始

1. 在 OpenCode 中对模型说：

   > 用 ppt 工具做一份 5 页的项目汇报：先 `ppt_init`，用 `ppt_apply` 批量添加页面，完成后用 `ppt_snapshot` 截图并读取图片检查效果。

2. 模型会在项目目录生成：

   ```text
   decks/main/
   ├── deck.json          # Deck Spec（唯一真源）
   ├── annotations.json   # 批注队列
   └── out/
       ├── deck.pptx      # 原生可编辑 PPTX
       ├── review.html    # 静态评审页（自包含）
       ├── build.json     # 构建信息（revision、builtAt 等）
       └── snapshots/     # ppt_snapshot 生成的单页 PNG
   ```

3. 启动评审页，在浏览器打开终端输出的地址（默认 `http://127.0.0.1:4173/`）。点击元素或子目标，填写修改说明，提交即可写入 `annotations.json`。
4. 回到 OpenCode 让模型处理批注，例如：

   > 读取未解决的批注，一次性用 `ppt_apply` 修改，完成后 resolve 已处理的批注，并用 `ppt_snapshot` 复查。

5. 直接打开 `decks/main/out/deck.pptx` 查看或继续编辑。

---

## 工具（命名空间 `ppt`）

| 工具 | 作用 |
|---|---|
| `ppt_init` | 初始化 deck 工作区（`deck.json`、`annotations.json`、`out/`）。默认 deck 名 `main`；`overwrite: true` 可重置已有 deck。 |
| `ppt_inspect` | 紧凑读取 deck 摘要：页面、元素 id/type/role、坐标、文本/数据摘要、样式要点、未解决批注数。可用 `slide`、`element`、`query` 过滤。 |
| `ppt_apply` | **批量编辑入口**：一次提交一组 ops，原子校验并应用，随后自动重建 `out/deck.pptx` 与 `out/review.html`。支持 `dryRun`、`pdf`。 |
| `ppt_snapshot` | 把指定一页渲染为 PNG（默认 1920×1080，`scale` 0.5–3），返回路径；模型随后用 `read` 工具查看图片。 |
| `ppt_render` | 从当前 `deck.json` / `annotations.json` 重建输出；`pdf: true` 时在可用情况下生成 `out/deck.pdf`。 |
| `ppt_annotations` | 管理批注队列：`list`（默认未解决）、`add`、`reply`、`resolve`、`delete`。 |

### `ppt_apply` 的 ops

所有修改在单位英寸的 16:9 画布（13.333 × 7.5）上描述，颜色可写 `RRGGBB` 或主题 token（`bg`、`fg`、`muted`、`accent`、`accent2`、`accent3`、`card`、`border`）。

```jsonc
[
  { "op": "add_slide", "slide": { "id": "s01", "notes": "开场", "elements": [/* ... */] } },
  { "op": "add", "slide": "s01", "element": { "id": "s01.title", "type": "text", "role": "title", "x": 0.9, "y": 2.2, "w": 11.5, "h": 1.0, "text": "年度技术路线图", "fontSize": 40, "bold": true } },
  { "op": "remove", "id": "s01.old" },
  { "op": "set_text", "id": "s02.kpi1", "text": "47%" },
  { "op": "set_geometry", "id": "s02.kpi1.label", "x": 7.6, "y": 2.44, "w": 2.1, "h": 0.4 },
  { "op": "set_style", "selector": { "type": "text", "role": "title" }, "set": { "fontSize": 34 } },
  { "op": "set_data", "id": "s02.chart", "labels": ["Q1", "Q2"], "values": [12, 20] },
  { "op": "set_chart_point", "id": "s02.chart", "index": 1, "value": 25, "label": "编辑" },
  { "op": "set_table_cell", "id": "s02.table", "row": 2, "col": 1, "text": "流程自动化" },
  { "op": "set_slide", "slide": "s01", "background": "0F172A", "notes": "深色封面" },
  { "op": "move_element", "id": "s01.title", "index": 3 },
  { "op": "set_theme", "set": { "accent": "DC2626", "font": "Microsoft YaHei" } },
  { "op": "move_slide", "slide": "s02", "index": 0 },
  { "op": "remove_slide", "slide": "s03" }
]
```

| op | 说明 |
|---|---|
| `add` / `remove` | 在指定页添加完整元素 / 删除元素 |
| `set_text` | 修改文本内容（字符串或字符串数组） |
| `set_geometry` | 修改 `x` / `y` / `w` / `h`（英寸） |
| `set_style` | 改样式；目标方式 `id` / `ids` / `selector` 必须且只能提供一个 |
| `set_data` | 整组替换表格 `rows/colW/rowH` 或图表 `labels/values/seriesName` |
| `set_chart_point` | 修改图表单个数据点的数值和/或类别文字（`index` 从 0 开始） |
| `set_table_cell` | 修改表格单个单元格（`row`/`col` 从 0 开始，表头行为 0） |
| `set_notes` | 修改演讲者备注 |
| `set_slide` | 修改页面背景与备注（`background: null` 恢复主题背景） |
| `move_element` | 调整元素在页面内的图层顺序（0 = 最底层） |
| `set_theme` | 修改主题 token，所有引用该 token 的元素同步生效 |
| `add_slide` / `remove_slide` / `move_slide` | 添加、删除、移动页面 |

- 一批 ops 要么全部成功，要么报错且不写盘；错误会指出 `ops[i]`。
- `set_style` 可改字段按元素类型：`text`（fontSize/bold/italic/underline/color/align/valign/bullet/margin/fontFace/lineSpacing/lineSpacingMultiple/paraSpaceBefore/paraSpaceAfter）、`rect`（fill/line/lineWidth/transparency）、`table`（fontSize/color/fill/headerFill/headerColor）、`chart`（chartType/seriesName/showLegend/showValue/showPercent/showCategoryName/showSeriesName/chartColors/legendFontSize/dataLabelFontSize/legendColor/dataLabelColor）、`image`（alt）。
- 图层顺序等于 `elements` 数组顺序，背景矩形应放在前景文字之前。

### 元素类型与字段

公共字段：`id`（全局唯一）、`type`、`role?`、`x`、`y`、`w`、`h`。

| type | 主要字段 |
|---|---|
| `text` | `text`（字符串或字符串数组，每项一行）；`fontSize`、`bold`、`italic`、`underline`、`color`、`align`、`valign`、`bullet`、`margin`、`fontFace`；行距 `lineSpacing`(pt) 或 `lineSpacingMultiple`（二选一）；段间距 `paraSpaceBefore` / `paraSpaceAfter`(pt) |
| `rect` | `fill`、`line`、`lineWidth`、`transparency` |
| `table` | `rows`（第一行为表头）、`colW`、`rowH`、`fontSize`、`color`、`fill`、`headerFill`、`headerColor` |
| `chart` | `chartType`（`bar`/`line`/`pie`）、`labels`、`values`；`seriesName`、`showLegend`、`showValue`、`showPercent`、`showCategoryName`、`showSeriesName`、`chartColors`、`legendFontSize`、`dataLabelFontSize`、`legendColor`、`dataLabelColor` |
| `image` | `path`（相对 deck 目录的路径，正斜杠）或 `data`（`data:image/...`）；`alt` |

- 默认主题使用浅色配色：`bg=FFFFFF`、`fg=0F172A`、`muted=64748B`、`accent=2563EB`、`accent2=10B981`、`accent3=F59E0B`、`card=F1F5F9`、`border=CBD5E1`、`font=Microsoft YaHei`。
- 图表支持 `showValue`（数据标签数值）、`showPercent`（饼图百分比，默认开启）、`showCategoryName` / `showSeriesName`、图例/数据标签字号与颜色；数值轴刻度由插件按数据统一计算。
- 单系列柱状图按 `chartColors` 逐柱取色，折线图使用首个颜色，饼图逐扇区取色；这些行为在预览与导出的 PPTX 中一致。

---

## 评审页与批注

### 启动评审页

```bash
opencode-ppt review --base <项目目录> --deck main
# 可选：--port 4173  --host 127.0.0.1
```

打开终端输出的地址后：

- 左侧逐页展示幻灯片，点击任意元素或子目标即可选中；
- 右侧填写批注类型（修改请求 / 提问 / 备注）、作者与说明，支持快捷标签；
- 提交后立即写入 `decks/<deck>/annotations.json`，并同步更新静态 `out/review.html`；
- 页面每 2.5 秒自动拉取最新状态，窗口重新聚焦时也会刷新，模型修改后无需手动刷新；
- 未解决批注在元素右上角显示数字角标，可按“未解决 / 全部”筛选并标记已解决。

也可以直接双击打开 `decks/<deck>/out/review.html`：页面使用内嵌的 spec 与批注快照，新增批注后通过“下载批注 JSON”覆盖 `annotations.json`。

### 子目标批注（`part`）

批注默认指向整个元素；图表与表格还支持精确到子目标，需同时提供 `target`：

| `part` | 含义 |
|---|---|
| `value:<index>` | 图表第 index 个数据点（饼图为扇区） |
| `label:<index>` | 图表类别文字 / 饼图图例项 |
| `cell:<row>,<col>` | 表格单元格（表头行为 0） |

- 评审页可直接点击柱体/数值、类别标签、饼图扇区/图例、折线数据点、表格单元格；
- 侧栏会显示子目标描述（如 `数据点 #2 编辑 · 当前值 18`、`单元格 R3C2 · 流程自动化`），并可“改选整个图表/表格”；
- 模型对子目标批注使用 `set_chart_point` / `set_table_cell` 精确修改，再 `resolve`。

---

## 单页截图

`ppt_snapshot({ slide: "s02", scale: 1.5 })` 会把指定页从 `deck.json` 渲染为 PNG：

- 默认 `scale=1.5` → 1920×1080；`scale=1` → 1280×720（范围 0.5–3）；
- 输出路径：`decks/<deck>/out/snapshots/<slide>.png`；
- 返回路径后，用 OpenCode 的 `read` 工具读取该 PNG 即可在模型侧查看图片；
- 截图由 SVG + resvg 生成，不依赖 LibreOffice、Chromium 或 Python。

---

## 预览与导出的一致性

- 每次 `ppt_apply` / `build` 都会从 `deck.json` 重新生成 `deck.pptx`、`review.html` 与 `build.json`，不会出现手工改过的 `out/` 文件被静默沿用的情况。
- `build.json` 中记录当前 `deck.json` 的 revision（10 位哈希）；同一个 revision 会写入 PPTX 的 subject 元数据和评审页顶栏，例如：`rev d65721b361 · 与 PPTX 同步`。
- 如果 `deck.json` 更新但尚未重新编译，评审页顶栏会变为红色“已过期”并显示警告条，提醒重新 `ppt_apply` 或 `build`。
- 图表配色、数据标签、图例/标签字号与颜色、文本行距/段距、数值坐标轴、分类标签等在编译与预览中使用同一套参数与算法，确保预览样式与导出 PPTX 相对应。

> 小提示：修改 `src/` 后需要 `npm run build` 并重启 OpenCode / 重载会话；评审页由独立进程提供，重建后请重启 `opencode-ppt review` 进程。

---

## CLI

```text
opencode-ppt init   [--deck main] [--base <dir>] [--title "..."] [--author "..."] [--overwrite]
opencode-ppt build  [--deck main] [--base <dir>] [--pdf]
opencode-ppt review [--deck main] [--base <dir>] [--port 4173] [--host 127.0.0.1]
opencode-ppt --help
```

- `--base` 默认当前目录；
- `build` 重新生成 `deck.pptx`、`review.html` 与 `build.json`；
- `build --pdf` 或 `ppt_render({ pdf: true })` 在系统存在 LibreOffice 时生成 `out/deck.pdf`，否则返回 warning。

---

## 开发

```bash
npm install
npm run build      # 打包 src/plugin.js -> dist/index.js，src/cli.js -> dist/cli.js
npm test           # node --test，55 项单元/集成测试
```

- 源码在 `src/`，构建产物在 `dist/`；
- 本地开发时，把插件目录的绝对路径写入 OpenCode 项目配置的 `plugins` 数组即可加载；
- 修改源码并重新构建后，请重启 OpenCode 或重载会话，以刷新工具定义。

---

## 许可

[MIT](./LICENSE)
