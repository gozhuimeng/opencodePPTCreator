# @zephyr.m/opencode-ppt-creator

OpenCode V2 插件：用结构化的 `deck.json` 创作**原生可编辑**的 PowerPoint（`.pptx`），并支持批量编辑、单页截图供多模态检查、点选元素批注与模型闭环修改。

- 不是图片式 PPT：文本、矩形、表格、图表、图片都是 PowerPoint 原生对象，对象名（Selection Pane 里的名字）就是元素 ID。
- 不走 MCP：OpenCode 原生插件工具，命名空间 `ppt`，共 6 个工具；一次调用可批量应用多条修改。
- 核心链路不依赖 Python / LibreOffice / Chromium / 系统浏览器：生成用 [PptxGenJS](https://github.com/gitbrent/PptxGenJS)，单页截图用 SVG + [@resvg/resvg-js](https://github.com/thx/resvg-js) 预编译二进制。
- 评审页由本地 HTTP 服务提供，开发者点选元素写批注，直接落盘到 `annotations.json`；模型下一轮读取并批量处理。

状态：`0.0.1`（0.0.x 开发版本，仅本地加载测试、暂不发布 npm；包名已按最终 npm 分发准备为 `@zephyr.m/opencode-ppt-creator`，正式发布后再通过 npm 安装）。

## 版本策略

- 当前版本 `0.0.1`：本地开发测试版本，只通过本地路径加载，不发布 npm；在维护者确认升级到 `0.1.0` 之前版本号保持 `0.0.1`，期间的改动记录在 `CHANGELOG.md` 的 `[Unreleased]` 段。
- `0.0.x`：如后续需要 0.0.x 快照版本，由维护者指定后手动递增（`0.0.1 → 0.0.2`），并同步更新 `package.json`、`package-lock.json`、README 顶部状态与 `CHANGELOG.md`。
- `0.1.0`：预留给首个功能完成的里程碑；等维护者确认基本功能完成并通知后再从 `0.0.x` 升级，作为首次 npm 发布候选。
- 版本号以 `package.json` 为准；插件包名固定为 `@zephyr.m/opencode-ppt-creator`，插件 id 固定为 `opencode-ppt-creator`，版本升级不改插件 id、工具命名空间 `ppt` 与 deck 目录结构。

---

## 快速开始

### 环境要求

- OpenCode `>=2.0.20 <3.0.0`（已在 `2.6.7` 验证加载）
- Node.js `>=20`
- 不要求全局安装任何东西；`@resvg/resvg-js` 的平台二进制通过 npm 可选依赖安装（不要用 `--omit=optional` 安装）

### 本地开发阶段加载插件

在 OpenCode 项目的 `opencode.json(c)` 里写入插件目录的绝对路径或相对路径：

```jsonc
{
  "$schema": "https://opencode.ai/config.json",
  "plugins": [
    "/home/zephyr/Projects/Agent/AgentTool/OpenCodePPTCreator"
  ]
}
```

插件入口为 `package.json` 的 `exports["."] -> ./dist/index.js`，修改源码后执行 `npm run build` 更新 `dist/`。OpenCode 日志中会出现：

```text
msg="loading plugin" id=/home/zephyr/Projects/Agent/AgentTool/OpenCodePPTCreator entrypoint=file:///.../dist/index.js
```

> **重建 `dist/` 后需要让运行中的会话重新加载插件**：OpenCode 每个模型请求都会快照工具定义，已经在运行的会话/服务可能继续使用旧 schema（表现为新 op 报 `unknown op`、新字段不生效）。修改 `src/` 并 `npm run build` 后，请重启 OpenCode 或至少重载会话（必要时 `opencode service restart` 后新开会话），并在日志确认出现：
>
> ```text
> [opencode-ppt-creator] loaded v0.0.1 (namespace ppt, 6 tools) from /path/to/project
> ```
>
> 评审服务由 CLI 独立启动，只需重启 `opencode-ppt review` 进程即可，不受会话影响。

正式发布后的配置形式：

```jsonc
{
  "plugins": ["@zephyr.m/opencode-ppt-creator@latest"]
}
```

### 目录约定

所有内容都在当前 OpenCode 项目目录（`ctx.location.directory`）下：

```text
decks/<deck>/
├── deck.json            # 唯一真源：meta + theme token + slides + elements
├── annotations.json     # 批注/修改请求队列
└── out/
    ├── deck.pptx        # 原生可编辑 PPTX；每个元素 objectName = 元素 id，subject 元数据含 spec rev
    ├── deck.pdf         # 可选，仅在显式请求 pdf 且系统有 LibreOffice 时生成
    ├── review.html      # 静态批注页快照（内嵌当前 spec + annotations + 构建 rev）
    ├── build.json       # { revision, builtAt, pluginVersion, slideCount, elementCount }，用于预览/导出一致性校验
    └── snapshots/
        └── <slide>.png  # ppt_snapshot 生成的单页截图
```

`<deck>` 默认为 `main`；名称只允许字母、数字、`_`、`-`，且拒绝 Windows 保留名（`CON`、`NUL`、`COM1`、`LPT1` 等）。

---

## 工具（命名空间 `ppt`）

| 工具 | 作用 |
|---|---|
| `ppt_init` | 新建空 deck 工作区（`deck.json`、`annotations.json`、`out/`）。默认 deck 名 `main`；已存在时报错，除非 `overwrite: true`。新 deck 初始为 0 页。 |
| `ppt_inspect` | 紧凑读取 deck：每页元素的 id、type、role、box、文本/数据摘要、样式要点、未解决批注数。支持 `slide`、`element`（返回完整 JSON）、`query`（按 id/role/文本/表格/图表标签/图片路径过滤）；默认无过滤时附带 theme token。 |
| `ppt_apply` | **核心**：一次提交一组 ops，原子校验并应用，随后重新生成 `out/deck.pptx` 与 `out/review.html`。`dryRun: true` 只校验不写盘；`pdf: true` 额外尝试 LibreOffice 导出 PDF。返回变更 id、输出路径、剩余未解决批注数。 |
| `ppt_snapshot` | 把**指定一页**渲染成 PNG（默认 1920×1080，`scale` 0.5–3），返回相对路径；模型再用 `read` 工具读取该 PNG 做多模态判断。 |
| `ppt_render` | 从磁盘当前 `deck.json` 重建 `deck.pptx` + `review.html`（`ppt_apply` 已自动重建；手工改过 `deck.json` 或需要 `pdf: true` 时使用）。 |
| `ppt_annotations` | 读写 `annotations.json`：`list`（默认 `status: "open"`）、`add`、`reply`、`resolve`、`delete`。修改后同步刷新静态 `out/review.html`。 |

### 模型推荐工作流

1. `ppt_init` → `ppt_apply` 批量 `add_slide`（可一次添加整份 deck）。
2. `ppt_snapshot({ slide: "s02" })` → 对返回的 PNG 路径调用 OpenCode 内置 `read` 工具查看整体效果；必要时调整。
3. 需要确认的内容可用 `ppt_annotations({ action: "add", kind: "question", ... })` 留给开发者。
4. 开发者运行 `review` 页面点选元素加批注 → 模型 `ppt_annotations({ action: "list" })` 读取 → 一次 `ppt_apply` 批量落实所有修改 → `ppt_annotations({ action: "resolve", ... })` 逐条关闭（或批量重复 resolve）。

### `ppt_apply` 支持的 ops

```jsonc
[
  { "op": "add", "slide": "s02", "element": { "id": "s02.card2", "type": "rect", "x": 10.0, "y": 1.6, "w": 2.45, "h": 1.55, "fill": "card" } },
  { "op": "remove", "id": "s02.old" },
  { "op": "set_text", "id": "s02.kpi1", "text": "47%" },
  { "op": "set_geometry", "id": "s02.kpi1.label", "x": 7.6, "y": 2.44, "w": 2.1, "h": 0.4 },
  { "op": "set_style", "selector": { "type": "text", "role": "title" }, "set": { "fontSize": 34 } },
  { "op": "set_style", "ids": ["s02.kpi1", "s02.kpi2"], "set": { "color": "accent2" } },
  { "op": "set_data", "id": "s02.table", "rows": [["阶段", "目标"], ["Q1", "底座统一"]] },
  { "op": "set_data", "id": "s02.chart", "labels": ["Q1", "Q2"], "values": [12, 20], "seriesName": "交付" },
  { "op": "set_chart_point", "id": "s02.chart", "index": 1, "value": 25, "label": "编辑" },
  { "op": "set_table_cell", "id": "s02.table", "row": 2, "col": 1, "text": "流程自动化" },
  { "op": "set_notes", "slide": "s02", "notes": "讲清楚三条主线的优先级" },
  { "op": "set_slide", "slide": "s01", "background": "0F172A", "notes": "深色封面" },
  { "op": "move_element", "id": "s02.title", "index": 6 },
  { "op": "set_theme", "set": { "accent": "DC2626", "font": "Microsoft YaHei" } },
  { "op": "add_slide", "slide": { "id": "s03", "elements": [] }, "index": 2 },
  { "op": "remove_slide", "slide": "s03" },
  { "op": "move_slide", "slide": "s02", "index": 0 }
]
```

- 一批 ops 要么全部成功，要么抛错且不写盘；错误信息带 `ops[i] <op>: ...` 或最终 spec 校验错误列表。
- `set_style` 的 `set` 字段按元素类型白名单校验：`text`（fontSize/bold/italic/underline/color/align/valign/bullet/margin/fontFace/lineSpacing/lineSpacingMultiple/paraSpaceBefore/paraSpaceAfter）、`rect`（fill/line/lineWidth/transparency）、`table`（fontSize/color/fill/headerFill/headerColor）、`chart`（chartType/seriesName/showLegend/showValue/showPercent/showCategoryName/showSeriesName/chartColors/legendFontSize/dataLabelFontSize/legendColor/dataLabelColor）、`image`（alt）。
- `selector` 支持 `{ slide?, type?, role? }`，可用一条 op 跨页批量改样式。
- `set_theme` 改的是 token，所有引用该 token 的元素一起变。
- `set_chart_point { id, index, value?, label? }` 只改图表某一个数据点的数值和/或类别文字（索引 0-based，`value` 为数字，`label` 为非空字符串或数字，至少给一个）；`set_table_cell { id, row, col, text }` 只改表格某一个单元格（0-based，表头行是 row 0）。它们与评审页的子目标 `part` 对应：`value:1` / `label:1` → `set_chart_point index:1`，`cell:2,1` → `set_table_cell row:2, col:1`。
- `set_slide { slide, background?, notes? }`：只改页面属性，不重建元素/不丢批注；`background` 为颜色 token/hex，传 `null` 恢复主题背景，`notes` 为字符串。`move_element { id, index }`：把元素移动到所在页 `elements` 数组的最终 0-based 位置（0 = 最底层，最后 = 最上层），用于调整图层顺序。
- 图层顺序 = `elements` 数组顺序：背景矩形要放在前景文字之前，否则会盖住文字（PPTX 与评审页一致）。
- 文本排版：`lineSpacing`（固定行高，磅/pt，1–400）或 `lineSpacingMultiple`（倍数，0.5–5，二者不能同时设置）；`paraSpaceBefore` / `paraSpaceAfter`（段落间距，磅/pt，0–200；`bullet: true` 时 `paraSpaceAfter` 默认 10，否则 0；显式传 0 可关闭）。
- 图表标签/图例：`showValue`（bar/line 默认 true，pie 默认 false）、`showPercent`（pie 默认 true；若显式 `showValue: true` 且未设置 `showPercent`，默认只显示数值，避免“数值 40%”重复；设为 false 可关闭扇区百分比）、`showCategoryName` 与 `showSeriesName`（默认 false；`showCategoryName` 仅对饼图生效）、`legendFontSize` / `dataLabelFontSize`（pt，默认 10）、`legendColor` / `dataLabelColor`（默认 `fg`）。注意：默认 `chartColors` 下单系列 bar 会逐柱取色（蓝/绿/橙/灰），`line` 使用第一个颜色，`pie` 逐扇区取色；预览图与导出一致。

### Deck Spec 元素字段

坐标单位为英寸，画布 13.333 × 7.5（16:9）。公共字段：`id`（全局唯一，`[A-Za-z0-9][A-Za-z0-9_.-]*`）、`type`、`role?`、`x`、`y`、`w`、`h`。

| type | 专有字段 |
|---|---|
| `text` | `text`（字符串或字符串数组，数组每项一行）；`fontSize`(6–144，默认 16)、`bold`、`italic`、`underline`、`color`（hex 或 token，默认 `fg`）、`align`(left/center/right)、`valign`(top/middle/bottom)、`bullet`(true 时数组每项带 `•`)、`margin`(默认 0.04)、`fontFace`；行距 `lineSpacing`(pt, 1–400) 或 `lineSpacingMultiple`(0.5–5) 二选一；段间距 `paraSpaceBefore` / `paraSpaceAfter`(pt, 0–200) |
| `rect` | `fill`（hex 或 token，默认 `card`）、`line`、`lineWidth`、`transparency`(0–100) |
| `table` | `rows`（二维字符串/数字，第一行表头）；`colW`（列宽数组，和 `w` 误差 ≤0.25in）；`rowH`（数字或数组，默认 0.42）；`fontSize`(6–72)、`color`、`fill`、`headerFill`（默认 `accent`）、`headerColor`（默认 `bg`） |
| `chart` | `chartType`（`bar` / `line` / `pie`）、`labels`、`values`（等长）、`seriesName`、`showLegend`（饼图默认 true）、`showValue`（bar/line 默认 true，pie 默认 false）、`showPercent`（pie 默认 true；显式 `showValue: true` 且未设 `showPercent` 时默认关闭以避免重复标签）、`showCategoryName`（pie，默认 false）、`showSeriesName`（默认 false）、`chartColors`（1–8 个颜色或 token，默认 `accent, accent2, accent3, muted`；bar 逐柱取色、line 取首色、pie 逐扇区取色）、`legendFontSize` / `dataLabelFontSize`（pt，6–72，默认 10）、`legendColor` / `dataLabelColor`（默认 `fg`） |
| `image` | `path`（相对 deck 目录的安全路径，正斜杠、禁止 `..`）或 `data`（`data:image/...`），二者取其一；`alt` |

Slide 字段：`id`（唯一）、`notes?`、`background?`（hex 或 token）、`elements`。
Theme：`font` 加颜色 token（默认 `bg=FFFFFF`、`fg=0F172A`、`muted=64748B`、`accent=2563EB`、`accent2=10B981`、`accent3=F59E0B`、`card=F1F5F9`、`border=CBD5E1`），可增删自定义 token；`bg` 与 `fg` 必填。默认是浅色商务主题。

示例 deck 见 [`examples/demo`](./examples/demo)（3 页，含条形图/折线图/饼图/表格/批注）。

---

## 评审页（开发者标注）

### 由模型/工具生成页面

每次 `ppt_apply`（以及批注工具变更）都会写出 `decks/<deck>/out/review.html`。它是一个自包含静态文件：

- 用 `assetBase = "../"` 展示图片；
- 内嵌当前 spec 与 annotations 快照；
- 直接双击打开即可预览和点选元素（但此时新增批注只在浏览器内存里，需要“下载批注 JSON”覆盖 `annotations.json`）。

### 推荐：本地评审服务（自动写回）

```bash
# 在项目目录（含 decks/）执行
node bin/opencode-ppt.js review --deck main
# 或安装包后：opencode-ppt review --deck main --port 4173
```

终端打印 `http://127.0.0.1:4173/`，浏览器打开：

- 每页按 1120×630 逻辑尺寸预览（1pt = 1.17px，接近 16:9 实际比例）；文本、表格、条形/折线/饼图、图片都有近似渲染。
- **自动缩放**：画布保持 1120×630 逻辑坐标不变，按 `#slides` 可用宽度整体等比缩放（`scale = min(1, 可用宽度 / 1120)`，最小 0.35，`ResizeObserver` 实时更新）；窄窗口或侧栏换行到下方时整页完整可见，不再出现只显示一半的横向截断；点击命中随缩放自动换算，`deck.json`、快照和批注数据不受影响。
- **元素选中**：点击任意元素或“＋ 整页批注”，右侧填写说明；快捷标签（改文案/改样式/调位置/改数据/删除/放大）会预填开头。
- **子目标选中**：图表中的柱子/数值文本/折线数据点/饼图扇区映射 `value:<index>`，类别文字/饼图图例映射 `label:<index>`，表格单元格映射 `cell:<row>,<col>`；点击后侧栏显示“子目标：数据点 #2 编辑 · 当前值 18”这类说明，并提供“改选整个图表/表格”返回元素级；快捷标签切换为“改数值/改类别文字/改内容”。
- **悬停与高亮**：不再用 `z-index` 抬高悬停/选中元素，高亮框画在画布顶层的非交互 overlay 上（`pointer-events: none`），子目标用自身描边/stroke 高亮；因此鼠标移到卡片等底层形状上时不会把它抬到前景文字之上，也不会挡住文本框的点击。
- 提交即通过 `POST /api/annotations/add` 写入 `annotations.json`（含 `part`），并同步刷新静态 `out/review.html`。
- 有未解决批注的元素右上角显示橙色数字；支持“标为已解决”、查看模型回复、按“未解决/全部”筛选、“刷新”重新拉取状态。
- **自动刷新**：本地服务模式下页面每 2.5 秒轮询 `/api/state`，窗口重新获得焦点/变为可见时也会拉取；模型执行 `ppt_apply` / `resolve` 后页面自动更新内容与批注，保留当前选中的元素/子目标与正在填写的批注草稿。“刷新”按钮仍可手动拉取并提示“已是最新内容/已刷新”。
- **同步 rev 与过期警告**：每次编译都会计算 `deck.json` 的 10 位 revision 并写入 `out/build.json` 与 PPTX 的 subject 元数据（`<title> · rev <10hex> · @zephyr.m/opencode-ppt-creator v0.0.1`）；评审页顶栏显示 `rev xxxxxxxxxx · HH:MM · 与 PPTX 同步`。本地服务实时比对当前 `deck.json` 与 `build.json`/`out/deck.pptx`，若缺少导出、`deck.json` 被外部修改未重建、或 rev 不一致，顶栏变为红色 `已过期` 并显示顶部警告条，提示先重新 `ppt_apply` 或 `build` 再对照导出，避免拿旧 PPTX 对照新预览。重建后自动刷新恢复绿色同步状态。
- **重要（重建插件后）**：评审页前端的 HTML/CSS/JS 与 `/api/state` 由 `bin/opencode-ppt.js` 进程加载的 `dist/cli.js` 提供，重建 `dist/` 后必须**重启 `opencode-ppt review` 进程**（并重启/重载 OpenCode 会话）；否则“新预览 + 旧导出”仍可能出现。重启后可直接看顶栏 rev 判断导出来自哪个版本。
- `/favicon.ico` 返回 204 且页面带 `<link rel="icon" href="data:,">`，不会在控制台产生 404 噪声。
- 仅监听 `127.0.0.1`，无鉴权；不要把端口暴露到公网。
- 静态 HTML 模式（`file://`）不会请求 `/api/state`，状态条会显示“静态预览”。

### 子目标批注（`part`）

批注在元素级目标之外可选带 `part`（只对 chart / table 有效，且必须同时给出 `target`）：

```json
{
  "target": "s02.chart",
  "part": "value:1",
  "kind": "change_request",
  "author": "dev",
  "instruction": "第二个数值 20 改为 25"
}
```

| `part` | 含义 | 对应 op |
|---|---|---|
| `value:<index>` | 图表第 index 个数据点（0-based，对应 `labels[index]`/`values[index]`） | `set_chart_point { id, index, value }` |
| `label:<index>` | 图表第 index 个类别/图例文字（0-based） | `set_chart_point { id, index, label }` |
| `cell:<row>,<col>` | 表格单元格（0-based，表头行是 row 0） | `set_table_cell { id, row, col, text }` |

- UI 显示为 1-based 并带当前内容（如 `数据点 #2 编辑 · 当前值 18`、`单元格 R3C2 · 流程嵌入`），存储的索引仍是 0-based。
- 服务端/工具都会校验 part 格式、元素类型和越界；旧批注没有 `part` 字段时按元素级批注处理。
- 模型侧：`ppt_annotations list` 返回 `part` → 一次 `ppt_apply` 用 `set_chart_point` / `set_table_cell`（或 `set_data` 整组替换）批量修改 → `resolve`。

模型侧配套：`ppt_annotations list`（默认 open）→ `ppt_apply` 批量修改 → `ppt_annotations resolve`。批注 `kind` 分为 `change_request` / `question` / `note`；模型或开发者都能添加、回复。

---

## 单页截图（`ppt_snapshot`）

为什么不是直接截 PPTX：MVP 不强制依赖 LibreOffice/Chromium。`ppt_snapshot` 用与 `deck.json` 相同的数据渲染 SVG，再用 resvg 光栅化为 PNG：

- 输出：`decks/<deck>/out/snapshots/<slide>.png`；默认 `scale=1.5` → 1920×1080；`scale=1` → 1280×720。
- 渲染内容：背景、文本（按字宽近似折行、对齐、项目符号、垂直对齐、裁剪、`lineSpacing`/`lineSpacingMultiple`/段间距）、矩形、表格、柱状/折线/饼图、内嵌/文件图片、透明度。
- **图表预览与导出对齐**：单系列 bar 逐柱取色（`chartColors` 顺序，与导出的 `c:dPt` 一致）；line 使用首个颜色；`showValue` 同时控制 bar/line 数值标签与导出；pie 支持 `showPercent` / `showValue` / `showCategoryName` / `showSeriesName` 数据标签（默认显示百分比），预览在扇区上绘制同样文字；`legendFontSize` / `dataLabelFontSize` / `legendColor` / `dataLabelColor` 同时作用于预览与导出。编译后会把 bar/line 分类引用的 `<c:multiLvlStrRef>` 规范化为 `<c:strRef>`，避免部分查看器把分类显示成 1/2/3/4。
- **数值轴（Y 轴）对齐**：bar/line 的数值轴由 `computeValueAxisScale(values)` 统一计算（`0..nice`，5 等分），同一结果写入 PPTX 的 `valAxisMinVal` / `valAxisMaxVal` / `valAxisMajorUnit` 并由预览绘制：Y 轴竖线、刻度、刻度标签、X 轴基线、分类刻度、分类标签；轴线/刻度/轴标签统一使用 `muted` 色，轴标签 12pt、主题字体；数据标签与图例也显式使用主题字体。预览与导出的柱子高度、折线点位置、刻度文字因此来自同一套刻度，不再出现“一边有坐标系另一边没有”。
- 返回的是路径而不是内联图片；模型用 OpenCode 内置 `read` 工具读取 PNG 路径即可获得图像输入。工具描述里已写明这一步。
- 它是**接近的视觉预览**，不是 PowerPoint 像素级截图：字体度量、自动缩字、行距、表格行高、图表样式与 PowerPoint 存在差异；最终版式仍建议在 PowerPoint/WPS 中抽查。
- 字体适配：resvg 只认已安装的精确字体族，不会像浏览器那样沿 CSS 回退。截图时会探测系统字体并挑选最接近的已安装字体：
  - Linux / macOS 有 `fc-list` 时按实际安装字体匹配；
  - macOS 额外探测 PingFang/Hiragino/Songti 字体文件；
  - Windows 无 fontconfig 时按系统自带字体列表（Microsoft YaHei、SimHei、Arial 等）选择。
- 若截图中中文变成方框/衬线异常，请安装 CJK 字体（Linux 常见：`fonts-noto-cjk` / `noto-fonts-cjk`；Windows 自带微软雅黑；macOS 自带苹方）。`out/deck.pptx` 在目标机器上的实际显示同样取决于该字体是否安装。

---

## CLI

```text
opencode-ppt review [--deck main] [--port 4173] [--host 127.0.0.1] [--base <dir>]
opencode-ppt build  [--deck main] [--base <dir>] [--pdf]
opencode-ppt init   [--deck main] [--base <dir>] [--title "..." --author "..."] [--overwrite]
opencode-ppt --help
```

- 开发阶段用 `node bin/opencode-ppt.js ...` 或 `npm link` 后的 `opencode-ppt`；发布后随 npm 包提供 `opencode-ppt` bin。
- `--base` 默认当前目录；`review` 服务按请求实时读取 `deck.json` 与 `annotations.json`，无需重启。
- `build --pdf` 仅在系统能找到 `soffice` 或 `libreoffice` 时生成 PDF（用 `pathToFileURL` 构造临时 LibreOffice profile 路径，兼容 Windows/POSIX）；找不到时在 `warnings` 返回提示，不影响 PPTX/HTTP 评审页生成。

---

## 跨平台说明（Windows / Linux / macOS）

核心设计尽量不引入平台差异：

| 方面 | 处理方式 |
|---|---|
| 运行时 | 全部纯 Node.js ESM（打包后 `dist/index.js`、`dist/cli.js`），核心只依赖 `pptxgenjs` 与 `@resvg/resvg-js`；生成 PPTX、review.html、annotations 都不调用 shell。 |
| 原生依赖 | `@resvg/resvg-js@2.6.2` 预编译覆盖 Windows x64 / ia32 / arm64、Linux x64(glibc/musl) / arm64 / arm、macOS x64 / arm64、Android；通过 npm optionalDependencies 自动选择。 |
| 路径 | 工具与 CLI 输出使用相对 POSIX 路径（`decks/main/out/...`）；磁盘读写使用 `node:path`；图片 `path` 字段强制正斜杠相对路径并拒绝 `..`/盘符/反斜杠。 |
| 文件名 | deck 名与 slide id（也用作 `out/snapshots/<slide>.png`）会拒绝 Windows 保留名 `CON/PRN/AUX/NUL/COM1-9/LPT1-9`（含带扩展名形式）和末尾 `.`/空格。 |
| 字体 | 默认 `Microsoft YaHei`（Windows 自带）；Linux/macOS 截图时自动选择已安装的 sans CJK 字体（如 Noto Sans CJK SC / PingFang SC）。 |
| 文件占用 | 写 `deck.json`/`annotations.json` 用“临时文件 + rename”原子替换；编译 `out/deck.pptx` 失败若为 `EBUSY/EPERM/EACCES`，会提示“文件可能被 PowerPoint/WPS/LibreOffice 占用，请关闭后重试”。 |
| 可选 PDF | 仅 `pdf: true` / `build --pdf` 时探测 `soffice`（Windows 常见安装路径可能不在 PATH，需自行加入或用 LibreOffice 手动导出）。 |
| 评审服务 | 绑定 `127.0.0.1` 的普通 Node HTTP 服务，Windows/Linux 浏览器一致；`review.html` 静态打开时不发网络请求。 |

**验证状态（如实说明）**：

- 已在 Linux（Arch，Node v26.13.1，OpenCode v2.6.7）完成：`npm test` 53 项全部通过；本地浏览器交互检查 76 项全部通过（真实 Chromium 驱动 review 页面：43 项覆盖悬停/选中 overlay 不遮挡文本框、响应式缩放 1024/800 宽度、条形/折线/饼图/表格子目标批注、新 ops 批量修改与刷新、静态模式；33 项覆盖 bar 逐柱配色与导出 `c:dPt` 一致、pie 数据标签、`showValue`/`showPercent`/字号颜色、文本行距段距、自动刷新、`set_slide`/`move_element`、分类 `strRef` 规范化、数值轴刻度与轴线预览/导出对齐、同步 rev/过期警告与重建恢复）；早前完整链路 E2E 21 项检查通过（脚本与截图在 `.test-backups/`）；OpenCode 日志确认本地路径插件成功 `loading plugin`（尚未做真实模型对话调用）。
- Windows / macOS 的真实机器 E2E **尚未执行**；上述跨平台措施来自代码审查与平台分支实现，不应当视为已在 Windows 上验证。发布前建议在 Windows 上至少跑：`npm test`、`node bin/opencode-ppt.js build --base <目录>`、`node bin/opencode-ppt.js review` 打开浏览器点击批注、以及一次 `ppt_snapshot` 查看中文截图。

---

## 已知边界

- 只能从零生成（当前用 PptxGenJS 编译 spec）；**不支持打开并保留任意已有 `.pptx` 的结构**（PptxGenJS 本身不支持回读已有文件）。套用公司 `.pptx` 模板、基于模板占位符填充属于后续能力，可评估第二后端（如 python-pptx）。
- `.pptx` 是 `deck.json` 的编译产物：如果在 PowerPoint 里直接手改 `out/deck.pptx`，下次 `ppt_apply`/`ppt_render` 会覆盖；请通过评审页或 `deck.json` 修改。
- 截图是 spec 预览而非 PowerPoint 渲染，细节可能与最终版略有差异（见上）。
- 图表类型目前限 `bar` / `line` / `pie`，单系列；不支持多系列、组合图、散点/面积图、`dataLabelPosition`、自定义数据标签格式；`showPercent` 与 `showCategoryName` 仅对饼图生效（受 PptxGenJS 限制）；预览中长分类标签会截断显示而导出保留完整文本。bar/line 数值轴由插件按数据固定计算（不支持手动指定轴范围/刻度，也不使用 PowerPoint 的自动轴算法），这是保证预览与导出一致的设计选择。
- 图片仅支持位置/尺寸/`alt`；不支持裁剪、圆角、边框、阴影、等比适配等样式，替换图片需要 `remove` + `add`；文本框不支持富文本（整块统一样式）、字距/旋转；表格不支持合并单元格；矩形无圆角/阴影/渐变/旋转。
- 尚未实现 PowerPoint 原生批注（classic comments）写入/读取；批注队列以 `annotations.json` 为准。
- 无实时协同/鉴权；评审服务仅本机使用。静态 `review.html` 是快照，离线新增批注需“下载批注 JSON”手动覆盖，推荐用本地评审服务自动写回。
- `part` 使用 0-based 索引寻址，若后续 `set_data` 重排/删减了标签或行列，已有批注的索引会跟随当前数组位置，不保证仍指向批注时的同一数据点。
- **OpenCode 文件查看器缓存同路径非文本文件（平台限制，短期不修复，后续再考虑方案）**：实测通过 OpenCode 的文件查看器插件验证时，`out/deck.pptx`、`out/snapshots/*.png`、`out/review.html`、`out/deck.pdf` 等非文本文件被重新生成并覆盖同一路径后，查看器再次打开**同一路径**仍可能显示旧内容（文本文件不受影响）。这是查看器按路径缓存的行为，不代表磁盘上的文件未更新；请以 `out/build.json` 的 `revision`、PPTX subject 元数据、评审页顶栏的 `rev` 为准。当前临时绕过：用 PowerPoint / WPS / 浏览器 / 系统看图工具等外部程序直接打开，或把产物复制为带 rev 的新文件名后再用查看器打开。后续可评估“输出带 revision 的副本（如 `out/history/deck-<rev>.pptx`、`snapshots/<slide>-<rev>.png`）/ 提供另存为新文件名的辅助脚本”等方案，目前尚未实现。

---

## 开发与测试

```bash
npm install
npm run build      # esbuild 打包 src/plugin.js -> dist/index.js，src/cli.js -> dist/cli.js
npm test           # node --test，53 项单元/集成测试（含数值轴算法、PPTX XML/图表选项校验、分类 strRef 规范化、文本行距、构建 rev/同步状态、review server API、子目标 part 校验、新 ops、PNG 截图）
```

E2E 测试目录（本机）：`/home/zephyr/Projects/Agent/test/opencode-ppt-creator-test/`，当前只保留 `opencode.json`（本地绝对路径加载插件），可直接作为空白项目测试。此前生成的 `e2e.mjs`、`screenshots/`、`decks/main/out/` 已备份到本仓库 `.test-backups/opencode-ppt-creator-test-<日期>/`（已加入 `.gitignore`，内含 `BACKUP-NOTE.md` 恢复命令）；`e2e.mjs` 覆盖完整链路（工具 → PPTX → snapshot → 浏览器评审 → 静态回退 → CLI）。

```
src/
├── plugin.js          # OpenCode V2 插件注册：namespace "ppt"，6 个工具，codemode: true
├── tools.js           # 工具定义、参数 schema、执行逻辑
├── spec.js            # Deck Spec 默认值、规范化、校验（含 Windows 保留名/边界/表格列宽）
├── ops.js             # 批量原子编辑 ops
├── compiler.js        # Spec -> PptxGenJS -> .pptx（objectName = 元素 id）
├── snapshot.js        # Spec -> SVG -> resvg -> PNG（单页截图）
├── review.js / review-client.js / review-server.js  # 批注页生成、浏览器端脚本、本地 HTTP 服务
├── annotations.js     # 批注队列纯函数
├── render.js          # 输出协调、静态 review 刷新、可选 LibreOffice PDF
├── store.js           # 路径、原子读写、deck/annotations 加载
├── inspect.js         # 紧凑 inspect 摘要
└── cli.js             # opencode-ppt CLI
```
