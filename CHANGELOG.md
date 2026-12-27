# Changelog

本项目的版本管理约定见 [README.md](./README.md) 的“版本策略”：

- `0.0.x`：开发测试版本，仅通过本地路径加载到 OpenCode，不发布 npm。
- `0.1.0`：预留给首个功能完成的里程碑，需维护者确认后再升级。

## [Unreleased]

版本号仍保持 `0.0.1`（仅本地测试）；按约定等维护者确认基本功能完成后再升级到 `0.1.0`。以下改动在 v0.0.1 初始提交之后。

### Added

- **图表/表格子目标批注（`part`）**：批注新增可选 `part` 字段——图表 `value:<index>` / `label:<index>`、表格 `cell:<row>,<col>`（0-based；`part` 需要同时提供 `target`）；批注工具、本地评审服务 API、`annotations.json` 全链路支持并校验格式/类型/越界，旧批注无 `part` 时兼容为元素级。
- **精确编辑 ops**：`set_chart_point { id, index, value?, label? }` 与 `set_table_cell { id, row, col, text }`，与 `part` 一一对应，避免为改一个数值/单元格重写整组数据。
- 评审页可点选子目标：柱状图柱体与数值文本（`value:i`）、类别标签（`label:i`）、折线图数据点与数值标签（`value:i`）、饼图扇区 SVG（`value:i`）、饼图图例（`label:i`）、表格单元格（`cell:r,c`）；侧栏显示子目标说明与“改选整个图表/表格”，快捷标签按子目标切换（改数值/改类别文字/改内容），批注列表显示子目标描述并可点击回到对应子目标。

### Fixed

- **悬停/选中遮挡文本框**：移除 `.el:hover` / `.el.selected` 的 `z-index` 抬高；高亮改由画布顶层 `pointer-events: none` 的 `.slide-overlay` 绘制，元素层序始终等于 `elements` 数组顺序，悬停底层卡片不再盖住或挡住前景文本框。
- **评审页窄窗口被截断**：画布保留 1120×630 逻辑坐标与百分比定位，外层 `.slide-viewport` 按 `#slides` 可用宽度通过 CSS `transform: scale()` 整体缩放（`scale = min(1, 可用宽度 / 1120)`，最小 0.35，`ResizeObserver` 实时更新）；1024/800 宽度下整页完整可见、无横向滚动，点击命中自动随缩放换算，`deck.json`/快照/批注坐标不变。
- 折线图预览不再把 SVG 内文本/圆点随非等比 viewBox 拉伸变形：折线点、数值标签改为 HTML 绝对定位标记。

### Changed

- 工具说明（`ppt_apply` / `ppt_annotations`）补充新 ops、`part` 约定与图层顺序规则；`ppt_apply` 描述明确“背景矩形放在前景文字之前”。
- 测试：单元/集成测试 36 → 40 项；新增浏览器交互检查 43 项（悬停 overlay、缩放、子目标点击与持久化、模型新 ops 闭环、静态模式），全部通过。

### Remaining (not in this round)

- 真实模型在 OpenCode 内的完整对话调用、真实 Windows/macOS 机器 E2E、LibreOffice PDF 转换、npm 发布仍未验证。
- 图片样式编辑、文本框富文本/行距字距/旋转、表格合并单元格、PPTX 模板套用等仍未实现。

## [0.0.1] - 2026-12-27

首个本地开发测试版本。

### Added

- OpenCode V2 插件 `opencode-ppt-creator`，注册 `ppt` 工具命名空间与 6 个工具：`ppt_init`、`ppt_inspect`、`ppt_apply`、`ppt_snapshot`、`ppt_render`、`ppt_annotations`（`codemode: true`）。
- Deck Spec（`deck.json`）与校验：浅色商务默认主题、主题 token、`text` / `rect` / `table` / `chart`（bar/line/pie）/ `image` 元素、严格字段与边界校验、Windows 保留名校验。
- 批量原子编辑 ops：`add`、`remove`、`set_text`、`set_geometry`、`set_style`（支持 `id` / `ids` / `selector`）、`set_data`、`set_notes`、`set_theme`、`add_slide`、`remove_slide`、`move_slide`；支持 `dryRun`。
- PptxGenJS 4.0.1 编译为原生可编辑 PPTX：元素 `objectName` 即元素 ID，支持演讲者备注、原生表格与图表、内嵌/文件图片。
- 单页截图 `ppt_snapshot`：spec → SVG → `@resvg/resvg-js` PNG（默认 1920×1080，`scale` 0.5–3），带跨平台字体探测与选择。
- 评审页与本地 HTTP 服务（`opencode-ppt review`）：点选元素/整页批注、快捷标签、未解决角标、解决/刷新、静态 `review.html` 回退；“已连接本地服务”模式自动写回 `annotations.json` 并同步静态页。
- 批注工具与队列：`list` / `add` / `reply` / `resolve` / `delete`，支持元素级与整页级、`change_request` / `question` / `note`。
- CLI：`opencode-ppt init / build / review`；`build --pdf` 在系统存在 LibreOffice 时可选生成 PDF，否则返回 warning。
- 跨平台适配：纯 Node 核心（无 shell 依赖）、Windows 保留名/路径校验、字体探测与回退、`pathToFileURL` LibreOffice profile、输出文件被占用时的错误提示。
- 面向模型的自包含工具说明（坐标/颜色/元素字段/全部 ops/批注流程）、中文 `README.md`、`LICENSE`（MIT）、`examples/demo` 三页示例 deck、`.test-backups/` 本地备份（已 gitignore）。

### Verified

- Linux（Arch，Node v26.13.1，OpenCode v2.6.7）：`npm test` 36 项通过；本地浏览器 E2E 21 项检查通过；OpenCode 日志确认本地路径插件加载成功。
- 未验证：真实模型在 OpenCode 内的完整对话调用；真实 Windows / macOS 机器 E2E；LibreOffice PDF 转换；npm 发布。

### Known limitations

- 只支持从零生成，不支持读取/保留已有 `.pptx` 或套用模板。
- 评审页目前是元素级标注；图表数据点/类别、饼图扇区、表格单元格的子目标（`part`）尚未实现。
- 评审页悬停/选中高亮通过 `z-index` 抬高元素，重叠时可能盖住文本框（待修）。
- 评审页固定 1120×630 逻辑宽度，窄窗口只显示一部分并出现横向滚动（待做整体缩放）。
- 图片编辑仅支持位置/尺寸/alt；文本框不支持富文本；图表单数据点编辑、表格单元格编辑尚未实现。
