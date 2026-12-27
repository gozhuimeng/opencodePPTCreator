# Changelog

本项目的版本管理约定见 [README.md](./README.md) 的“版本策略”：

- `0.0.x`：开发测试版本，仅通过本地路径加载到 OpenCode，不发布 npm。
- `0.1.0`：预留给首个功能完成的里程碑，需维护者确认后再升级。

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
