# 评审页与批注

## 启动评审页

```bash
opencode-ppt review --base <项目目录> --deck main
# 可选：--port 4173  --host 127.0.0.1
```

也可以用 npx 直接运行：

```bash
npx -y -p @zephyr.m/opencode-ppt-creator opencode-ppt review --base <项目目录> --deck main
```

终端会输出访问地址（默认 `http://127.0.0.1:4173/`），服务只监听本机。

## 页面交互

- 左侧逐页展示幻灯片；点击任意元素或子目标即可选中，右侧显示元素 id、类型、坐标与内容摘要。
- 右侧填写批注类型（修改请求 / 提问 / 备注）、作者与说明，支持快捷标签预填。
- 提交后立即写入 `decks/<deck>/annotations.json`，并同步更新静态 `out/review.html`。
- 页面每 2.5 秒自动拉取最新状态，窗口重新聚焦时也会刷新；模型修改后内容与批注状态自动更新，同时保留当前选中与正在填写的草稿。
- 有未解决批注的元素右上角显示橙色数字角标；可按“未解决 / 全部”筛选，并标记为已解决。
- 页面顶部显示当前 revision 与 PPTX 同步状态，并列出当前幻灯片、元素与未解决批注数量。

## 静态评审页

直接打开 `decks/<deck>/out/review.html` 也可预览和点选元素：页面使用内嵌的 spec 与批注快照，新增批注保存在浏览器内存中，需要通过“下载批注 JSON”覆盖 `decks/<deck>/annotations.json`。推荐使用本地评审服务自动写回。

## 子目标批注（`part`）

批注默认指向整个元素；图表与表格支持精确到子目标，此时必须同时提供 `target`（父元素 id）：

| `part` | 含义 | 对应编辑 op |
|---|---|---|
| `value:<index>` | 图表第 index 个数据点（饼图为扇区），`index` 从 0 开始 | `set_chart_point { id, index, value }` |
| `label:<index>` | 图表类别文字 / 饼图图例项 | `set_chart_point { id, index, label }` |
| `cell:<row>,<col>` | 表格单元格（表头行为 0） | `set_table_cell { id, row, col, text }` |

- 可点击的子目标：柱体/数值文本、类别标签、折线数据点/数值标签、饼图扇区、饼图图例、表格单元格。
- 选中子目标后，侧栏显示说明（如 `数据点 #2 编辑 · 当前值 18`、`单元格 R3C2 · 流程自动化`），并提供“改选整个图表/表格”返回元素级。
- 界面上编号按 1 开始显示，存储的索引仍为 0 开始。

## 批注工具（`ppt_annotations`）

| action | 说明 |
|---|---|
| `list` | 返回批注；`status` 默认 `open`，可选 `resolved` / `all` |
| `add` | 新增批注：`instruction` 必填；提供 `target`（元素 id）或 `slide`（整页批注）；可选 `part`、`kind`、`author` |
| `reply` | 给批注追加回复（`id` + `text`） |
| `resolve` | 将批注标为已解决（`id`，可选 `resolution`） |
| `delete` | 删除批注（`id`） |

批注记录字段：`id`、`slide`、`target`、`part`、`kind`、`author`、`instruction`、`status`、`createdAt`、`replies`、`resolution`。

推荐闭环：`list`（未解决）→ 用一次 `ppt_apply` 批量落实修改 → 逐条 `resolve`。
