# CLI

包内提供 `opencode-ppt` 命令：

```text
opencode-ppt init   [--deck main] [--base <dir>] [--title "..."] [--author "..."] [--overwrite]
opencode-ppt build  [--deck main] [--base <dir>] [--pdf]
opencode-ppt review [--deck main] [--base <dir>] [--port 4173] [--host 127.0.0.1]
opencode-ppt --help
```

## 常用命令

```bash
# 初始化新 deck
opencode-ppt init --base <项目目录> --deck main --title "项目汇报"

# 生成 deck.pptx、review.html 与 build.json
opencode-ppt build --base <项目目录> --deck main

# 启动本地评审服务
opencode-ppt review --base <项目目录> --deck main --port 4173
```

## 参数

| 参数 | 说明 |
|---|---|
| `--base <dir>` | 项目目录，默认当前目录 |
| `--deck <name>` | deck 名称，默认 `main` |
| `--port <port>` | 评审服务端口，默认 `4173`；`0` 表示自动选择空闲端口 |
| `--host <host>` | 评审服务监听地址，默认 `127.0.0.1` |
| `--pdf` | `build` 时尝试用 LibreOffice 同时导出 `out/deck.pdf` |
| `--title <text>` | `init` 时设置的标题 |
| `--author <text>` | `init` 时设置的作者 |
| `--overwrite` | `init` 时重置已有 deck |

没有安装为全局命令时，可用 npx 运行：

```bash
npx -y -p @zephyr.m/opencode-ppt-creator opencode-ppt review --base <项目目录> --deck main
```

`build --pdf` 需要系统存在 `soffice` 或 `libreoffice`；不可用时会返回 warning，PPTX 与评审页正常生成。
