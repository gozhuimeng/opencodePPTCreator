# 开发

## 环境

- Node.js `>=20`
- OpenCode `>=2.0.20 <3.0.0`

## 安装依赖与构建

```bash
npm install
npm run build      # 打包 src/plugin.js -> dist/index.js，src/cli.js -> dist/cli.js
npm test           # node --test，55 项单元/集成测试
```

## 本地加载插件

在测试项目的 `opencode.json(c)` 中写入插件目录的绝对路径：

```jsonc
{
  "$schema": "https://opencode.ai/config.json",
  "plugins": ["/absolute/path/to/OpenCodePPTCreator"]
}
```

插件入口为 `package.json` 的 `exports["."] -> ./dist/index.js`。

修改源码并重新构建后：

- 重启 OpenCode 或重载会话，以加载新的工具定义；
- 重启正在运行的 `opencode-ppt review` 进程，以加载新的评审页与 CLI 代码。

## 源码结构

```text
src/
├── plugin.js          # OpenCode V2 插件注册：命名空间 ppt，6 个工具
├── tools.js           # 工具定义、参数 schema 与执行逻辑
├── spec.js            # Deck Spec 默认值、规范化与校验
├── ops.js             # 批量原子编辑 ops
├── compiler.js        # Deck Spec -> PptxGenJS -> .pptx（objectName = 元素 ID）
├── axis.js            # 数值轴刻度算法（导出与预览共用）
├── snapshot.js        # Deck Spec -> SVG -> PNG（单页截图）
├── review.js          # 评审页 HTML/CSS 生成
├── review-client.js   # 评审页浏览器端脚本（内嵌字符串）
├── review-server.js   # 本地评审 HTTP 服务
├── annotations.js     # 批注队列纯函数
├── render.js          # 输出协调、build.json、静态 review 刷新、可选 PDF
├── store.js           # 路径、原子读写、deck/annotations 加载
├── inspect.js         # ppt_inspect 摘要
├── errors.js / color.js / constants.js
└── cli.js             # opencode-ppt CLI
```
