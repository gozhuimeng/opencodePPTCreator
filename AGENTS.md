# OpenCodePPTCreator 项目协作约定

## 公开信息边界（默认不公开未完成内容）

- **可以公开**：已经完成开发并验证的功能、用法、接口与数据格式、已落地的设计说明、测试结果、当前版本事实。
- **默认不公开**：未完成或规划中的功能、下一步计划/路线图、设计理念与未落地的权衡、未验证的环境/平台、已知限制与问题清单、内部讨论、发布与版本升级计划。
- **未完成内容只记录在 `docs/local/`**（已加入 `.gitignore`）。不要写入 `README.md`、`CHANGELOG.md`、`src/`、`test/`、`examples/` 等被跟踪/可能公开的文件，也不要写入 npm 包内容、提交说明或对外消息。
- 只有维护者**主动明确声明**“这部分可以公开”时，才把对应内容从 `docs/local/` 移入公开文档；不要自行推断可以公开。
- 公开文档只描述当前版本实际存在的行为与用法；不写“未来将支持”“后续会…”“尚未实现…”等前瞻或未完成内容。
- `CHANGELOG.md` 会被提交并在发布时随 npm 包公开，其中 `[Unreleased]` 同样视为公开内容：只允许记录**已完成并验证**的变更，不写计划、未验证事项或已知限制（这些只写 `docs/local/NOTES.md`）；发版时将 `[Unreleased]` 收口为对应版本段落。
- 推送到公开远程仓库前检查 git 历史：提交历史中旧版本的文档同样公开可见；如果历史中包含内部路径、未完成计划或设计讨论，先与维护者确认是否压缩/重写为干净的公开历史再推送。

## 版本与发布

- 版本号以 `package.json` 为准；版本变更与发布节奏按维护者指示执行，修改版本时同步 `package-lock.json`、`CHANGELOG.md` 与 README 状态。
- 不执行 `npm publish`，除非维护者明确要求。
- 保持包名 `@zephyr.m/opencode-ppt-creator`、插件 id `opencode-ppt-creator`、工具命名空间 `ppt` 与 `decks/<name>/` 结构稳定。

## 开发与提交

- 纯 Node.js ESM；`src/` 为源码，`npm run build` 通过 esbuild 生成跟踪的 `dist/index.js` 与 `dist/cli.js`。
- 改动后运行 `npm test` 与 `npm run build`；对外行为变更同步更新公开文档中“已完成”的部分与 `CHANGELOG.md` 的 `[Unreleased]`（不要写未完成计划）。
- 提交信息使用 conventional commit 风格；测试/临时产物放 `/tmp/opencode/`，不污染仓库。
