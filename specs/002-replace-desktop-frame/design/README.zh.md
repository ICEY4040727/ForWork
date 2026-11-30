# 设计导出

[English](README.md) | 中文

这个目录存放新 frame 的导出视觉设计（FR-010b）。它是**设计参考**，不是构建输入：代码不导入这里的任何内容，也不会新增依赖。

## 这里放什么

- `01-overview.png` —— 完整 IA 板（rail / canvas / inspector / chrome）。
- `NN-<surface>.png|svg` —— 每个已发布功能面一张画面，顺序与 `../surface-inventory.md` 一致。
- `annotations/` —— 难以从图片看出的布局、交互、状态与响应式说明。

命名：补零的顺序前缀 + 功能面 slug，例如 `02-conversation.png`、`07-office-editor.png`。

## Paper

源设计存放在 Paper 文件 `01M7W00FZQP71YENPNG7RQRWKF`（50 个功能面画板，见 `../ia-design.md`）：

- Paper 文档：`01M7W00FZQP71YENPNG7RQRWKF`
- 工具决策记录：`.agents/notes/proposed/process/2026-11-18-visual-design-tooling-for-frame-replacement.md`

Paper 只是设计工具，不是运行时或构建依赖，其画板不会被任何代码导入。从 Paper 文件导出的画板放在本目录。

## 规则

- 不要在这里自造设计令牌；映射到现有 `--dsw-alias-*` 与 `--dsh-*` 变量。确实需要的新令牌走 `packages/client/ui-theme`（同一次变更中加入静态条目与语义别名）。
- 每张导出画面都要映射到 `../contracts/frame-slots.md` 中的 slot key 以及 `../ia-design.md` 中的区域。
- 结构变化时更新导出物；已评审的 `../ia-design.md` 是权威。
