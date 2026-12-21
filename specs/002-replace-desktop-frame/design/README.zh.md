# 设计导出

[English](README.md) | 中文

这个目录存放新 frame 的导出视觉设计（FR-010b）。它是**设计参考**，不是构建输入：代码不导入这里的任何内容，也不会新增依赖。

## 这里放什么

- `new-frame-final.html` —— 双态自适应办公工作台的**已同步双态 HTML 参考稿**（2026-12-20 按 owner 批注 D1–D5 更新）。在浏览器中打开后可一键切换 Explore Mode（`240px` 左轨为 Claude Code 式项目 → 会话树：品牌头、新建会话、添加项目、可展开的项目及其嵌套会话、Settings；`flex: 1` 对话区只有一层视觉容器，居中列宽 `min(100% − 2 × 32px gutter, 1280px)`，在 `1440px` 参考宽度下为 `1136px`，无会话标题头，无空画布占位）与 Document Stage Mode（左轨默认折叠 `0px`、可按需展开至 `240px`，对话停靠栏仅保留 ≤40px 的单行紧凑标题；`flex: 1` 且 `≥640px` 的文档主舞台，带标签栏——`0号台账.xlsx`、`0号台账.pdf` 与「文件 · 销售台账」标签——以及 `ActiveDocumentSelection` 选区上下文胶囊；`400px` 右侧对话停靠栏，可拖动 `340–520px` / 可折叠），并支持顶栏「打开文件标签」演示按钮（从 Explore 进入 Stage 并激活文件标签）、Light/Dark、仅活动时出现的 `frame.status`、`frame.overlay` 中的模态 Settings 页，以及「显示标注」标注层（标出 12 个根插槽 + 3 个带键子插槽 = 15 个插槽键与 25 个 P0 Core Office 表面）。它直接链接 `packages/client/ui-theme/src/styles/` 下的真实样式表，并镜像 `../design-system.md` 的 10 个 `†` 令牌；4 个已排除表面（`ui-plugin-market`、`ui-entry-customization`、`ui-settings-account`、`ui-settings-session-log`）只在排除说明中出现，图例同时注明"未分组移除与多文件夹由 spec 007 交付"。
- `01-overview.svg` —— 双态自适应 IA 总览画板（探索态与文档舞台态下的 rail / canvas / chat / chrome / status / overlay）。
- `NN-<surface>.png|svg` —— 25 个 P0 核心办公表面各一张画面（以及按需补充的 P1 参考画面），映射关系见 `../parity-checklist.md`。
- `annotations/` —— 难以从图片看出的布局、交互、状态与响应式说明。

命名：补零的顺序前缀 + 功能面 slug，例如 `02-conversation.png`、`07-office-editor.png`。

## Paper

源设计存放在 Paper 文件 `01M7W00FZQP71YENPNG7RQRWKF`，已于 2026-12-21 同步到带 owner 批注 D1–D5 的双态自适应工作台（见 `../ia-design.md`，替代早期 50 画板固定三栏草案）。主页面 `New Frame — Stage-Adaptive (D1–D5)` 包含 4 张 D1–D5 主画板——Explore Mode、Document Stage Mode — Sheet、Document Stage Mode — Files Tab & Project Menu、Settings Modal Overlay；3 张已排除表面画板已删除，旧画板页已归档至分隔线下方。已提交的 HTML 参考稿 `new-frame-final.html` 已同步为同一双态布局，是负责人做 T007 视觉签核时评审的产物：

- Paper 文档：`01M7W00FZQP71YENPNG7RQRWKF`
- 工具决策记录：`.agents/notes/proposed/process/2026-11-18-visual-design-tooling-for-frame-replacement.md`

Paper 只是设计工具，不是运行时或构建依赖，其画板不会被任何代码导入。从 Paper 文件导出的画板放在本目录。

## 规则

- 不要在这里自造设计令牌；映射到现有 `--dsw-alias-*` 与 `--dsh-*` 变量（含 `../design-system.md` 中记录的 10 个 `†` 新 frame 令牌）。确实需要的新令牌走 `packages/client/ui-theme`（同一次变更中加入静态条目与语义别名）。
- 每张导出画面都要映射到 `../contracts/frame-slots.md` 中的 slot key 以及 `../ia-design.md` 中的区域。
- 结构变化时更新导出物；已评审的 `../ia-design.md` 是权威。
