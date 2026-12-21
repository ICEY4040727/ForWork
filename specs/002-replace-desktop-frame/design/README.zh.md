# 设计导出

[English](README.md) | 中文

这个目录存放新 frame 的导出视觉设计（FR-010b）。它是**设计参考**，不是构建输入：代码不导入这里的任何内容，也不会新增依赖。

## 这里放什么

- `new-frame-final.html` —— 由 Paper 文件 4 张 D1–D5 主画板通过 `export_jsx` 生成的**只读离线预览快照**（2026-12-22）。在浏览器中打开后可切换 4 张导出画板：Explore Mode、Document Stage Mode — Sheet、Document Stage Mode — Files Tab & Project Menu、Settings Modal Overlay。页面只包含极简画板切换栏与真实 `ui-theme` 令牌样式表；全部视觉均为 Paper 导出的内联样式/令牌，没有手写视觉 CSS/DOM。Paper 是唯一视觉层与 T007 视觉签核对象；结构、插槽与服务契约权威仍在 `../ia-design.md` + `../contracts/` + `../parity-checklist.md`。
- `01-overview.svg` —— 双态自适应 IA 总览画板（探索态与文档舞台态下的 rail / canvas / chat / chrome / status / overlay）。
- `NN-<surface>.png|svg` —— 25 个 P0 核心办公表面各一张画面（以及按需补充的 P1 参考画面），映射关系见 `../parity-checklist.md`。
- `annotations/` —— 难以从图片看出的布局、交互、状态与响应式说明。

命名：补零的顺序前缀 + 功能面 slug，例如 `02-conversation.png`、`07-office-editor.png`。

## Paper

Paper 文件 `01M7W00FZQP71YENPNG7RQRWKF` 是新 frame 的**唯一视觉层**（双态自适应工作台，含 owner 批注 D1–D5）；所有视觉调整只在 Paper 中进行，T007 视觉签核以 Paper 为准。见 `../ia-design.md`（替代早期 50 画板固定三栏草案）：主页面 `New Frame — Stage-Adaptive (D1–D5)` 包含 4 张 D1–D5 主画板——Explore Mode、Document Stage Mode — Sheet、Document Stage Mode — Files Tab & Project Menu、Settings Modal Overlay；3 张已排除表面画板已删除，旧画板页已归档至分隔线下方。已提交的 `new-frame-final.html` 是这 4 张画板的只读导出快照，不是第二套视觉来源：

- Paper 文档：`01M7W00FZQP71YENPNG7RQRWKF`
- 工具决策记录：`.agents/notes/proposed/process/2026-11-18-visual-design-tooling-for-frame-replacement.md`

Paper 只是设计工具，不是运行时或构建依赖，其画板不会被任何代码导入。从 Paper 文件导出的画板在本目录以只读预览快照形式存放；不要手改其中的视觉 DOM/CSS。

## 规则

- 不要在这里自造设计令牌；映射到现有 `--dsw-alias-*` 与 `--dsh-*` 变量（含 `../design-system.md` 中记录的 10 个 `†` 新 frame 令牌）。确实需要的新令牌走 `packages/client/ui-theme`（同一次变更中加入静态条目与语义别名）。
- 每张导出画面都要映射到 `../contracts/frame-slots.md` 中的 slot key 以及 `../ia-design.md` 中的区域。
- 结构变化时更新导出物；已评审的 `../ia-design.md` 是权威。
