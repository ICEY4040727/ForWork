# Agent Note: 用仅限开发期的可视化设计工具产出 frame 替换的 IA 设计

Status: proposed

[English](2026-11-18-visual-design-tooling-for-frame-replacement.md) | 中文

## 问题

frame 替换（spec `002-replace-desktop-frame`）要求在实现新 frame 之前产出一份已评审的 IA/layout 设计（FR-010），而新 frame 会有意打破旧的 layout 与 IA（FR-002）。团队需要一种实时的可视化方式去探索并敲定这套 IA，同时不引入产品依赖、不破坏许可证约束、也不制造第二个设计令牌权威。

## Proposal

为本次特性采用一套仅限开发期的可视化设计工作流。它不会向 `package.json`、`pnpm-lock.yaml`、发布产物或应用添加任何东西。

### 工具角色、许可证与托管

| 工具 | 角色 | 许可证 | 说明 |
|------|------|--------|------|
| Paper | 新 frame 的唯一视觉来源；所有视觉调整与 T007 视觉签核都在 Paper 中进行 | — | 本特性使用的实时设计画布。Paper 画板承载当前设计（见 `specs/002-replace-desktop-frame/ia-design.md`）；提交的 HTML 只是 `export_jsx` 导出的只读预览快照 |
| OpenUI | 前置的提示式生成发散 | Apache-2.0 | 产物一次性：基于 Tailwind，不可发布（仓库禁止 Tailwind）。选定的方向要回到真实技术栈重写 |
| Onlook | 可选的、针对真实仓库的实时检查（仅 macOS） | Apache-2.0 | 通过 agent 修改真实文件；在一次性 git worktree 上运行，且绝不提交其改动 |
| Penpot | 未采用——历史上曾作为主画布被考虑 | MPL-2.0 | 参见"Alternatives considered"。仅作为历史/可选参考保留 |
| tldraw | 不采用 | tldraw license | 开发免费、生产收费，与依赖许可证规则冲突 |

### 产物形式

评审用的设计以 `specs/002-replace-desktop-frame/ia-design.md`（双态自适应工作台 IA，结构/插槽/服务权威）、`specs/002-replace-desktop-frame/design-system.md`（令牌表）、`contracts/` + `parity-checklist.md` 以及 `specs/002-replace-desktop-frame/design/` 目录形式提交。Paper 是**唯一视觉层**：布局、间距、色彩、字号和控件样式都在 Paper 中创作，T007 视觉签核以 Paper 为准。`design/new-frame-final.html` 是由 Paper 4 张 D1–D5 主画板 `export_jsx` 导出的只读离线预览快照（极简画板切换栏 + 真实 `ui-theme` 令牌样式表；无手写视觉 CSS/DOM）。运行时 CSS 令牌由 `packages/client/ui-theme` 维护。每个设计区域都要映射到 `contracts/frame-slots.md` 中的 slot key。

本次 frame 替换移除六个包：`ui-layout`、`ui-sidebar`、`ui-sidebar-right`、`ui-dockkit`、`ui-plugin-market`、`ui-entry-customization`。设计同时排除 `ui-settings-account` 与 `ui-settings-session-log`。

### 评审门槛

设计负责人与工程共同批准 `ia-design.md`、`design-system.md` 与导出产物（已同步的 `design/new-frame-final.html` 及 `parity-checklist.md`）。该批准是解锁 frame 实现（任务 T007+）的门槛。

不引入设计令牌管线。`packages/client/ui-theme/src/styles/` 仍是 `--dsw-*` 的唯一权威。新 frame 复用现有 `--dsw-alias-*` 与 `--dsh-*` 令牌；`design-system.md` 记录的 10 个 `†` 新 frame 令牌（`--dsw-alias-bubble-user`、`--dsw-alias-bubble-assistant`、`--dsw-alias-accent`、`--dsw-alias-doc-surface`、`--dsw-glass-window`、`--dsw-glass-panel`、`--dsw-glass-canvas`、`--dsw-glass-line`、`--dsw-glass-shadow`、`--dsh-radius-control`）已通过现有 `ui-theme` 流程加入（同一次变更中加入静态条目与语义别名）。以后确实需要的新令牌同样走该流程。

## Alternatives considered

- **以 Penpot 文件为唯一来源。** 已否决：评审会依赖外部工具，产物也难以离线归档。当前 v1.2 模型以 Paper 为唯一*视觉*来源，并提交只读 `export_jsx` 快照供离线预览；结构/插槽/服务与运行时令牌分别由文档和代码权威维护。
- **从 Penpot 到 `ui-theme` 的设计令牌管线。** 会制造第二个令牌权威、增加构建与门槛机制；本特性只需要 10 个 `†` 令牌，按常规 `ui-theme` 变更流程加入即可。
- **把可视化编辑器（Puck，MIT）嵌入产品。** 那是新的用户能力，涉及权限、状态与持久化，不属于设计工具，需要单独规范。
- **以 tldraw 作设计画布。** 生产使用需付费许可证，与已发布依赖的许可证约束冲突。
- **以 Onlook 为主工具。** 其桌面版目前仅支持 macOS，而产品目标是 Windows 与 macOS；Paper 是跨平台选择。
- **用 OpenUI 直接生成生产代码。** 产物基于 Tailwind 且不成熟；只作前置发散。

## Acceptance criteria

- `ia-design.md`、`contracts/` 与 `parity-checklist.md` 承载结构/插槽/服务权威（15 个插槽键、25 个 P0 核心表面、4 个排除表面）；Paper 是唯一视觉来源与 T007 视觉签核对象，`design/new-frame-final.html` 只是其只读导出预览快照，不是第二套视觉来源。
- 每个设计区域都映射到 `contracts/frame-slots.md` 中的 slot key。
- 采用这些工具不产生任何 `package.json`、`pnpm-lock.yaml`、发布产物或源码改动。
- 不存在设计令牌管线；`ui-theme` 仍是唯一令牌权威（10 个 `†` 令牌通过常规 `ui-theme` 变更加入）。

## Risks

- **Onlook 通过 agent 修改真实文件** —— 使用一次性 worktree；绝不提交；只把产出当截图。
- **托管版 Paper 需要设计用途的云账号** —— 可接受，因为它不是产品；需要离线设计时自托管。
- **OpenUI 产物基于 Tailwind、不可发布** —— 仅作发散；回到真实技术栈重写。
- **画布代码** —— 设计画布是独立工具；绝不把其代码复制进产品。
- **Windows 开发者** —— Onlook 桌面版仅支持 macOS；改用 Paper 与已提交的导出物。
- **设计与 slot 漂移** —— 每个区域都映射到 slot key，不要自造令牌；IA 变化时更新 `ia-design.md`。
