# Feature Specification: Replace Desktop UI Frame

**Feature Branch**: `002-replace-desktop-frame`

**Created**: 2026-11-18

**Status**: Draft

**Input**: User description: "开发一套用来替代当前桌面UI的frame，做到可以完全删除原来的frame，新的frame将打破旧frame的layout和IA"

## Clarifications

### Session 2026-11-18

- Q: 删除旧 frame 之前，哪些桌面功能面必须已在新 frame 下完全可用？ → A: 全量 parity，但插件市场（plugin market）不在范围内、可删除；其余所有已发布桌面功能面均须在新 frame 下可用后才删除旧 frame。
- Q: 新 frame 的目标 IA 与 layout 是否已有明确设计？ → A: 需要先设计；但设计依赖先整理出所有功能面及其所需能力/服务接口，整理出来之前难以设计，仍应先设计。

### Session 2026-12-03

- Q: 针对 ForWork 面向领域从业者的本地办公工作台定位，固定的三栏 document-first 布局与全量平铺 50 个编码代理表面是否过度臃肿？ → A: 是。以「双态自适应工作台（Stage-Adaptive Workbench）」替代固定三栏：无打开文档时进入探索/录入态（折叠空画布，对话区为唯一视觉容器并随窗口居中扩展：`.chat-inner` 宽 `min(100% − 2 × 32px, 1280px)`，`1440px` 左轨展开时约 `1136px`），打开文档/台账后进入文档舞台态（左侧栏默认自动折叠，画布占主舞台 `≥640px` / `1440px` 下默认 `1040px`，右侧对话 `400px` 可调 `340–520px` 且可折叠），左侧栏改为 Claude Code 式项目 → 会话树（`frame.rail.workspaces`），项目文件以 `files` 画布标签承载（`ui-sidebar-files`，`kind: 'files'`、`scope: 'session'`、`ctx.canvas.openPage('files', sessionId)`），并将设置保留为 `frame.overlay` 模态框。
- Q: 2026-11-18 的全量 parity 口径如何在不牺牲能力的前提下避免主界面膨胀，以及如何处理与宪章原则 I/II 冲突的上游表面？ → A: 采用「分层表面治理（Tiered Surface Governance）」修订 `parity-checklist.md`：25 个 P0 核心办公表面构成主工作台与硬性验收门禁；8 个 P1 场景按需表面仅在触发时出现；15 个 P1 进阶编码代理表面撤出主侧栏与默认对话顶栏，保留在 `/` 命令或 Settings → Advanced 中可达；其余 3 个存量表面（仅绑定旧框架槽位的 `ui-entry-customization`，以及违反宪章原则 I/II 的云端账号/日志上传表面 `ui-settings-account` 与 `ui-settings-session-log`，连同 `ui-settings-models` 中的 `deepseek-official` 登录引导）与 `ui-plugin-market` 一并排除在新框架范围之外。

## User Scenarios & Testing *(mandatory)*

### User Story 1 - New Frame Becomes the Desktop Shell (Priority: P1)

The desktop client presents a new UI frame as its shell: a Stage-Adaptive Office Workbench with new layout, new information architecture (IA), unified project-and-file navigation, and tiered panel organization that deliberately break the old frame's layout and IA. A user launches the app into a clean Explore Mode for intake and transitions seamlessly into Document Stage Mode when opening or generating documents, reaching every P0 Core Office surface in primary chrome and every retained P1 surface through its designated on-demand entry.

**Why this priority**: The frame is the entry point for every other surface; without it no other work is demonstrable, and it is the first independently shippable slice.

**Independent Test**: Launch the desktop app with the new frame active and verify Explore Mode and Document Stage Mode transitions, zero-remount conversation persistence, and reachability of all retained surfaces per `parity-checklist.md`, without relying on the old frame.

**Acceptance Scenarios**:

1. **Given** the new frame is the active shell and no artifact tab is open, **When** a user launches the desktop app, **Then** the app renders Explore Mode (`frame.canvas` collapsed, `frame.chat` expanded as a single visual container with a centered `min(100% − 2 × 32px, 1280px)` inner column, `frame.rail` showing the project → session tree) rather than the old three-column `AppFrame` or an empty document placeholder.
2. **Given** the new frame is active, **When** a user opens a workspace file from the `files` canvas tab (`ctx.canvas.openPage('files', sessionId)`) or opens a deliverable, **Then** the app transitions to Document Stage Mode (`frame.canvas` takes the flexible center stage, `frame.rail` auto-collapses unless pinned, `frame.chat` docks on the right without unmounting) and every P0 Core Office surface is directly reachable while retained P1 surfaces remain reachable via `/` commands or Settings.

---

### User Story 2 - Core Capabilities Work Through the New Frame (Priority: P2)

A user opens, edits, and saves a document, and converses with the agent, entirely within the new frame. Existing behavior — lossless editing, version-guarded saves, offline local-first operation — is unchanged; the frame changes organization, not capability.

**Why this priority**: The frame is only valuable if the product's core jobs remain fully usable through it.

**Independent Test**: With the new frame active, open a `.docx`/`.xlsx`, edit it, save it, and run an agent conversation; verify no loss of existing editing or session behavior.

**Acceptance Scenarios**:

1. **Given** a document is open in the new frame, **When** a user edits and saves, **Then** the save is lossless and version-guarded exactly as before the swap.
2. **Given** the new frame is active, **When** a user starts an agent conversation, **Then** the conversation and its session log behave as before the swap, and active document/selection context is attachable from Stage Mode into the composer.

---

### User Story 3 - Old Frame Is Completely Removed (Priority: P3)

The old frame is deleted in a single, reviewable, revertible step. After deletion, no shipped surface reaches the old frame — no fallback, compatibility shim, or residual layout code — and the app still launches and works end to end.

**Why this priority**: Complete removal is the stated goal of the feature and is gated on Stories 1 and 2 being verified first.

**Independent Test**: After the deletion step, run the removal verification and a full end-to-end launch/edit/save/chat pass; verify zero reachable references to the old frame and that the app still works.

**Acceptance Scenarios**:

1. **Given** the new frame is verified working, **When** the old frame deletion step is applied, **Then** no shipped surface references the old frame (verified by an executed check, not inspection).
2. **Given** the old frame is removed, **When** the deletion step is reverted, **Then** the product returns to the pre-deletion state with no data loss.

---

### Edge Cases

- A user has an open document in an existing session when the frame is replaced: the document must remain open and editable in Document Stage Mode because durable state lives in the session log, not the frame.
- Transitioning from Explore Mode to Document Stage Mode and back (opening the first artifact tab or closing the last one) must never unmount `ui-conversation`, lose an unsent composer draft, or interrupt an active streaming turn.
- Opening Settings from `frame.rail.settings` opens a modal in `frame.overlay` without mutating `activeCanvasKey`, so opening Settings in Explore Mode never reveals an empty canvas and opening Settings in Stage Mode keeps the active workbook underneath.
- During the additive window (before US3 removal), both frames coexist without violating `ui-slots`' single-owner `root` rule: `@forwork/client-ui-frame` is added to `packages/bundle/web-app/cordis.patch.yml` with `disabled: true` while `ui-layout` remains active by default, and a temporary `--patch` overlay (`packages/client/ui-frame/frame-preview.overlay.yml`) disables `ui-layout`, `ui-sidebar`, and `ui-sidebar-right` while enabling `@forwork/client-ui-frame` for independent verification. In the US3 removal step, `@forwork/client-ui-frame` becomes enabled by default and the old frame packages plus `packages/client/ui-frame/frame-preview.overlay.yml` are deleted in one revertible commit.
- An accidental reference to the old frame after deletion must be caught by the executed check, never silently fall back.
- Unsaved edits at the moment of transition must follow the existing version-guard rules; no path may silently overwrite another actor's change.

## Requirements *(mandatory)*

### Functional Requirements

- **FR-001**: The desktop client MUST present the new UI frame (Stage-Adaptive layout, purified IA, unified project-and-file navigation, and tiered panel organization) as its sole shipped shell.
- **FR-002**: The new frame MUST break the old frame's layout and IA; preserving the old navigation structure or visual layout is not required.
- **FR-003**: Users MUST be able to reach every retained desktop surface according to Tiered Surface Governance in `parity-checklist.md` (derived from the 51 inventoried product surfaces in `surface-inventory.md` — 48 retained plus 3 excluded in the table, alongside separately removed `ui-plugin-market` for 4 excluded surfaces in total): all 25 P0 Core Office surfaces directly in primary workbench chrome (project rail, artifact stage, AI assistant, active-only status bar, modal Settings), all 8 P1 Contextual surfaces on demand when triggered, and all 15 P1 Advanced coding-harness surfaces via `/` commands, Settings → Advanced, or developer diagnostics without polluting primary chrome (for excluded surfaces, see FR-009).
- **FR-004**: The new frame MUST land additively: it MUST be delivered and verified as an independent working surface before the old frame is removed.
- **FR-005**: The old frame MUST be removable in a single, reviewable, revertible step; after removal, no shipped surface MAY reach the old frame (no fallback path, compatibility shim, or residual layout code).
- **FR-006**: The removal MUST be verified by executed checks, not by inspection; the check MUST scan (a) direct imports of old-frame packages in shipped client sources, (b) dependency rows in published package manifests, (c) bundle wiring rows in `cordis.patch.yml` for deleted old-frame and retired packages, (d) the old service names `ctx.layout`, `ctx.sidebarRight`, `ctx.sidebarRightTabs`, (e) desktop `cordis.patch.yml` bundle wiring confirming unwired `ui-settings-account` and `ui-settings-session-log` are absent, and (f) shipped client sources confirming zero residual `--dsh-sidebar-*` CSS variables; documentation and test files are not scanned. The replacing injected services are fixed in `contracts/frame-services.md`.
- **FR-007**: Durable state MUST remain in the session log; the frame swap MUST NOT make any durable state frame-owned, and open documents MUST survive the transition. Artifact tab presentation identity and active document/selection context are runtime objects defined in `data-model.md`, not persisted frame state; durable open/close events remain owned by the session projection through the `ctx.canvas` close-handler contract.
- **FR-007a**: Before old-frame deletion, the new frame MUST provide injected Cordis services replacing `ctx.layout`, `ctx.sidebarRightTabs`, and `ctx.sidebarRight` with the behavior contract in `contracts/frame-services.md` (`ctx.frameNavigation`, `ctx.canvasTabs`, `ctx.canvas`). Retained plugins MUST NOT import frame or another feature plugin's `/client` module for these values.
- **FR-008**: Existing product behavior — lossless editing, version-guarded saves, offline local-first operation — MUST be preserved through the swap; the frame changes organization, not panel capability. Tab arbitration (`extension > builtin > fallback`), unique definition ids, thunked titles, dirty-close veto, draft flush, durable close emission, and legacy-format tab replacement MUST behave equivalently under `ctx.canvas` (see `contracts/frame-services.md`).
- **FR-008a**: The active document/selection context pill in US2/SC-005 is a **new capability** with a defined transient object (`ActiveDocumentSelection`) and injected service (`ctx.canvasSelection`) per `contracts/frame-services.md`. `ui-office-editor` publishes it; `ui-reference` consumes it through its own inject/hook; neither persists selection-only changes to the session log.
- **FR-009**: Out-of-scope and Constitution-incompatible surfaces are excluded from the new frame and are not required to be reachable: `ui-plugin-market` (removed), `ui-entry-customization` (retired because its old-frame target slots are removed), and the upstream cloud account / session-log upload surfaces `ui-settings-account` and `ui-settings-session-log` — plus the cloud-coupled `deepseek-official` onboarding inside `ui-settings-models` and the `shell.overlay` (`chat.quota-notice`) seat inside `ui-chat`, which are explicitly excluded/disabled in ForWork desktop alongside `ui-settings-account` cloud quota UI per Constitution Principles I and II.
- **FR-010**: The feature MUST first produce two artifacts before frame implementation: (a) an inventory of shipped desktop surfaces and the capabilities each needs to function, and (b) a reviewed target IA/layout design built from that inventory; reviewed means a sign-off by the design owner and engineering, recorded in `ia-design.md`.
- **FR-011**: External or optional plugins that target the old frame's slot keys (`sidebar.*`, `rightbar`, `shell.*`, and the old `main` panel keys) are out of scope for compatibility: those keys lose support in the removal step, the new frame's 12 root-scoped slot keys plus 3 keyed child seats (`frame.canvas.tab.body`, `frame.canvas.tab.title`, `frame.canvas.tab.header` — 15 declared slot keys total) become the documented plugin contract in `contracts/frame-slots.md`, and the break is recorded in the upgrade guide. No compatibility shim for the old keys is retained.

### Key Entities

- **UI Frame**: the desktop shell owning Stage-Adaptive layout, information architecture, navigation, and panel organization; the unit being replaced and, once replaced, the unit being deleted.
- **ArtifactTab**: a session- or global-scoped runtime tab instance named by a renderer `definitionId` and a distinct `contentId`; the unit `ctx.canvas` opens, activates, and closes. Not a persisted entity.
- **ActiveDocumentSelection**: a transient pointer from the active editor tab to the conversation composer, carrying session, tab, document, and selection coordinates; defined in `contracts/frame-services.md` and `data-model.md`.
- **Session**: durable state whose log is the source of truth and whose open-document set must survive the swap.
- **Document**: a first-class session entity that must remain openable and losslessly editable across the swap.

## Success Criteria *(mandatory)*

### Measurable Outcomes

- **SC-001**: 100% of retained desktop surfaces (`25 P0 Core Office + 8 P1 Contextual + 15 P1 Advanced = 48 retained` of the 51 inventoried product surfaces in `surface-inventory.md`, with the remaining `3 Excluded` rows in the table being `ui-entry-customization`, `ui-settings-account`, and `ui-settings-session-log`) are reachable in the new frame through their designated tiered entries without the old layout or IA, and all 4 excluded surfaces in total (those 3 table-excluded surfaces plus the separately removed `ui-plugin-market`) are absent from primary navigation and desktop wiring, counted against `parity-checklist.md`.
- **SC-002**: After the deletion step, an automated check reports zero reachable references to the old frame in the shipped product, per the FR-006 scan scope.
- **SC-003**: A document opened before the swap remains open and losslessly editable after the swap, with no data loss.
- **SC-004**: Reverting the deletion step restores a fully working product with no data loss.
- **SC-005**: The new frame launches and completes the core journeys (Explore Mode intake, Document Stage Mode open/edit/save, agent conversation with active selection context) on both Windows and macOS, verified on the desktop app before the removal step.
- **SC-006**: Across ≥5 cold desktop launches on both Windows and macOS, startup-to-first-render median (`p50`) with the new frame MUST NOT regress by more than `10%` or `100ms` (whichever is smaller) relative to the recorded pre-swap old-frame baseline; Stage-mode drag/resize maintains `≤16.6ms` frame pacing and honors `prefers-reduced-motion: reduce`.

## Assumptions

- Primary product acceptance targets Electron Desktop (Windows and macOS). Because Electron Desktop invokes the shared `packages/bundle/web-app` bundle, replacing and deleting the old frame inside `packages/bundle/web-app` replaces the Web client's frame as well (verified by `DSH_SNAPSHOT=replay pnpm run test:web`); no separate legacy Web frame is retained.
- The new frame is built within the ForWork identity (Principle I: `@forwork` scope, `forwork` branding, no DeepSeek brand or cloud account coupling) and offline local-first guarantees (Principle II).
- Document editing (Univer) and agent conversation capabilities are reused through their existing seams; the swap reorganizes the UI and does not re-implement those capabilities.
- The acceptance criteria that define "verified working" for the new frame (the tiered parity checklist plus the automated reachability check) are finalized during the design/plan phase.
- The old frame removal lands as a single revertible step per Principles V and IX.
- The new frame is designed first: an up-front inventory of shipped surfaces and the capabilities each needs is a prerequisite to the IA/layout design.
- External plugins targeting old-frame slot keys are out of scope; the new frame's 12 root-scoped slot keys plus 3 keyed child seats (`frame.canvas.tab.body`, `frame.canvas.tab.title`, `frame.canvas.tab.header` — 15 declared slot keys total) are the documented plugin contract, and the break is recorded in the upgrade guide.
