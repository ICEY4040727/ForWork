# New Frame IA / Layout Design (FR-010b)

Status: **Revised final direction (updated 2026-12-03): Stage-Adaptive Office Workbench, Tiered Surface Governance, frosted material, full Welcome tokens.** This revision supersedes the 2026-11-20 fixed-split `240 + 764 + 436` draft and removes coding-harness chrome bloat while preserving every core office capability and the single-step old-frame removal contract.

Inputs: [`surface-inventory.md`](surface-inventory.md) (authoritative enumeration of previously shipped surfaces), [`contracts/frame-slots.md`](contracts/frame-slots.md) (slot composition rules), [`research.md`](research.md) (decisions), [`spec.md`](spec.md) (Clarifications Session 2026-12-03).

## 1. Purpose

This document defines the new desktop frame's information architecture, dual-mode region geometry, tiered surface placement, and slot topology for ForWork's local-first office workbench. It is the structural authority for `@forwork/client-ui-frame` and the review gate for tasks T007 and later.

## 2. Product ontology and design principles

ForWork serves domain practitioners (for example, project engineers, analysts, and operations staff) who start from raw local source files (PDFs, legacy workbooks, Word drafts), reason through restructuring logic with an AI assistant in natural language, and iterate on live multi-sheet `.xlsx`/`.docx` deliverables saved losslessly on disk. The primary chrome reflects exactly three user-facing objects — **Project & Files**, **Active Document Stage**, and **AI Assistant** — rather than exposing coding-agent harness primitives (`Trajectory`, `Subagent`, `Team`, `Schedules`, `Terminal`, `Plugins`) at top level.

- **Stage-Adaptive Workbench (Explore ↔ Stage).** Layout mode is derived solely from whether an artifact tab is active for the current Session (`activeCanvasKey !== null`). `activeCanvasKey` is a renderer-kind projection of `ctx.canvas.activeTab.definitionId`, not a document instance id; the active instance is a session-/global-scoped `ArtifactTab` owned by `ctx.canvas` ([`data-model.md`](data-model.md)). With zero active artifacts (**Explore / Intake Mode**), `frame.canvas` collapses to `0px` and `frame.chat` expands to fill the main area for source-file intake and schema discussion; once a document or preview opens (**Document Stage Mode**), `frame.canvas` claims the flexible center stage (`≥640px`, default `1040px` at `1440px` viewport) and `frame.chat` docks on the right (`400px`, resizable `340–520px`, collapsible).
- **Single-slot conversation persistence.** `frame.chat` stays mounted in one `single` root slot across Explore and Stage transitions in a constant `[frame.rail] [frame.canvas] [frame.chat]` DOM order, so `ui-conversation` never unmounts and never loses composer drafts, scroll position, or streaming state.
- **Unified project rail.** Top-level left navigation contains only workspaces/sessions (`frame.rail.workspaces`), project files (`frame.rail.files`), and a pinned Settings trigger (`frame.rail.settings`). `Schedules` and `Plugins` are removed from top-level rail navigation, and the rail auto-collapses on initial Explore → Stage entry unless user-pinned so spreadsheets receive maximum horizontal width.
- **Pure artifact canvas.** `frame.canvas` and `frame.canvas.tab` host user documents, previews, and on-demand artifact views — never an empty "document home" placeholder and never Settings pages. Tab bodies/titles/headers register as the keyed child seats `frame.canvas.tab.{body,title,header}`; the strip is data-driven from `ctx.canvas.openTabs` and tab lifecycle crosses packages through the injected `ctx.canvasTabs` / `ctx.canvas` services ([`contracts/frame-services.md`](contracts/frame-services.md)), not through another feature plugin's `/client` module.
- **Modal Settings and transient overlays.** Settings opens in `frame.overlay` as a modal dialog from `frame.rail.settings`, preserving `ui-settings-general`'s modal composition seam, keeping `frame.canvas` pure, and allowing open spreadsheets to remain visible underneath. Dialogs, pickers, context menus, `/` command palette, toasts, and drag feedback also mount in `frame.overlay`.
- **Tiered surface governance.** The **51 inventoried product surfaces** split into **48 retained** (**25 P0 Core Office** + **8 P1 Contextual** + **15 P1 Advanced / Demoted**) plus **3 Excluded** in the table (`ui-entry-customization`, `ui-settings-account`, `ui-settings-session-log`), alongside the separately removed `ui-plugin-market` (**4 excluded surfaces in total**). P0 surfaces define the clean primary workbench; P1 Contextual surfaces appear only when triggered; P1 Advanced coding-harness surfaces remain reachable via `/` commands or Settings → Advanced without cluttering primary chrome.
- **No frame-owned durable state.** The frame holds ephemeral viewing state only; the session log remains the single source of truth for sessions and the open-document set (FR-007).
- **Existing tokens.** The frame consumes `--dsw-*` semantic tokens and `--dsh-*` frame geometry tokens from `packages/client/ui-theme`; it adds no second token source.

## 3. Shell and dual-mode geometry

### 3.1 Mode derivation and region widths

Reference desktop window width: `1440px`. Mode is a pure projection of `activeCanvasKey`: Explore Mode when `activeCanvasKey === null`, Document Stage Mode when `activeCanvasKey !== null`.

| Region | Slot | Explore Mode (`activeCanvasKey === null`) | Document Stage Mode (`activeCanvasKey !== null`) | Position |
|--------|------|-------------------------------------------|--------------------------------------------------|----------|
| Title bar | `frame.chrome` | `40px` high | `40px` high | top, full width |
| Project rail | `frame.rail` | `240px` wide (default open; collapsible to `0px`) | `0px` default (auto-collapsed unless pinned); `240px` when open | left, below title bar |
| Artifact stage | `frame.canvas` | `0px` (collapsed; no empty home) | `flex: 1` (`min-width: 640px`; `1040px` rail-closed / `800px` rail-open / `1440px` focus) | center |
| AI assistant | `frame.chat` | `flex: 1` (`1200px` rail-open / `1440px` rail-closed; inner reading measure `800px`; non-collapsible) | `400px` default (`340–520px` user-resizable; collapsible to `0px`) | right |
| Status bar | `frame.status` | `28px` high when active; `0px` hidden when idle | `28px` high when active; `0px` hidden when idle | bottom, full width |

At `1440px` width, the standard horizontal budgets are:

- **Explore Mode (rail open):** `240 (rail) + 0 (canvas) + 1200 (chat, 800px centered measure) = 1440px`.
- **Stage Mode default (rail auto-collapsed, chat docked):** `0 (rail) + 1040 (canvas) + 400 (chat) = 1440px`.
- **Stage Mode with rail expanded:** `240 (rail) + 800 (canvas) + 400 (chat) = 1440px`.
- **Stage Mode focus (rail collapsed, chat collapsed):** `0 (rail) + 1440 (canvas) + 0 (chat) = 1440px`.

### 3.2 Shell diagrams

**Explore / Intake Mode (`activeCanvasKey === null`)**

```text
┌────────────────────────────────────────────────────────────────────────────┐
│ frame.chrome · 40px · window controls · workspace title · rail toggle      │
├──────────────┬─────────────────────────────────────────────────────────────┤
│ frame.rail   │ frame.chat · flex: 1 (1200px; centered 800px measure)       │
│ 240px        │                                                             │
│              │ Intake & reasoning workspace                                │
│ [New Session]│                                                             │
│              │   • Drop source PDFs / legacy Excel / Word files            │
│ Sessions     │   • Frame schema, rules, and deliverable plan with AI       │
│ (workspaces) │   • Wide markdown tables & deliverable links                │
│ ──────────── │                                                             │
│ Project      │   [Composer: drop/attach · @file · model · send]            │
│ Files        │                                                             │
│ (.pdf/.xlsx) │   (frame.canvas collapsed to 0px — no empty document home)  │
│              │                                                             │
│ ──────────── │                                                             │
│ Settings     │                                                             │
├──────────────┴─────────────────────────────────────────────────────────────┤
│ frame.status · 28px · active jobs only · hidden (0px) when idle            │
└────────────────────────────────────────────────────────────────────────────┘
```

**Document Stage Mode (`activeCanvasKey !== null`, default rail auto-collapsed)**

```text
┌────────────────────────────────────────────────────────────────────────────┐
│ frame.chrome · 40px · window controls · rail toggle · title · chat toggle  │
├───────────────────────────────────────────────────┬────────────────────────┤
│ frame.canvas · flex: 1 (1040px; ≥640px floor)     │ frame.chat · 400px     │
│                                                   │ (340–520px resizable)  │
│ frame.canvas.tab: [0号台账.xlsx*] [0号台账.pdf]   │                        │
│ ───────────────────────────────────────────────── │ Co-editing copilot     │
│ Active artifact stage (Univer Sheets / Docs /     │                        │
│ PDF preview / Deliverables review)                │   transcript           │
│                                                   │   approvals, questions │
│   • Live multi-sheet formulas & cell selection    │   turn tails           │
│   • Lossless version-guarded in-place save        │                        │
│   • Toggle rail (240px) or collapse chat (1440px) │   [Active: 0号台账!D:F] │
│                                                   │   [Composer]           │
├───────────────────────────────────────────────────┴────────────────────────┤
│ frame.status · 28px · active jobs only · hidden (0px) when idle            │
└────────────────────────────────────────────────────────────────────────────┘
```

## 4. Region roles

### 4.1 Title bar (`frame.chrome`)

The title bar occupies `frame.chrome` at `40px` across the top. It carries platform window controls in `frame.chrome.leading`, the active workspace/document title in the center, and compact shell controls in `frame.chrome.trailing` (rail toggle, Stage-mode chat dock toggle, and active-file quick action when relevant). It publishes the `--dsh-frame-*` clearance geometry that the rail, canvas, and conversation panel read to clear the native title bar.

### 4.2 Project rail (`frame.rail`, `frame.rail.workspaces`, `frame.rail.files`, `frame.rail.settings`)

The left rail occupies `frame.rail` at `240px` when expanded and `0px` when collapsed. It renders an optional brand header above three core project-navigation zones, top to bottom:

- **Brand header (`frame.rail`, `list` slot):** Optional official brand mark (`ui-brand-official` in official build profiles), rendered at the top of `frame.rail` above `frame.rail.workspaces`.
- **Workspaces & Sessions (`frame.rail.workspaces`, `single` slot):** Owned exclusively by `ui-workspace` (New Session action, workspace switcher, and session list).
- **Project Files (`frame.rail.files`, `single` slot):** The active workspace's file tree (`ui-sidebar-files`) with file context actions (`ui-file-actions`, `ui-open-in-app`). Clicking any `.xlsx`, `.docx`, `.pdf`, image, or text file opens or activates it directly in `frame.canvas.tab`; files can also be dragged or `@`-referenced into `frame.chat`.
- **Footer (`frame.rail.settings`, `single` slot):** A single Settings trigger pinned to the bottom of the rail (including the migrated indicator badge) that opens the Settings modal in `frame.overlay`.

`Schedules`, `Plugins`, and `Documents` do not exist as separate top-level rail navigation items. On the first Explore → Stage transition, the rail auto-collapses to `0px` unless the user explicitly pinned/expanded it (`navigationPinned`), keeping wide spreadsheets unobstructed while leaving one-click rail access in `frame.chrome` and via keyboard shortcut.

### 4.3 Artifact stage (`frame.canvas`, `frame.canvas.tab`)

`frame.canvas` is a pure document and artifact stage. In Explore Mode (`activeCanvasKey === null`), `frame.canvas` renders at `0px` so the user never stares at an empty document placeholder. In Document Stage Mode (`activeCanvasKey !== null`), `frame.canvas` renders `frame.canvas.tab` (the artifact tab strip) above the active surface: live Univer `.xlsx`/`.xlsm`/`.docx`/`.docm` editors (`ui-office-editor`), source material previews (`.pdf`, markdown, text, images via `ui-sidebar-documentpreview`), deliverable/plan review tabs, and on-demand advanced views (`/terminal`, `/browser`, `/schedule`, subagent transcript). One tab is active at a time; there is no split-tree docking. Tab instances are `ArtifactTab` objects owned by `ctx.canvas` (see [`data-model.md`](data-model.md) and [`contracts/frame-services.md`](contracts/frame-services.md)): a tab chip identifies a `contentId` instance (`0号台账.xlsx` vs `汇总表.xlsx`), not just a renderer kind, and carries a `session`/`global` scope so switching Sessions cannot silently reuse another Session's active document. The canvas uses the higher-opacity `glass-canvas` surface so spreadsheets and long-form documents stay legible over the frosted shell.

### 4.4 AI assistant (`frame.chat`)

`frame.chat` hosts `ui-conversation` in a single persistent root slot across both modes. In Explore Mode it fills the main viewport (`flex: 1`, centered reading and composer measure `--dsh-frame-chat-measure: 800px`) for source-file intake, schema design, and reviewing structured AI outputs. In Document Stage Mode it docks on the right at default `400px` (user-resizable between `340px` and `520px`, and collapsible to `0px` for full-width spreadsheet inspection). The default header omits coding-harness clutter (`Chat | Trajectory` toggle, permanent `Jobs` button, `Agent preset`, `Subagent catalog`, `Schedule catalog`); those remain accessible only on demand via `/` commands or Settings → Advanced.

### 4.5 Status bar (`frame.status`)

The status bar occupies `frame.status` at `28px` across the bottom and renders only when background jobs (`ui-jobs`) or active system status indicators exist. When idle it collapses to `0px` and consumes zero vertical space.

### 4.6 Overlays (`frame.overlay`)

Overlays mount in `frame.overlay` above every region and position against the window so panel scrolling never clips them. `frame.overlay` hosts the **Settings modal** (`ui-settings-general` and its sections), directory pickers (`ui-directory-picker-browse`, `ui-directory-picker-native`), the `/` command palette (`ui-commands`), context menus (`ui-context-menu`, `ui-file-actions`), the keyboard shortcuts reference (`ui-shortcuts`), toasts (`ui-open-in-app`, `ui-workspace`), confirmation dialogs, and file-drop feedback (`ui-file-drag`). Modal dialogs trap focus and close on Escape; menus close on Escape and outside pointer press; closing returns focus to the invoking control.

## 5. Tiered surface governance and placement

Placement follows a surface's user role and visibility tier rather than forcing all coding-harness surfaces into primary chrome. [`parity-checklist.md`](parity-checklist.md) is the authoritative per-surface mapping across all **51 inventoried product surfaces** from [`surface-inventory.md`](surface-inventory.md) (`25 P0 Core + 8 P1 Contextual + 15 P1 Advanced = 48 retained` + `3 Excluded` in the table: `ui-entry-customization`, `ui-settings-account`, `ui-settings-session-log`), plus the separately removed `ui-plugin-market` (**4 excluded surfaces in total**).

- **Tier 0 — P0 Core Office Surfaces (25, primary workbench & hard US1/US2/US3 parity gate):**
  - *Conversation & Co-Editing (`frame.chat`):* `ui-conversation`, `ui-chat`, `ui-tool`, `ui-attachment`, `ui-approval`, `ui-user-questions`, `ui-model-selection`, `ui-reference`, `ui-deliverables` (turn tail + Stage review tab).
  - *Project Rail (`frame.rail`, `frame.rail.workspaces`, `frame.rail.files`):* `ui-brand-official` (official profile, mounted in `frame.rail` at the top above `frame.rail.workspaces`), `ui-workspace` (sole occupant of `frame.rail.workspaces`), `ui-sidebar-files` (`frame.rail.files`), plus `ui-file-actions` and `ui-open-in-app` across rail files and canvas tabs.
  - *Artifact Stage (`frame.canvas`, `frame.canvas.tab`):* `ui-office-editor`, `ui-sidebar-documentpreview`.
  - *Status (`frame.status`, active-only):* `ui-jobs`.
  - *Modal Settings & Overlays (`frame.overlay`, triggered from `frame.rail.settings` or shortcuts):* `ui-settings-general`, `ui-settings-models` (local/BYOK providers; upstream `deepseek-official` onboarding stripped per Principles I & II), `client-locale` (Settings → General → Language), `ui-directory-picker-browse`, `ui-directory-picker-native`, `ui-context-menu`, `ui-shortcuts`, `ui-file-drag`.
- **Tier 1 — P1 Contextual Surfaces (8, on-demand in composer, transcript, or Settings; zero permanent primary chrome):** `ui-message-feedback` (hover action), `ui-permission-presets` (Settings → General → Permission; hidden from default composer bar), `ui-input-trigger` (`/` and `@` composer popups), `ui-skill` (`/` picker and skill card), `ui-plan` (turn tail and Stage tab when a plan exists), `ui-secret-mask` (inline transcript masking), `ui-commands` (`/` command palette — primary gateway to P1 Advanced tools), `ui-settings-web-search` (Settings → Tools / General).
- **Tier 2 — P1 Advanced / Demoted Harness Surfaces (15, removed from primary rail and default conversation headers; reachable via `/` commands, Settings → Advanced, or developer diagnostics):** `ui-trajectory` (`/trajectory` or Settings → Advanced diagnostics), `ui-goal` (`/goal`), `ui-agent-preset` (`/preset` and Settings → Advanced), `ui-agent-team` (`/team` and Settings → Advanced), `ui-subagent` (on-demand lineage/tab when spawned), `ui-schedule` (`/schedule` and Settings → Advanced; removed from `frame.rail`), `ui-workflow-run` (transcript card when a workflow runs), `ui-sidebar-browser` (`/browser` or tool link → `frame.canvas.tab`), `ui-sidebar-terminal` (`/terminal` → `frame.canvas.tab`), `ui-settings-agent-loop`, `ui-settings-plugins`, `ui-settings-plugin-inventory`, `ui-settings-shell`, `ui-settings-subagent`, `ui-plugin-manager` (all under Settings → Advanced / Plugins in `frame.overlay`).
- **Excluded / Retired Surfaces (4 excluded surfaces in total: 3 table rows in the 51 inventoried surfaces + separately removed `ui-plugin-market`):**
  - `ui-plugin-market`: out of scope and deleted in US3 (FR-009).
  - `ui-entry-customization`: retired with the old frame because its three target slots (`sidebar.panellist.actions`, `conversation.session.header.views.actions`, `sidebar.right.tab.guide.actions`) are eliminated by the purified rail and pure artifact canvas.
  - `ui-settings-account`: excluded from the new frame's parity gate and unwired from the ForWork desktop shell (upstream cloud login / browser authorization violates Constitution Principles I & II).
  - `ui-settings-session-log`: excluded from the new frame's parity gate and unwired from the ForWork desktop shell (upstream cloud session-log upload toggle violates Constitution Principles I & II).

## 6. Slot topology

The frame declares 13 root-scoped slots plus 3 keyed child seats under `frame.canvas` (`frame.canvas.tab.body`, `frame.canvas.tab.title`, `frame.canvas.tab.header`) — 16 declared slot keys total.

### Root-scoped slots (13)

| Slot | Kind | Scope | Notes |
|------|------|-------|-------|
| `root` | single | root | The frame's root render target. |
| `frame.chrome` | single | root | `40px` title bar with platform controls, workspace/document title, and pane toggles. |
| `frame.chrome.leading` | list | root | Leading chrome seat for platform window controls. |
| `frame.chrome.trailing` | list | root | Trailing chrome seat for global actions (rail toggle, Stage chat toggle). |
| `frame.rail` | list | root | `240px` collapsible project rail (auto-collapses on Explore → Stage unless pinned); renders `ui-brand-official` at the top above `frame.rail.workspaces`. |
| `frame.rail.workspaces` | single | root | Owned exclusively by `ui-workspace` (New Session action, workspace switcher, and session browser). |
| `frame.rail.files` | single | root | Active project files tree inside the rail (`ui-sidebar-files`), opening files into `frame.canvas.tab`. |
| `frame.rail.settings` | single | root | Settings trigger pinned to the rail bottom (with indicator badge); opens Settings modal in `frame.overlay`. |
| `frame.canvas` | keyed | root | Pure artifact stage (`0px` in Explore Mode; `flex: 1`, `≥640px` in Stage Mode), keyed by `activeCanvasKey` (a **renderer kind** only; the active instance is `activeTabIdBySession`). Its body/title/header render in the 3 keyed child seats below. |
| `frame.canvas.tab` | list | root | Declared as a `list` root slot strictly for optional strip chrome extensions; the `0..N` tab chips themselves are controller-driven from `ctx.canvas.openTabs` (Stage Mode only). |
| `frame.chat` | single | root | Single persistent AI assistant slot (`flex: 1` with `800px` measure in Explore; `400px` resizable/collapsible dock in Stage). |
| `frame.status` | single | root | `28px` active-only jobs and background status strip; hidden when idle. |
| `frame.overlay` | list | root | Settings modal, dialogs, directory pickers, `/` command palette, context menus, shortcuts, toasts, and drag feedback. |

### Keyed child seats under `frame.canvas` (3)

| Seat | Kind | Key | Purpose |
|------|------|-----|---------|
| `frame.canvas.tab.body` | keyed | `tab.definitionId` | Active artifact body component (Office editor, document preview, deliverables, plan, terminal, browser, subagent, schedule). |
| `frame.canvas.tab.title` | keyed | `tab.definitionId` | Tab chip title renderer, including dirty (`*`) markers. |
| `frame.canvas.tab.header` | keyed | `tab.definitionId` | Optional per-artifact header/toolbar (save state, conflict warnings, format conversion). |

`frame.inspector` and `frame.inspector.tab` do not exist in this frame. Full slot declaration rules live in [`contracts/frame-slots.md`](contracts/frame-slots.md); cross-package behavior uses the injected services in [`contracts/frame-services.md`](contracts/frame-services.md). The two tables above fix all 16 declared slot keys (`13 root-scoped slots + 3 keyed child seats`) owned by `@forwork/client-ui-frame`.

> **Tab identity and strip semantics:** `activeCanvasKey` is a derived renderer kind from `ctx.canvas.activeTab.definitionId`, not a document instance id. `frame.canvas.tab` is a `list` root slot strictly for optional strip chrome extensions; the `0..N` tab chips are controller-driven from session-/global-scoped `ArtifactTab` instances enumerated by `ctx.canvas.openTabs` (see [`data-model.md`](data-model.md)). Session switching recomputes the active tab from the new Session; no document instance is reused across Sessions.

## 7. Window-chrome seats

- **Leading and trailing seats.** `frame.chrome.leading` and `frame.chrome.trailing` carry platform window controls and compact pane toggles (rail expand/collapse, Stage chat dock collapse).
- **Published geometry.** The frame publishes the `--dsh-frame-*` geometry, including `--dsh-frame-top-clearance`, `--dsh-frame-leading-clearance`, `--dsh-frame-overlay-top`, and `--dsh-windows-*`, for native title-bar clearance.
- **Drag region.** The frame declares no drag region itself; chrome rows mark `data-window-drag`.
- **Mechanics.** Native-control placement and panel clearance keep the shipped frame's window-chrome mechanics on Windows and macOS.

## 8. Interaction and state rules

- **Explore ↔ Stage transitions.** Opening a file from `frame.rail.files`, clicking a deliverable card in `frame.chat`, or the agent creating/opening a document calls `ctx.canvas.openResourceIn(sessionId, address)` (or `openPage` for a page), which adds or activates an `ArtifactTab` and sets `activeTabIdBySession[sessionId]`; the derived `activeCanvasKey` then transitions Explore → Stage. On the initial transition from `null` to non-null, `frame.rail` auto-collapses (`navigationCollapsed = true`, `navigationCollapsedReason = 'auto'`) unless the user explicitly pinned it (`navigationPinned = true`). Closing the last tab calls `ctx.canvas.closeTab`, whose registered close handlers flush drafts / veto dirty closes / emit durable close events before the instance is removed; only after removal does `activeCanvasKey` clear to `null`, return to Explore Mode, ensure `frame.chat` is visible, and restore `frame.rail` if it was collapsed solely by auto-collapse. Switching Sessions recomputes the active tab from the new Session's `ctx.canvas.openTabs` plus global tabs; a Session with no open artifact derives Explore Mode.
- **Zero-remount conversation persistence.** Because DOM order stays `[frame.rail] [frame.canvas] [frame.chat]` and `frame.chat` is one `single` slot, switching between Explore and Stage only changes region layout widths; `ui-conversation` never remounts and retains scroll position, input draft, and streaming state.
- **Active document and selection context pill.** In Stage Mode, when an artifact tab is active in `frame.canvas` — and especially when the user selects a non-empty cell range or text span in `ui-office-editor` (for example, `0号台账!D1:F138`) — the editor publishes an `ActiveDocumentSelection` through `ctx.canvasSelection`, and `ui-reference` renders an attachable/dismissible pill in `frame.chat` so the user can target edits directly without typing file paths or coordinates. The object must name the active `sessionId` and `tabId`; a stale/selection-from-inactive-tab publish is ignored and a closed tab clears its selection (see [`data-model.md`](data-model.md) and [`contracts/frame-services.md`](contracts/frame-services.md) §"Active document/selection context"). This is a new capability explicitly in scope for US2/T017 and SC-005, not a preserved seam.
- **Canvas replacement and no splitting.** Clicking another `frame.canvas.tab` switches the active canvas surface while `frame.chat` persists. The canvas never splits into side-by-side panes, and panels have no split-tree docking.
- **Settings modal isolation.** Triggering `frame.rail.settings` opens the Settings modal (`ui-settings-general`) in `frame.overlay` without altering `activeCanvasKey`. Opening Settings in Explore Mode does not open a blank canvas, and opening Settings in Stage Mode preserves the open workbook underneath.
- **Chat dock resize and collapse.** In Stage Mode, users can drag the separator between `frame.canvas` and `frame.chat` to adjust `chatPanelWidth` within `340–520px` (clamped so `frame.canvas` stays `≥640px` on desktop) or toggle `chatPanelOpen` to give the workbook 100% width. In Explore Mode, `frame.chat` is non-collapsible.
- **Overlay focus and keyboard reachability.** Modal dialogs trap focus and close on Escape; menus close on Escape and outside pointer press; closing returns focus to the invoking control. Rail entries, file tree items, canvas tabs, composer controls, and overlay controls are reachable in DOM order with visible focus states.
- **Region states and reduced motion.** Empty, loading, and error states render inside the owning region; `frame.status` stays hidden (`0px`) when empty. Reduced motion (`prefers-reduced-motion: reduce`) disables rail, canvas, chat-dock, tab, and overlay transitions so state changes are instant.

## 9. Responsive rules

Priority order in Stage Mode: the active artifact stage (`frame.canvas`) keeps its readable floor (`≥640px` on desktop), `frame.rail` auto-collapses first, `frame.chat` narrows down to `340px` next, and below `1024px` `frame.chat` becomes a toggle-opened slide-over while `frame.rail` becomes a drawer. In Explore Mode (`activeCanvasKey === null`), `frame.chat` fills the available width and `frame.rail` becomes a drawer below `1024px`.

- **≥1280px (desktop):**
  - *Explore Mode:* `240px` rail + `flex: 1` chat (`800px` centered measure).
  - *Stage Mode:* rail auto-collapsed (`0px`, `240px` on demand) + `flex: 1` canvas (`≥640px`, `1040px` default at `1440px`) + `400px` resizable/collapsible chat dock (`340–520px`).
- **1024–1279px (compact desktop):**
  - *Explore Mode:* `240px` rail (collapsible) + `flex: 1` chat.
  - *Stage Mode:* rail opens as an overlay drawer (does not push canvas); canvas takes `flex: 1` (`≥640px`); chat dock clamps to `340–380px` and remains collapsible.
- **768–1023px (narrow window):**
  - *Explore Mode:* rail is a toggle-opened drawer; chat fills the window.
  - *Stage Mode:* canvas fills the window; rail is a left drawer and chat is a right toggle-opened slide-over.
- **<768px:** active primary surface (chat in Explore Mode; canvas in Stage Mode) fills the window; secondary regions open as overlays.
- **Reduced motion:** drawer, slide-over, resize-snap, and tab transitions are disabled.

## 10. Material and tokens

Chrome is frosted and the reading/editing surface is not. The window, project rail, AI assistant panel, and status bar use frosted glass material; the artifact stage (`frame.canvas`) uses the higher-opacity `glass-canvas` surface so dense spreadsheets and long-form documents remain legible.

Desktop windows use the OS native window material (macOS vibrancy / Windows acrylic), and the browser/prototype simulates it with CSS `backdrop-filter: blur(36px) saturate(160%)` for the window and `18px` for the rail, conversation panel, and status bar. Paper cannot render blur; its boards carry the solid/translucent approximation and are not a blur reference. [`design-system.md`](design-system.md) owns the token sheet and usage rules, and this document defers to it for every token value.

## 11. `ui-dockkit` decision

`ui-dockkit` is dropped with the old frame. The frame supports no split-tree docking and no dockable panels; documents and on-demand detail views open as pure `frame.canvas.tab` tabs, while project files live in `frame.rail.files`. The US3 removal step deletes `ui-dockkit` together with `ui-layout`, `ui-sidebar`, and `ui-sidebar-right`.

## 12. Artifacts, review, and sign-off

| Artifact | Location | Notes |
|----------|----------|-------|
| This IA and layout design | `specs/002-replace-desktop-frame/ia-design.md` | Structural authority (Stage-Adaptive Workbench, updated 2026-12-03) |
| Tiered parity gate | `specs/002-replace-desktop-frame/parity-checklist.md` | 51 inventoried product surfaces (25 P0 Core + 8 P1 Contextual + 15 P1 Advanced = 48 retained + 3 Excluded) + separately removed `ui-plugin-market` (4 excluded total) |
| Slot composition contract | `specs/002-replace-desktop-frame/contracts/frame-slots.md` | 13 root-scoped slots + 3 keyed `frame.canvas.tab.*` child seats (16 declared slot keys total) |
| Frame services and tab lifecycle contract | `specs/002-replace-desktop-frame/contracts/frame-services.md` | 2026-12-03 increment replacing `ctx.layout`, `ctx.sidebarRight*`, and defining `ActiveDocumentSelection`; required for T007 sign-off |
| Ephemeral state data model | `specs/002-replace-desktop-frame/data-model.md` | Derived Explore/Stage state, session-scoped `ArtifactTab`, transient selection object & `FR-007` boundary |
| Design system and token sheet | `specs/002-replace-desktop-frame/design-system.md` | `--dsw-*` palette + dual-mode `--dsh-frame-*` tokens |
| Visual reference boards (Paper) | Paper document `01M7W00FZQP71YENPNG7RQRWKF` | Requires sync to Stage-Adaptive Workbench & 25 P0 Core boards before T007 sign-off |
| Dual-mode HTML reference | `specs/002-replace-desktop-frame/design/new-frame-final.html` | Synced 2026-12-19 to the Stage-Adaptive dual-mode layout (Explore Mode + Document Stage Mode, 25 P0 Core surfaces, 16 slot keys, modal Settings in `frame.overlay`, active-only `frame.status`, annotation layer); ready for owner visual sign-off |

The Penpot exploration is historical and is not a current artifact.

Review gate: the design owner and engineering approve this revised document, the tiered `parity-checklist.md`, and the updated Paper reference boards covering Explore Mode, Stage Mode, and the 25 P0 Core Office surfaces. Approval is the T007 gate and unblocks frame implementation (T008+). The Stage-Adaptive Workbench revision was authored on 2026-12-03; formal T007 sign-off is pending.

Signed off by: pending (ready for owner visual sign-off on synced design/new-frame-final.html)
