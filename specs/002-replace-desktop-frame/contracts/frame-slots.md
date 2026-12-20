# Contract: Frame <-> Panel Composition

Phase 1 output (updated 2026-12-03 for the Stage-Adaptive Office Workbench; owner annotations D1–D5 applied 2026-12-20, contract increment 2026-12-20: `frame.rail.files` removed, project files become a `files` canvas tab). The frame's interface to the rest of the client has two halves: this page fixes the **slot composition** contract; [`frame-services.md`](frame-services.md) fixes the injected **behavior** contract that replaces `ctx.layout`, `ctx.sidebarRight`, and `ctx.sidebarRightTabs`. The concrete root slot-key set is final in [`ia-design.md`](../ia-design.md) §6; the keyed body/title/header seats under `frame.canvas` are declared in this page and in `frame-services.md`.

## Slot composition rules

The shell alone renders the `root` slot. The new frame:

1. Registers `root` and renders the new Stage-Adaptive layout (`[frame.rail] [frame.canvas] [frame.chat]` between `frame.chrome` and `frame.status`, plus `frame.overlay`), navigation, and panel organization.
2. Declares its child slots — the new IA is exactly the set of declared slot keys plus where each renders.
3. Surface panels register into declared slots through `ctx.slots.register` / `ctx.slots.inject`; declaration = render authorization = runtime spec (`ui-slots`).

Slot kinds available to the frame and its occupants: `single`, `list`, `keyed`, `chain`, `hoc` (see `packages/client/ui-slots/README.md`). The frame MUST follow the declaration and export discipline in `packages/client/AGENTS.md`:

- Declaring a slot claims it; rendering an undeclared slot or declaring a slot someone else declared fails at load.
- The frame's `/client` export is limited to `apply`/`inject`/`Config` plus contract types; implementation components stay internal.
- The frame MUST NOT runtime-import another feature plugin's values; behavior crosses packages through injected Cordis services, and UI crosses packages through slots.

## Final declared slots

The frame declares exactly these 12 root-scoped slot keys, fixed in [`ia-design.md`](../ia-design.md) §6:

| Slot | Kind | Scope |
|------|------|-------|
| `root` | single | root |
| `frame.chrome` | single | root |
| `frame.chrome.leading` | list | root |
| `frame.chrome.trailing` | list | root |
| `frame.rail` | list | root |
| `frame.rail.workspaces` | single | root |
| `frame.rail.settings` | single | root |
| `frame.canvas` | keyed | root |
| `frame.canvas.tab` | list | root |
| `frame.chat` | single | root |
| `frame.status` | single | root |
| `frame.overlay` | list | root |

These keys are the documented plugin contract for external plugins (FR-011). `frame.inspector` and `frame.inspector.tab` do not exist in this frame: documents, previews, and on-demand detail views register a `frame.canvas.tab` instead. Project files are not a rail zone either (D5: `frame.rail.files` is removed); `ui-sidebar-files` is a canvas tab definition (`kind: 'files'`, `scope: 'session'`, `builtin` priority) opened through `ctx.canvas.openPage('files', sessionId)`. Within the rail, `frame.rail.workspaces` (`single`) is owned solely by `ui-workspace` (the Claude Code–style project → session tree), while `ui-brand-official` mounts into `frame.rail` (`list`, at the top of the rail above `frame.rail.workspaces`) so no two plugins collide on a `single` slot. `frame.chrome.leading` carries the platform window controls and the rail toggle (after `--dsh-frame-leading-clearance`); `frame.chrome.trailing` carries the Stage chat dock toggle (D3).

### Keyed child seats under `frame.canvas`

In addition to the 12 root-scoped slots, the frame declares 3 **keyed child seats** under `frame.canvas` for artifact bodies, titles, and headers (15 declared slot keys total). Their keys are `CanvasTabDefinition.id` values resolved from [`frame-services.md`](frame-services.md), not additional root slots:

| Seat | Kind | Purpose |
|------|------|---------|
| `frame.canvas.tab.body` | keyed | Body component of an artifact tab (Office editor, preview, `files` tab, plan, terminal, etc.). Replaces old `sidebar.right.pane.tab`. |
| `frame.canvas.tab.title` | keyed | Tab chip title; renders dirty markers (`*`) from the owning document's change state. Replaces old `sidebar.right.pane.tab.title`. |
| `frame.canvas.tab.header` | keyed | Optional per-artifact header/toolbar (save state, conflict warning, format conversion). Replaces old `sidebar.right.pane.header`. |

`frame.canvas.tab` is declared as a `list` root slot strictly for optional strip chrome extensions, whereas the `0..N` tab chips themselves are controller-driven from `ctx.canvas.openTabs`. Together with the 3 keyed child seats (`frame.canvas.tab.body`, `frame.canvas.tab.title`, `frame.canvas.tab.header`), the frame declares 12 root-scoped slots + 3 keyed child seats (15 declared slot keys total), matching [`frame-services.md`](frame-services.md) and [`../ia-design.md`](../ia-design.md) §6. The frame does not own tab instances — `ctx.canvas` does.

## Preserved seams

The following surface packages remount into the new frame unchanged in capability. Their registration target changes only where the new IA declares a different slot key or governance tier (see [`parity-checklist.md`](../parity-checklist.md)).

| Package | Capability preserved | Notes |
|---------|----------------------|-------|
| `ui-conversation` | agent conversation | Mounts once in the `single` `frame.chat` slot across both Explore Mode (`flex: 1`, centered inner column `min(100% − 2 × --dsh-frame-chat-gutter, --dsh-frame-chat-measure-max)`; no chat header) and Document Stage Mode (`400px` resizable right dock with a `≤40px` single-line title) without unmounting or remounting on mode switch. Single visual container (D1): `frame.chat` / `ui-conversation` / `ui-chat` are code layers and do not each bring a border, background, or padding layer |
| `ui-office-editor` | `.docx`/`.docm`/`.xlsx`/`.xlsm` editing | Lossless, version-guarded (FR-008); opens as a `frame.canvas.tab` in Stage Mode and publishes active document/selection context through `ctx.canvasSelection` to `ui-reference` in `frame.chat` (see [`frame-services.md`](frame-services.md) `ActiveDocumentSelection`) |
| `ui-workspace` | workspace/session browsing | Sole owner of the `single` `frame.rail.workspaces` slot, rendered as a Claude Code–style project → session tree (New Session, Add Project, expandable projects with nested sessions and hover actions, Settings footer). No workspace switcher and no "Ungrouped" group; removing "Ungrouped" and multi-folder projects are delivered by spec 007 (reserved display only), until then `ui-workspace` moves into the rail as-is. Dialogs and toasts mount in `frame.overlay` |
| `ui-brand-official` | official ForWork brand mark and name | Mounts into `frame.rail` (`list` slot, at the top of the rail above `frame.rail.workspaces`) in official build profiles so `frame.rail.workspaces` stays solely owned by `ui-workspace` |
| `ui-sidebar-files` | project file browsing | Registered as a canvas tab definition: `kind: 'files'`, `scope: 'session'`, `builtin` priority; opened via `ctx.canvas.openPage('files', sessionId)` from the project row's Open Files action or the `/files` command (entering Stage Mode, expected). Tab title `文件 · <project name>`, `contentId` = the current session's project. Files are grouped by folder (demo data uses two folders; multi-folder is a spec 007 placeholder); clicking a file opens or activates its document tab in the same session's `frame.canvas.tab`. `ui-file-actions` and `ui-open-in-app` apply to files-tab rows. The rail slot `frame.rail.files` is removed (D5) |
| `ui-settings` + `ui-settings-*` | settings surfaces | Triggered by `frame.rail.settings` and rendered as a modal in `frame.overlay`, preserving `ui-settings-general`'s modal seam and keeping `frame.canvas` strictly for artifacts (excluding upstream `ui-settings-account` and `ui-settings-session-log`) |
| remaining retained `ui-<domain>` | their shipped capabilities | Mounted according to Tiered Surface Governance (P0 Core, P1 Contextual, P1 Advanced in [`parity-checklist.md`](../parity-checklist.md)); excluded surfaces (`ui-plugin-market`, `ui-entry-customization`, `ui-settings-account`, `ui-settings-session-log`) are not wired |

## Frame-owned seats

The old frame owns `shell.leading`, `shell.bottom`, `shell.overlay`, and the theme presenter (`ui-layout`). The new frame owns the chrome (`frame.chrome`, `frame.chrome.leading`, `frame.chrome.trailing`), project rail (`frame.rail`, `frame.rail.workspaces`, `frame.rail.settings`), artifact stage (`frame.canvas`, `frame.canvas.tab`), persistent conversation panel (`frame.chat`), active-only status bar (`frame.status`), and overlay (`frame.overlay`) seats plus theme presentation. The frame publishes the window-chrome geometry variables (`--dsh-frame-*`) that panels read to clear the title bar and align with dual-mode widths.

## Removal contract

After verification, the removal step deletes `ui-layout`, `ui-sidebar`, `ui-sidebar-right`, and `ui-dockkit` (dropped with the old frame, [`ia-design.md`](../ia-design.md) §11), along with `ui-plugin-market` (FR-009) and `ui-entry-customization` (whose old-frame target slots do not exist in this frame). The executed reachability check (`scripts/verify-frame-removal.ts`) asserts that no shipped client artifact references the deleted old-frame package names or the old service names `ctx.layout`, `ctx.sidebarRight`, `ctx.sidebarRightTabs`, that unwired `ui-settings-account` and `ui-settings-session-log` are absent from desktop `cordis.patch.yml` wiring, and that zero residual `--dsh-sidebar-*` CSS variables remain in shipped client sources (see [`research.md`](../research.md) R7 and [`frame-services.md`](frame-services.md)).

## External plugin compatibility

- The old frame's slot keys (`sidebar.*`, `rightbar`, `shell.*`, and the old `main` panel keys) lose support in the removal step; external or optional plugins that target them are out of scope for compatibility, per FR-011.
- The new frame's final declared slot keys (this document, [`ia-design.md`](../ia-design.md) §6) are the documented plugin contract for external plugins, by category:
  - Root: `root`.
  - Chrome: `frame.chrome`, `frame.chrome.leading`, `frame.chrome.trailing`.
  - Rail: `frame.rail`, `frame.rail.workspaces`, `frame.rail.settings`.
  - Canvas: `frame.canvas` (with 3 keyed child seats: `frame.canvas.tab.body`, `frame.canvas.tab.title`, `frame.canvas.tab.header`), `frame.canvas.tab` (`list` root slot strictly for optional strip chrome; `0..N` tab chips controller-driven from `ctx.canvas.openTabs`).
  - Conversation: `frame.chat`.
  - Status: `frame.status`.
  - Overlay: `frame.overlay`.
- No compatibility shim for the old keys is retained (Constitution Principle IX forbids fallback paths).
- The break is recorded in the upgrade guide, including the Stage-Adaptive IA break, the 12 root-scoped slot keys plus 3 keyed child seats (15 declared slot keys total), the removal of `frame.rail.files` in favor of the `files` canvas tab (`ui-sidebar-files`, `kind: 'files'`, `scope: 'session'`, `ctx.canvas.openPage('files', sessionId)`), and the demotion of coding-harness surfaces to `/` commands and Settings → Advanced.
