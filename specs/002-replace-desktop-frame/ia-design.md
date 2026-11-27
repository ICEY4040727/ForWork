# New Frame IA / Layout Design (FR-010b)

Status: **Final direction (chosen 2026-11-20): document-first, frosted material, full Welcome tokens.** This document is final; draft alternatives are not part of it.

Inputs: `surface-inventory.md` (every shipped surface except the plugin market), `contracts/frame-slots.md` (slot composition rules), `research.md` (decisions).

## 1. Purpose

This document defines the new desktop frame's information architecture, region geometry, and slot topology, and it assigns every shipped surface to a region. It is the structural authority for the replacement and the review gate for tasks T007 and later.

## 2. Design principles

- **Document-first.** The center canvas is the primary reading and editing surface; conversation supports the document instead of occupying the center.
- **Fixed conversation panel.** Conversation always occupies the right `frame.chat` panel and persists while canvas content changes.
- **Rail navigation.** Top-level navigation lives in the rail; Settings is pinned to the rail bottom.
- **Detail via canvas tabs.** Documents and detail views open as `frame.canvas.tab` in the center canvas.
- **Overlays for transient UI.** Dialogs, menus, toasts, and drag feedback render in `frame.overlay` above the frame.
- **No frame-owned durable state.** The frame holds viewing state only; the session log remains the source of truth (FR-007).
- **Existing tokens.** The frame consumes the existing `--dsw-*` semantic and `--dsh-*` geometry tokens; it adds no second token source.

## 3. Shell and regions

### 3.1 Region geometry

Reference window width: 1440px.

| Region | Slot | Size | Position |
|--------|------|------|----------|
| Title bar | `frame.chrome` | 40px high | top, full width |
| Navigation rail | `frame.rail` | 240px wide | left, below the title bar |
| Document canvas | `frame.canvas` | 764px wide | center |
| Conversation panel | `frame.chat` | 436px wide | right |
| Status bar | `frame.status` | 28px high | bottom, full width |

### 3.2 Shell diagram

```
┌────────────────────────────────────────────────────────────────────────────┐
│ frame.chrome · 40px · window controls · title · global actions             │
├──────────────┬──────────────────────────────────────┬──────────────────────┤
│ frame.rail   │ frame.canvas · 764px                 │ frame.chat · 436px   │
│ 240px        │                                      │                      │
│              │ frame.canvas.tab strip               │ conversation panel   │
│ Workspace    │ document / detail surface            │                      │
│ Documents    │                                      │ chat · trajectory    │
│ Schedules    │                                      │                      │
│              │                                      │ transcript           │
│              │ document home when no tab is open    │ composer             │
│              │                                      │ approvals, questions │
│              │                                      │ turn tails · jobs    │
│ Settings     │                                      │                      │
│              │                                      │                      │
├──────────────┴──────────────────────────────────────┴──────────────────────┤
│ frame.status · 28px · jobs and background indicators · hidden when empty   │
└────────────────────────────────────────────────────────────────────────────┘
```

The window width is exactly the rail, the canvas, and the conversation panel: `240 + 764 + 436 = 1440`. There is no third column: the canvas is the document surface and the right panel is the conversation.

## 4. Region roles

### 4.1 Title bar (`frame.chrome`)

The title bar occupies `frame.chrome` at 40px across the top. It carries platform window controls, the window title, and global actions in `frame.chrome.leading` and `frame.chrome.trailing`. It publishes the `--dsh-frame-*` clearance geometry that the rail, canvas, and conversation panel read to clear the native title bar.

### 4.2 Rail (`frame.rail`)

The rail occupies `frame.rail` at 240px on the left. Its top-level entries, top to bottom, are Workspace, Documents, and Schedules; the workspace and session browser mounts in `frame.rail.workspaces`. Settings is pinned to the bottom in `frame.rail.settings`. There is no Plugins entry; plugin management is reached from Settings → Plugins. On narrower windows the rail collapses to icons and then becomes a drawer (§9).

### 4.3 Document canvas (`frame.canvas`, `frame.canvas.tab`)

The canvas is the document surface. `frame.canvas` hosts the active document or detail surface, and `frame.canvas.tab` is the tab strip for open documents. Documents, files, previews, terminals, deliverables review, plan preview, and subagent chat open here. One tab is active at a time; the canvas has no split-tree docking. With no tab open, the canvas shows the document home. The canvas uses the higher-opacity `glass-canvas` surface so long-form text stays legible over the frosted shell.

### 4.4 Conversation panel (`frame.chat`)

The conversation panel occupies `frame.chat` at 436px on the right. It hosts the Chat and Trajectory views, the composer, approval cards, question cards, turn tails, and the jobs action in its header. It persists while documents open and switch in the canvas. On narrow widths it collapses before the canvas, as a toggle-opened slide-over (§9).

### 4.5 Status bar (`frame.status`)

The status bar occupies `frame.status` at 28px across the bottom. It shows jobs and background indicators and hides when empty. The jobs action stays in the conversation panel header, so jobs remain reachable while the status bar is hidden.

### 4.6 Overlays (`frame.overlay`)

Overlays mount in `frame.overlay` above every region. They carry dialogs, menus, toasts, and drag feedback. Modal dialogs trap focus and close on Escape; menus close on Escape and outside pointer press; every overlay returns focus to the control that opened it. Overlays position against the window, so canvas or conversation scrolling never clips them.

## 5. Surface placement

Placement follows a surface's role, not its package. [parity-checklist.md](parity-checklist.md) is the per-surface source of truth for all 50 shipped surfaces; the rules below cover the families.

- **Conversation surfaces → `frame.chat`.** Chat, tool cards, trajectory, feedback, attachments, approval, questions, model and permission pickers, slash and `@` menus, skills, goals, agent presets, teams, subagent lineage and catalog, deliverables turn tail, jobs action, plan turn tail, schedule catalog, secret mask, and the workflow run card.
- **Documents and detail views → `frame.canvas` with `frame.canvas.tab`.** Office editor, files, browser, document preview, terminal, file actions, open-in-app, deliverables review, plan preview, and subagent chat. File action menus render in `frame.overlay`.
- **Workspace and navigation → `frame.rail` and `frame.overlay`.** Workspace browser and entry customization live in the rail; directory pickers, the command palette, context menus, and shortcuts render as overlays.
- **Settings and plugins → `frame.canvas` pages opened from the rail.** Every settings section opens as a canvas page with its section navigation inside the canvas; the plugin manager opens from Settings → Plugins as a canvas page. Settings is not a modal and not an overlay.
- **Brand → `frame.rail`.** The official brand mark and name render in the rail.

Neither the conversation nor Settings occupies a third column, a modal, or a window overlay.

## 6. Slot topology

| Slot | Kind | Scope | Notes |
|------|------|-------|-------|
| `root` | single | root | The frame's root render target. |
| `frame.chrome` | single | root | 40px title bar with platform controls and global actions. |
| `frame.chrome.leading` | list | root | Leading chrome seat for platform window controls. |
| `frame.chrome.trailing` | list | root | Trailing chrome seat for global actions. |
| `frame.rail` | list | root | 240px navigation rail. |
| `frame.rail.workspaces` | single | root | Workspace and session browser at the top of the rail. |
| `frame.rail.settings` | single | root | Settings entry pinned to the rail bottom. |
| `frame.canvas` | keyed | root | 764px document canvas, keyed by the active tab. |
| `frame.canvas.tab` | list | root | Tab strip for documents and detail views in the canvas. |
| `frame.chat` | single | root | 436px conversation panel. |
| `frame.status` | single | root | 28px jobs and background strip. |
| `frame.overlay` | list | root | Dialogs, menus, toasts, and drag feedback above the frame. |

`frame.inspector` and `frame.inspector.tab` do not exist in this frame. A surface that opens a detail view registers a `frame.canvas.tab` in the canvas instead. The slot composition contract and its declaration rules live in `contracts/frame-slots.md`; this table fixes the keys the frame declares.

## 7. Window-chrome seats

- **Leading and trailing seats.** `frame.chrome.leading` and `frame.chrome.trailing` carry platform window controls and global actions.
- **Published geometry.** The frame publishes the `--dsh-frame-*` geometry, including `--dsh-frame-top-clearance`, `--dsh-frame-leading-clearance`, `--dsh-frame-overlay-top`, and `--dsh-windows-*`, for native title-bar clearance.
- **Drag region.** The frame declares no drag region itself; chrome rows mark `data-window-drag`.
- **Mechanics.** Native-control placement and panel clearance keep the shipped frame's window-chrome mechanics.

## 8. Interaction and state rules

- **Canvas tabs.** Opening a document or detail view adds or activates a `frame.canvas.tab`; one tab is active at a time; closing the last tab shows the document home.
- **Canvas replacement.** Opening a document replaces the active canvas surface while the conversation panel and its session persist.
- **No splitting.** The canvas never splits into side-by-side panes, and panels have no split-tree docking.
- **Settings navigation.** Settings opens as one canvas page; its section navigation switches sections inside the canvas without a modal or overlay.
- **Overlay focus.** Modal dialogs trap focus and close on Escape; menus close on Escape and outside pointer press; closing returns focus to the invoking control.
- **Keyboard reachability.** Rail entries, canvas tabs, conversation actions, and overlay controls are reachable in DOM order and show visible focus states.
- **Region states.** Empty, loading, and error states render inside the owning region; the canvas keeps its surface, the conversation keeps its header and composer, and the status bar stays hidden while it has no content.
- **Reduced motion.** Reduced motion disables tab, drawer, slide-over, and overlay transitions; state changes remain instant.

## 9. Responsive rules

Priority order: the canvas keeps its minimum width, the conversation panel concedes width first, then the rail collapses to icons, and below 1024px the conversation becomes a slide-over and the rail becomes a drawer.

- **≥1280px:** full layout — 240px rail, 764px canvas, 436px conversation.
- **1024–1280px:** the rail collapses to icons, the canvas keeps its minimum width, and the conversation panel narrows.
- **768–1024px:** the conversation panel becomes a toggle-opened slide-over and the rail becomes a drawer; the canvas keeps its minimum width.
- **<768px:** the canvas fills the window; the rail and conversation open as overlays.
- **Reduced motion:** drawer, slide-over, and tab transitions are disabled.

## 10. Material and tokens

Chrome is frosted and the reading surface is not. The window, rail, conversation panel, and status bar use the frosted glass material; the document canvas uses the higher-opacity `glass-canvas` surface so long-form text remains legible.

Desktop windows use the OS native window material, and the browser/prototype simulates it with CSS `backdrop-filter: blur(36px) saturate(160%)` for the window and `18px` for the rail, conversation panel, and status bar. Paper cannot render blur; its boards carry the solid/translucent approximation and are not a blur reference. `design-system.md` owns the token sheet and usage rules, and this document defers to it for every token value.

## 11. `ui-dockkit` decision

`ui-dockkit` is dropped with the old frame. The frame supports no split-tree docking and no dockable panels; document and detail views are canvas tabs. The removal step deletes `ui-dockkit` together with `ui-layout`, `ui-sidebar`, and `ui-sidebar-right`.

## 12. Artifacts, review, and sign-off

| Artifact | Location |
|----------|----------|
| This IA and layout design | `specs/002-replace-desktop-frame/ia-design.md` |
| Design system and token sheet | `specs/002-replace-desktop-frame/design-system.md` |
| Final frame reference (HTML) | `specs/002-replace-desktop-frame/design/new-frame-final.html` |
| Paper file with 50 surface boards | Paper document `01M7W00FZQP71YENPNG7RQRWKF` |
| Design screenshots | `specs/002-replace-desktop-frame/design/screenshots/` |

The Penpot exploration is historical and is not a current artifact.

Review gate: the design owner and engineering approve this document and the reference artifacts. Approval is the T007 gate and unblocks frame implementation (T007+). The design direction was chosen on 2026-11-20; formal T007 sign-off is pending.

Signed off by: pending.
