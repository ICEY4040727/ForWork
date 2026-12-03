# Data Model: Replace Desktop UI Frame

Phase 1 output (updated 2026-12-03 for the Stage-Adaptive Office Workbench). The frame is presentation: it introduces no new durable entity. This page records the frame's ephemeral presentation state and restates the ownership boundary it must respect.

## FramePresentationState (ephemeral, store-owned)

Viewing state the new frame owns, held in a declared store (per `packages/client/AGENTS.md` store rule). It is **non-durable** and never enters the session log.

| Field | Type | Meaning |
|-------|------|---------|
| `activeCanvasKey` | string \| null | Active `frame.canvas` artifact tab; `null` projects Explore / Intake Mode (`frame.canvas` collapsed to `0px`, `frame.chat` expanded `flex: 1`), non-null projects Document Stage Mode (`frame.canvas` expanded `flex: 1`, `frame.chat` docked right) |
| `navigationCollapsed` | boolean | Whether `frame.rail` is collapsed (`0px` vs `240px`); defaults to `false` in Explore Mode and auto-collapses (`true`) on initial Explore → Stage transition unless `navigationPinned` is `true` |
| `navigationPinned` | boolean | Whether the user explicitly expanded `frame.rail` in Stage Mode; suppresses auto-collapse on subsequent Explore → Stage transitions until manually collapsed |
| `chatPanelOpen` | boolean | Whether `frame.chat` is open in Stage Mode (collapsible to `0px` for 100% document focus); ignored in Explore Mode, where `frame.chat` is always visible |
| `chatPanelWidth` | number | Desktop width in pixels of `frame.chat` when docked in Stage Mode; default `400`, clamped to `[340, 520]` and dynamically capped so `frame.canvas` keeps at least `640px` on desktop |
| `canvasTabOrder` | string[] | Presentation order of open artifact tabs in `frame.canvas.tab`; the open-document set itself is session-owned |

Invariants:

- Workbench mode (`'explore' | 'stage'`) is derived purely from `activeCanvasKey === null ? 'explore' : 'stage'`; no second mutable mode flag is stored, so layout mode can never drift from the active artifact tab.
- Reload may reset `FramePresentationState` (current behavior); if any ephemeral layout preference (such as `chatPanelWidth` or `navigationPinned`) is persisted locally, the persistence MUST NOT write to the session log.
- `FramePresentationState` is derived/written only through the store's declared actions; no effect pushes render-derivable state back through a props setter.
- The frame owns no tab-set content, only presentation order. The open-document set and each tab's content are session-owned.
- Opening or closing the Settings modal lives in `frame.overlay` (`ui-settings-general`) and MUST NOT mutate `activeCanvasKey` or trigger an Explore → Stage transition.
- Responsive collapse below `1024px` (rail drawer, Stage chat slide-over) is a presentation projection of viewport width and does not overwrite the user's desktop `chatPanelWidth`.

## Ownership boundary (from FR-007)

- **Session** and **Document** are owned by the session/data-object layer, not the frame. The frame reads them as a projection and never makes any durable state frame-owned.
- A document opened before the swap remains open and losslessly editable after the swap: the open-document set lives in the session log, not in `FramePresentationState`.

## No new durable entities

The feature reorganizes the UI and removes the old frame and out-of-scope surfaces; it adds no persistent schema, no session-format change, and no filesystem model. No `SESSION_FORMAT_VERSION` bump is required.
