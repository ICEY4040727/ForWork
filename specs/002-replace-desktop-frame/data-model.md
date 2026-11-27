# Data Model: Replace Desktop UI Frame

Phase 1 output. The frame is presentation: it introduces no new durable entity. This page records the frame's ephemeral presentation state and restates the ownership boundary it must respect.

## FramePresentationState (ephemeral, store-owned)

Viewing state the new frame owns, held in a declared store (per `packages/client/AGENTS.md` store rule). It is **non-durable** and never enters the session log.

| Field | Type | Meaning |
|-------|------|---------|
| `activeCanvasKey` | string \| null | Active `frame.canvas` surface/tab; `null` shows the document home |
| `navigationCollapsed` | boolean | Whether the rail is collapsed |
| `chatPanelOpen` | boolean | Whether the conversation panel is open; the panel collapses at narrow widths |
| `canvasTabOrder` | string[] | Presentation order of open canvas tabs; the open-document set is session-owned |

Invariants:

- Reload may reset `FramePresentationState` (current behavior); if the new design persists it, the persistence MUST NOT write to the session log.
- `FramePresentationState` is derived/written only through the store's declared actions; no effect pushes render-derivable state back through a props setter.
- The frame owns no tab-set content, only presentation order. The open-document set and each tab's content are session-owned.
- The IA fixes the desktop conversation panel width at 436px (`ia-design.md` §3); responsive narrowing is a presentation rule, not a stored width preference.

## Ownership boundary (from FR-007)

- **Session** and **Document** are owned by the session/data-object layer, not the frame. The frame reads them as a projection and never makes any durable state frame-owned.
- A document opened before the swap remains open and losslessly editable after the swap: the open-document set lives in the session log, not in `FramePresentationState`.

## No new durable entities

The feature reorganizes the UI and removes the old frame and the plugin market; it adds no persistent schema, no session-format change, and no filesystem model. No `SESSION_FORMAT_VERSION` bump is required.
