# Data Model: Replace Desktop UI Frame

Phase 1 output (Stage-Adaptive Office Workbench). The frame is presentation: it introduces no new **durable** entity. This page records the frame's ephemeral presentation state, the session-scoped artifact-tab identity that separates renderer kind (`activeCanvasKey`) from document instance identity, the transient `ActiveDocumentSelection` object required by FR-008a/US2/T017, and the ownership rules it enforces. Service signatures live in [`contracts/frame-services.md`](contracts/frame-services.md).

## FramePresentationState (ephemeral, store-owned)

Viewing state the new frame owns, held in a declared store (per `packages/client/AGENTS.md` store rule). It is **non-durable** and never enters the session log. The store handle is provided by `@forwork/client-ui-frame` and injected only into frame components; a feature plugin never imports the frame's store module.

| Field | Type | Meaning |
|-------|------|---------|
| `activeCanvasKey: string \| null` | **derived** | `activeTab?.definitionId ?? null` from `ctx.canvas.activeTab` for the active Session, or `null` in Explore Mode. **Not a writable field** and not stored: mode is a pure projection. It identifies a *renderer kind* only, never a document instance. |
| `activeTabIdBySession: Record<string, CanvasTabId \| null>` | writable | The frame's presentation-order shadow of which artifact tab is selected in each Session. The authoritative open set lives in `ctx.canvas` (session-owned, projection-backed for durable kinds); this record is non-durable and MUST NOT be used to decide a Session's documents. A Session switch recomputes `activeCanvasKey` from `ctx.canvas`; missing entries mean no active tab, never "reuse the previous Session's tab". |
| `navigationCollapsed: boolean` | writable | Rail folded in Stage Mode (auto-collapse enters `true`; manual toggle from `ctx.frameNavigation` also writes `navigationCollapsedReason`). |
| `navigationCollapsedReason: 'auto' \| 'manual'` | writable | Distinguishes IA auto-collapse from a user's explicit choice; manual state is restored when leaving Stage Mode while auto state is re-applied on each Stage entry, per [`ia-design.md`](ia-design.md) §8. |
| `navigationPinned: boolean` | writable | User pinned the rail open in Stage Mode; wins over auto-collapse and becomes `true` only via an explicit pin action. |
| `chatPanelOpen: boolean` | writable | Chat dock visibility; `false` in Stage Mode yields the 0px collapsed dock with a toggle in `frame.chrome`, never an unmount of `ui-conversation`. |
| `chatPanelWidth: number` | writable | Chat dock width clamped to `[340, 520]` px in Stage Mode; ignored in Explore Mode where chat is `flex: 1` with a centered inner column `min(100% − 2 × --dsh-frame-chat-gutter, --dsh-frame-chat-measure-max)` (`32px` gutter, `1280px` max; ≈`1136px` at `1440px` with the rail open). |

**Excluded field:** `FramePresentationState` omits any tab-order array (`canvasTabOrder`). Tab order is owned by `ctx.canvas.openTabs` and derived from the session projection plus global tab order; implementers MUST NOT introduce a frame-local order array.

## ArtifactTab (domain object, session- or global-scoped, non-durable presentation identity)

The old frame called a tab record a `TabRecord` inside `ui-sidebar-right`'s per-Session `SurfaceState`; the new frame calls the same domain concept an `ArtifactTab`. It is exposed through `ctx.canvas` as a plain JSON-compatible descriptor. It is **not** a new persistent entity: the open-document set for durable kinds still lives in the Session projection, and `ArtifactTab` mirrors only the presentation instance identity.

| Field | Type | Meaning |
|-------|------|---------|
| `tabId` | `CanvasTabId` | Unique instance id, minted per surface with a monotonically increasing counter (replaces dockkit's `Mint`). |
| `definitionId` | `string` | `CanvasTabDefinition.id`; the *renderer key* used for `frame.canvas.tab.{body,title,header}` and for the derived `activeCanvasKey`. |
| `kind` | `string` | Type discriminator (`'office'`, `'preview'`, `'files'`, `'plan'`, `'terminal'`, `'browser'`, `'schedule'`, …), arbitrated by `CanvasTabDefinition.priority` (`extension` > `builtin` > `fallback`). The builtin `'files'` tab is session-scoped (`scope: 'session'`), its `contentId` is the current session's project, and its title is `文件 · <project name>`. |
| `contentId` | `string` | Content identity (`dsh-resource://file/<id>` address or page address). Distinct documents of the same kind have distinct `contentId`s; this is what `0号台账.xlsx` vs `汇总表.xlsx` means. |
| `title` | `string` | Rendered chip title (thunk; dirty marker `*` is derived from the owning change surface, not stored here). |
| `scope` | `'session' \| 'global'` | Lifecycle owner. `session` tabs carry `sessionId` and disappear on Session switch/restore; `global` tabs carry `sessionId === null` and persist across Session switches but never enter a Session projection. |
| `sessionId` | `string \| null` | Owning Session for `scope === 'session'`; `null` for global managers such as `ui-schedule` on a global workspace. |
| `keepMounted` | `boolean` | Whether the body component stays mounted when another tab is active (preserves Univer editor state and in-flight local changes). |
| `replaceable` | `boolean` | Whether `CanvasTabActions.openResource` (defined in [`contracts/frame-services.md`](contracts/frame-services.md), called as `tab.actions.openResource(address, { replaceTab: true })`) may replace this instance in place (used by legacy Office format conversion at `OfficePanel.tsx:147`). |
| `dirty` | `boolean` | Observable projection of the owning document's change surface; contributes the `*` chip and gates `closeTab` via `CanvasCloseHandler`. |

### Invariants

- `activeCanvasKey = activeTab === null ? null : activeTab.definitionId`. It can never be a `contentId`, a `tabId`, a Session id, or a file path — those are distinct fields above.
- Two tabs of the same `definitionId` may be open for different `contentId`s in one Session; `activeTabIdBySession` selects the instance, not merely the kind. Tab strip order comes from `ctx.canvas.openTabs`, not from an array in frame state.
- An Office document tab is `scope: 'session'` and its open/close events are session-log events (`officeDocument.openDocument` / `closeDocument`). The frame's presentation state is neither the source of truth for those events nor allowed to synthesize them on a mode switch.
- A global tab (`scope: 'global'`) is resolved through the same `CanvasTabDefinition` but never written to a Session projection. Opening a global manager in Stage Mode does not change which Session's documents are considered open.
- On Session switch: recompute `activeTab` from the new Session's `ctx.canvas.openTabs` plus global tabs; if there is no active tab, derive Explore Mode (`activeCanvasKey === null`). Never carry over the previous Session's `activeTabId`.
- Session-close handling is owned by `ctx.canvas.closeTab` + its registered `CanvasCloseHandler`s: flush drafts, veto on dirty, emit durable close, and only then remove the presentation instance. The frame never force-unmounts a dirty artifact tab.

## ActiveDocumentSelection (transient cross-plugin object, T017)

Required by [`spec.md`](spec.md) FR-008a, US2, and SC-005, [`ia-design.md`](ia-design.md) §8, and [`tasks.md`](tasks.md) T017: the active document/selection context pill in `frame.chat`. It is a **transient domain object**, not a durable entity and not frame presentation state. Its fields and service interface are fixed in [`contracts/frame-services.md`](contracts/frame-services.md) §"Active document/selection context".

| Field | Type | Meaning |
|-------|------|---------|
| `sessionId` | `string` | Must equal the Session owning the active artifact tab. |
| `tabId` | `CanvasTabId` | Identifies the artifact tab (and thus the editor instance) that published the selection. |
| `documentId` | `string?` | Present for document-backed kinds; absent for non-document artifacts such as a terminal selection. |
| `address` | `string` | Resource address (`dsh-resource://file/...`), used for attaching the reference to the composer. |
| `kind` | `'sheet-range' \| 'doc-range' \| 'pdf-page' \| 'text-range'` | Selection vocabulary; extension kinds require a spec amendment. |
| `locator` | `{ sheetName?, rangeA1?, page?, span? }` | Structured coordinates, e.g. `{ sheetName: '0号台账', rangeA1: 'D1:F138' }`. |
| `label` | `string` | Human-readable label shown on the pill, e.g. `[0号台账.xlsx · 0号台账!D:F]`. |

### Invariants

- Publishing a selection with a `tabId` that is not currently active is a no-op; the pill tracks the Stage, not every tab's history.
- `ctx.canvasSelection.clear(tabId)` clears the pill when that tab closes or the Session switches; a new `ActiveDocumentSelection` re-shows a previously dismissed pill.
- Dismissal is local composer UI state; it is never written into `FramePresentationState`, a Session projection, or the event log.
- Attaching the pill to a message uses `ui-reference`'s existing JSON-compatible reference format; the resulting *message* may be persisted by normal conversation rules, but selection-only changes are not logged (FR-007).
- `ui-office-editor` publishes the object through its injected `ctx.canvasSelection`; `ui-reference` consumes it through its own inject/hook. Neither package imports the other's `/client` module.

## No new durable entities

The frame reorganizes the UI and removes the old frame and out-of-scope surfaces; it adds no persistent schema, no session-format change, and no filesystem model. Under Constitution Principles III and IX, durable state MUST NEVER become frame-owned: `ArtifactTab` and `ActiveDocumentSelection` remain non-durable runtime objects — `ArtifactTab` mirrors session-owned open-document projections plus global manager instances, and `ActiveDocumentSelection` is an ephemeral pointer from the active editor to the composer. No `SESSION_FORMAT_VERSION` bump is required. Any future durable document or selection fact MUST be modeled as a Session event in `SessionEventMap` through a separate architecture and constitution process rather than as frame state.
