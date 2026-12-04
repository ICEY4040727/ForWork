# Contract: Frame Services and Artifact Tabs

Status: Phase 1 contract increment (2026-12-03), required before T007 sign-off. Complements [`frame-slots.md`](frame-slots.md): slots carry UI, these injected Cordis services carry behavior. No retained feature plugin may runtime-import another feature plugin for these values ([`packages/client/AGENTS.md`](../../../packages/client/AGENTS.md), export rule 3).

## Why this contract exists

The old frame supplied two injected faces that are deleted in US3 with `ui-layout`, `ui-sidebar`, and `ui-sidebar-right`:

- `ctx.layout` — navigation cancellation, panel selection, and rail toggling. Measured callers before removal: `ctx.layout` / old-frame package imports occur 63 times across 40 client source files. `ui-workspace` alone calls `beginNavigation()` four times, `selectPanel(null)` twice, and reads `panelInfo` once.
- `ctx.sidebarRightTabs` + `ctx.sidebarRight` — two-stage tab routing and runtime open/close orchestration. Measured callers before removal: 75 occurrences across 21 client source files, including every durable Office document tab, preview tab, plan tab, terminal tab, and browser tab.

`ctx.canvasTabs` and `ctx.canvas` below preserve the **behavior** of those faces; the new frame's pure artifact canvas and single persistent chat slot preserve the UI. Deleting the old face without providing these replacements is a load-time/runtime break, not a cosmetic migration.

## Service ownership and activation

`@forwork/client-ui-frame` owns `root` and provides `ctx.frameNavigation`. The artifact tab owner (the frame's canvas controller) provides `ctx.canvasTabs` and `ctx.canvas`; these three service names are the only cross-plugin behavior seams for the new frame's navigation and artifact lifecycle. A retained plugin injects only the face it calls.

The frame registers exactly one store handle for `FramePresentationState` ([`../data-model.md`](../data-model.md)); components read it through `useStore` and write only through declared actions. Artifact tab instances are not a store: they are session-owned domain objects exposed as plain JSON-compatible descriptors plus observables from `ctx.canvas`.

## `ctx.frameNavigation` (replaces `ctx.layout`)

```ts
interface FrameNavigation {
  readonly rootInfo: HostObservable<{ readonly activeWorkspaceId: string | null }>
  beginNavigation(): AbortSignal
  toggleRail(): void
  setRailCollapsed(collapsed: boolean): void
  openSettings(): void
  openCommandPalette(): void
  openSurface(surfaceId: string): void
}
```

- `beginNavigation()` supersedes any earlier pending navigation, aborting its previous signal; the signal is also aborted when the frame unloads. `ui-workspace` composes it with its own lifetime signal via `AbortSignal.any`. This is required by the existing navigation race guard.
- `toggleRail()` / `setRailCollapsed()` operate on the same `FramePresentationState` fields (`navigationCollapsed`, `navigationPinned`) read by the frame components; a manual call sets `navigationCollapsedReason: 'manual'` (see data model).
- `openSettings()` mounts the Settings modal in `frame.overlay` and MUST NOT mutate `activeTabIdBySession` or the derived mode ([`../ia-design.md`](../ia-design.md) §8, Settings isolation).
- `openCommandPalette()` and `openSurface(surfaceId)` are the P1/P1-Advanced reachability route. `openSurface` is a global registry of demoted surfaces (`/terminal`, `/browser`, `/schedule`, etc.) resolved to an artifact tab or an overlay as declared in [`../parity-checklist.md`](../parity-checklist.md).
- `rootInfo` replaces `ctx.layout.panelInfo`: it exposes the current root context (active workspace) for components that previously consulted `panelInfo`. It carries no `MainPanelId` selection: the new frame has no global main panel, only the active artifact tab per session.

CSS geometry: old `--dsh-sidebar-*` variables are replaced by the published `--dsh-frame-*` clearance geometry ([`../ia-design.md`](../ia-design.md) §7) and the `--dsw-*` token sheet ([`../design-system.md`](../design-system.md)). `ui-workspace` row sizing must be migrated off `--dsh-sidebar-*` to the new frame geometry in T013; the frame re-publishes equivalent names only as a transitional alias if a measured regression requires it, and the alias is removed before T022.

## `ctx.canvasTabs` (replaces `ctx.sidebarRightTabs`)

The two-stage registration of the old right sidebar is retained verbatim in meaning, renamed to the artifact domain:

```ts
type CanvasTabPriority = 'extension' | 'builtin' | 'fallback'

interface CanvasTabDefinition {
  readonly id: string                 // implementation identity; unique per registration
  readonly kind: string               // type discriminator; tab.actions.openResource(kind) targets it
  readonly multiple?: boolean
  readonly keepMounted?: boolean
  readonly patterns?: readonly string[]
  readonly priority?: CanvasTabPriority
  readonly canOpen?: (address: string) => boolean
  readonly scope: 'session' | 'global' // NEW: lifecycle of the artifact instance
  readonly title: (address: string) => string
  readonly slots: {
    readonly body: string             // keyed slot seat for the tab body
    readonly title: string            // keyed slot seat for the tab chip; dirty marker lives here
    readonly header?: string          // keyed slot seat for editor header/toolbar
  }
}
```

- Stage one registers the **static definition**: address globs, priority band, veto, thunked title, `scope`, and the three keyed slot seats. `extension` outranks `builtin`, `builtin` outranks `fallback`; an `extension` and a `builtin` may coexist on one `kind` with the extension in force; a `fallback` shares its `kind` with nothing; duplicate `id` throws. This preserves the current [`tab-registry.ts`](../../../packages/client/ui-sidebar-right/src/client/tab-registry.ts) arbitration, including `dsh-resource://file/**` URI whole-address globs and `*.md` basename path globs.
- Stage two is the keyed slot registration under `definition.slots.body` / `.title` / `.header` for each body implementation. The current Office editor registers **three** seats (body, title with dirty `*`, header with save/conflict state); the new frame MUST keep all three or the lossless-editing contract is broken. See the slot map below.
- `scope` is a new required field because `frame.canvas.tab` mixes session-owned durable documents (Office editor, plan review, deliverables), session-ephemeral previews (document preview, terminal, browser, subagent lineage), and global/workspace-scoped managers (schedule). The registry carries the scope; the tab instance carries the owning session id (or `null` for global). This is how close/Session-switch/restart rules stay deterministic.

```ts
interface CanvasTabRegistry {
  register(definition: CanvasTabDefinition): () => void
  get(kind: string): CanvasTabDefinition | undefined
  candidates(address: string): readonly CanvasTabDefinition[]
  claim(address: string, kind?: string): { kind: string; contentId: string; title: string }
  entries(): readonly CanvasTabDefinition[]
}
```

## `ctx.canvas` (replaces `ctx.sidebarRight`)

```ts
interface CanvasController {
  readonly openTabs: HostObservable<readonly CanvasTabDescriptor[]>
  openResourceIn(sessionId: string | null, address: string, options?: { replaceTab?: CanvasTabId }): void
  openPage(kind: string, sessionId?: string | null): void
  activateTab(tabId: CanvasTabId): void
  closeTab(sessionId: string | null, tabId: CanvasTabId): Promise<void>
  registerCloseHandler(kind: string, handler: CanvasCloseHandler): () => void
  readonly activeTab: HostObservable<CanvasTabDescriptor | null>
}

type CanvasCloseHandler = (sessionId: string | null, tab: CanvasTabDescriptor) => void | Promise<void>
```

- `openTabs` is a stable observable list of descriptors for the **currently active session** plus global tabs; `activeTab` is the selected one and is the single source for the frame's derived `activeCanvasKey` (see data model). `openTabs` MUST keep the same snapshot reference between changes (client AGENTS.md reactive rule 5).
- `openResourceIn` resolves the address via `canvasTabs.claim()` and opens/reveals a tab. `replaceTab` performs a same-entry replacement (legacy `.doc/.xls/.ppt` converted copy replaces the original tab in place — current `OfficePanel.tsx` line 147). It MUST resolve `sessionId === null` as a global tab and never write global tabs into a Session projection.
- `closeTab` first awaits every handler registered for the tab's `kind`; a handler may flush a draft, emit a durable close event, or throw to veto the close and show a warning. The current Office close path is five invariants that vanish without this contract:
  1. `changes.flushDraft(tab.id)` before the editor dies;
  2. `changes.isDirty(tab.id)` → `changes.warnClose(tab.id)` and throw to cancel;
  3. on a clean close, emit `ctx.remote.officeDocument.closeDocument(sessionId, documentId, 'closed')`;
  4. on Session activation, `restoreOnSessionActivation` reads `openTabs` and rebinds persisted `DocumentProjectionView` entries without opening missing documents as dead tabs;
  5. `tab.actions.openResource(address, { replaceTab: true })` after a legacy-format conversion.
  The Body component receives these as plain callbacks on its derived props share (`tab.actions`), not by importing the controller.
- `registerCloseHandler` is lifetime-scoped to the registering plugin's Cordis fiber (same rule as the old `registerCloseHandler`). Multiple handlers for one `kind` run in registration order; the first throw vetoes the close.

## Slot seats required by the service contract

The 13 root slots in [`frame-slots.md`](frame-slots.md) are unchanged, but the body/title/header seats that used to live under `sidebar.right.pane.tab*` must have named keyed replacements. `ctx.canvasTabs` definitions declare these names explicitly, and the frame declares them as children of `frame.canvas`:

| Old seat | New seat | Kind | Purpose |
|----------|----------|------|---------|
| `sidebar.right.pane.tab` | `frame.canvas` | keyed by `tab.definitionId` | Active artifact body; one mounted per retained instance (`keepMounted` honored). |
| `sidebar.right.pane.tab.title` | `frame.canvas.tab.title` | keyed by `tab.definitionId` | Tab chip title, including dirty `*` marker from Office changes. |
| `sidebar.right.pane.header` | `frame.canvas.tab.header` | keyed by `tab.definitionId` | Editor header/toolbar: save state, conflict warnings, format conversion. |
| `sidebar.right.pane.tab` (list) | `frame.canvas.tab` | dynamic strip | `0..N` tab chips driven by `ctx.canvas.openTabs`; not a static slot list. |

`frame.canvas.tab` is therefore a controller-driven dynamic strip, **not** the `list` slot enumerated in [`../ia-design.md`](../ia-design.md) §6. The slot table must be corrected accordingly (see the revision note in `ia-design.md` §6): its keyed body/title/header seats are registered as children of `frame.canvas`; the strip itself renders tab descriptors from the injected controller.

## Active document/selection context (T017 / SC-005)

The context pill is a new **domain object** published by the artifact owner and consumed by `ui-reference` in `frame.chat`. It is not a new durable entity and not a store mirror.

```ts
interface ActiveDocumentSelection {
  readonly sessionId: string
  readonly tabId: CanvasTabId
  readonly documentId?: string
  readonly address: string
  readonly kind: 'sheet-range' | 'doc-range' | 'pdf-page' | 'text-range'
  readonly locator: { readonly sheetName?: string; readonly rangeA1?: string; readonly page?: number; readonly span?: string }
  readonly label: string              // e.g. "0号台账!D1:F138"
}
```

Service seam:

```ts
interface CanvasSelection {
  readonly activeSelection: HostObservable<ActiveDocumentSelection | null>
  publish(selection: ActiveDocumentSelection): void
  clear(tabId: CanvasTabId): void
}
```

- `ui-office-editor` publishes Univer cell/text selection through its injected `ctx.canvasSelection` in T017 (new capability, not a preserved seam); `ui-reference` subscribes through its own inject/hook compartment and renders an attachable/dismissible pill. Neither package runtime-imports the other.
- Attaching the pill sends a JSON-compatible reference object to the composer; the serialization format and whether it enters the session log are owned by `ui-reference`'s existing `@file`/`@folder`/`@session` reference pipeline (FR-007 boundary: no selection-only event is appended unless the message itself is persisted).
- Dismissing the pill sets a local `dismissed` flag in the composer; publishing a new selection re-shows it. This is a UI interaction state, not a persisted domain field.
- If the team decides in T007 review to defer this capability out of feature `002`, [`../spec.md`](../spec.md) US2/SC-005 and `tasks.md` T017 must be amended to remove the hard gate; shipping the pill while leaving this object undefined is not an option.

## Parity with the old frame at deletion time

T022 may delete `ui-sidebar-right`, `ui-layout`, `ui-sidebar`, and `ui-dockkit` only when T021's reachability scan reports **zero** references to the old packages and old service names (`ctx.sidebarRight`, `ctx.sidebarRightTabs`, `ctx.layout`) and T013/T015/T017 verify each migrated behavior against the tables in this contract. `scripts/verify-frame-removal.ts` gains these service-name patterns alongside its existing package-name patterns; a successful build alone is not evidence of parity.
