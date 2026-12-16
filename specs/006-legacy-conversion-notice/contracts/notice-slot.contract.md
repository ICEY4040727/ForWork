# Contract: `sidebar.right.tab.document.office.notice`

**Feature**: `006-legacy-conversion-notice` | **Version**: 1 | **Date**: 2026-11-29

A list child slot owned by the document-preview office body. It carries the converted resource
address as owner data; the office-editor plugin contributes the legacy-source notice seat. The
contract fixes the key, shape, visibility, dismissal, and lifetime obligations so either side
can change implementation without breaking the other.

## 1. Slot declaration (document-preview plugin)

The declaring package MUST add this row to the `SlotMap` augmentation in
`packages/client/ui-sidebar-documentpreview/src/client/office/OfficeBody.tsx`:

```ts
'sidebar.right.tab.document.office.notice': {
  kind: 'list'
  scope: 'session'
  owner: { readonly resourceAddress: string }
}
```

It MUST add the corresponding entry to the office body registration's `children` map in
`packages/client/ui-sidebar-documentpreview/src/client/office/index.ts`:

```ts
'sidebar.right.tab.document.office.notice': { kind: 'list', scope: 'session' }
```

The body MUST include the seat in `PropsRenderSlots<'sidebar.right.tab.document.office.pdf' |
'sidebar.right.tab.document.office.notice'>` and render it with exactly the owner data the
row declares:

```tsx
props.renderSlot('sidebar.right.tab.document.office.notice', { resourceAddress })
```

Placement obligation (FR-003; US1 #1): the seat renders as the first child of the body
wrapper, before the failure guidance, the loading indicator, and the PDF slot, so the notice
is present whenever the converted copy has a request — including the office-unavailable
guidance state. Before the content request exists (`content.kind !== 'renderer'`) the body may
return `null` as today. When no contributor is registered the render produces nothing and the
body MUST NOT throw (spec US1 #4, SC-005).

The owner `resourceAddress` MUST be `OfficeBody`'s own `props.resourceAddress`; the declaring
package MUST NOT derive, normalize, or remap it.

## 2. Contribution (office-editor plugin)

The contributing package MUST register from `apply` (never at module scope), through the
declaration-dependent seam, and with no slot-level `inject` in the declaration:

```ts
ctx.effect(() => ctx.slots.inject('sidebar.right.tab.document.office.notice', () => ctx.slots.register({
  name: 'sidebar.right.tab.document.office.notice',
  id: 'legacy-source',
  locale: 'officeEditor',
  inject: () => legacyNoticeSeatInjected(notices),
}, LegacyNotice)))
```

The inject face MUST be plain data and callbacks only (rule 7):

```ts
export interface LegacyNoticeSeatInjected {
  readonly dismissLegacyNotice: (address: string) => void
  readonly hooks: { readonly legacyNotice: HostObservable<OfficeLegacyNoticeSnapshot> }
}
```

- `hooks.legacyNotice` MUST be the plugin's existing private `notices.source` store, not a
  copy.
- `dismissLegacyNotice(address)` MUST call `notices.dismiss(address)` — the same write the
  office panel uses, so dismissal is shared (FR-006).
- The seat's props type MUST be derived:
  `PropsRuntime<'sidebar.right.tab.document.office.notice'> & PropsLocale<'officeEditor'> &
  InjectFace<LegacyNoticeSeatInjected>`.

The contributor MUST use the existing `legacyNotice` and `dismiss` locale keys (with `source`
interpolation); it MUST NOT add keys or namespaces. The banner markup, CSS-module classes, and
`data-office-legacy-notice` / `data-office-dismiss-legacy` attributes MUST be the same
implementation the office panel renders (shared component), so the selector means one surface.

## 3. Visibility and dismissal semantics

| Situation | Required behavior |
| --- | --- |
| Record exists for `resourceAddress`, `dismissed: false` | Banner visible; text names `source` and states the original is unchanged |
| Record exists, `dismissed: true` | Seat renders `null`; no element with the banner selector |
| No record (fresh window, or address never converted) | Seat renders `null`; no error |
| User activates the dismiss control | Record flips to `dismissed: true`; both preview and office-tab surfaces hide |
| Same address open in two preview tabs | Both subscribe to the same record; dismissing in one hides both |
| Record exists but no contributor registered | No banner in the preview; no error thrown |

## 4. Lifetime and disposal

- The record is window-scoped plugin state; the slot contract adds no persistence.
- When the converted copy's last open tab closes, the record MUST be dropped: the office tab
  through the existing `registerCloseHandler`; a preview-kind tab through the inventory diff
  over `ctx.sidebarRight.openTabs` (`notice-lifecycle`). The prune only forgets addresses that
  were open in the previous snapshot and open in none now, so a conversion's
  remember-before-open sequence cannot be raced.
- The slot framework owns registration lifetime: when the declaration collapses, the
  registered seat is removed; when the contributor's fiber exits, the seat leaves with it; a
  redeclaration reruns the contribution. Neither side needs manual teardown of the slot
  registration beyond the ordinary `ctx.effect` discipline.

## 5. Prohibitions

- The document-preview plugin MUST NOT import any value, module, or type from ui-office-editor.
- The office-editor plugin MUST NOT runtime-import `@forwork/client-ui-sidebar-documentpreview`;
  the SlotMap augmentation is imported with `import type {}` only, and the package edge is
  type-only (existing devDependency; tsconfig reference; informational `dsh.client.inject`).
- Neither plugin gains a new public value export for this feature (FR-004, SC-003).
- The notice record, the store object, or a rendered `ReactNode` MUST NOT be passed as owner
  data; only `{ resourceAddress }` crosses.
- The `.pptx` converted copy MUST remain a read-only preview (FR-007); the seat presents a
  banner only.

## 6. Test obligations

| Obligation | Proof |
| --- | --- |
| Declaration exists with the exact kind/scope/owner | Office registration spec asserts the `children` entry |
| Office body calls the seat with its own address, in loaded, loading, and failure states | `renderer-loading.client.spec.tsx` renders the body with a name-aware `renderSlot` stub |
| Seat renders the source-naming banner and dismisses | Office-editor seat spec over a real store (SC-001) |
| Dismissal writes the shared record | Seat spec dismisses, then asserts the record / office panel sees `dismissed` (SC-002) |
| No contributor → no banner, no error | Seat/body optionality spec (SC-005) |
| Record dropped when the converted tab closes | Lifecycle spec with a fake inventory (US1 #5) |
| `.doc`/`.xls` path unchanged | Existing office tests stay green unmodified (SC-004) |