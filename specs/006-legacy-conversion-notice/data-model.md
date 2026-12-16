# Data Model: Legacy Conversion Notice on the Preview Tab

**Feature**: `006-legacy-conversion-notice` | **Date**: 2026-11-29

Two entities carry this feature: the notice record (owned by the office plugin) and the child
slot that makes it visible in the preview (declared by the document-preview plugin). Field
constraints below are canonical; tasks cite them as `data-model.md` `Entity.field`.

## Entity: LegacyConversionNotice

Implementation type: `OfficeLegacyNotice` in
`packages/client/ui-office-editor/src/client/notices.ts`. Collection:
`OfficeLegacyNoticeSnapshot = Readonly<Record<string, OfficeLegacyNotice>>` inside the
plugin-private `SnapshotStore`.

| Field | Type | Constraint | Source |
| --- | --- | --- | --- |
| `source` | `string` | Non-empty. The workspace path of the legacy file the user opened. Written once by `remember`; never mutated by `dismiss`. | Spec Key Entities; `notices.ts` doc comment |
| `dismissed` | `boolean` | `false` on creation and on any re-`remember`; `true` only after `dismiss`. | Spec FR-003; `notices.ts` |

**Key**: the converted resource address — the string the conversion opens the copy under. It is
simultaneously the record key, the preview tab's `contentId`, and `OfficeBody`'s
`props.resourceAddress`. No separate identity is introduced (spec Edge Cases).

**Lifetime**: in memory, this window's session only; no persistence (spec Assumptions). Removed
by `forget` when the converted copy's last open tab closes, or when the plugin instance ends.

**Operations** (all on `OfficeLegacyNotices`, the only writer surface):

| Operation | Precondition | Postcondition |
| --- | --- | --- |
| `remember(address, source)` | Called on conversion, before the copy opens | Record `{ source, dismissed: false }` exists at `address`; an existing record there is replaced (a fresh conversion starts a fresh notice) |
| `dismiss(address)` | Any | Record exists → `dismissed: true`, `source` unchanged; no record → snapshot unchanged (no phantom record is created) |
| `forget(address)` | Any | Record absent; idempotent when already absent |

**State transitions** per address:

```text
absent ──remember──▶ present(dismissed=false) ──dismiss──▶ present(dismissed=true)
   ▲                        │                                     │
   └────────forget──────────┴─────────────forget───────────────────┘
present(*) ──remember (new conversion of the same address)──▶ present(dismissed=false)
```

**Derived visibility rule**: the banner is visible iff a record exists for the seat's
`address` and `notice.dismissed === false`. Absent or dismissed records render nothing — the
seat component returns `null`, never an empty container or placeholder (FR-003; spec Edge
Cases).

## Entity: NoticeChildSlot

Key `sidebar.right.tab.document.office.notice`; declared by the document-preview plugin's
office body; contributed to by the office-editor plugin.

| Aspect | Value | Constraint |
| --- | --- | --- |
| Kind | `list` | Mirrors the existing `.actions` / `.unpreviewable` list seats (FR-001) |
| Scope | `session` | Seats render per sidebar tab (FR-001) |
| Owner props | `{ readonly resourceAddress: string }` | Non-empty; the seat's lookup key. Always `OfficeBody`'s own `props.resourceAddress`, never a reconstructed path |
| Owner hook context | none | The contributor reads its own store through its inject `hooks`, not a slot hook |
| Provider inject | none at declaration | Declaration supplies only the `children` entry; the contributor supplies its own inject face |
| Contributor id | `legacy-source` | One contributor expected; `list` tolerates future additional notice seats without contract change |

**Seat props composition** (all framework-derived — none hand-written, per
`packages/client/AGENTS.md` rule 3):

| Share | Value in this seat | Use |
| --- | --- | --- |
| `PropsRuntime<key>` | `{ resourceAddress }` | Store lookup |
| `PropsLocale<'officeEditor'>` | `t` from the plugin's eight dictionaries | `legacyNotice` (with `{ source }`) and `dismiss` |
| `InjectFace<LegacyNoticeSeatInjected>` | `hooks.legacyNotice: HostObservable<OfficeLegacyNoticeSnapshot>`, `dismissLegacyNotice(address)` | Subscribe via `props.useLegacyNotice(selector)`; write dismissal |

No store, factory, or render-slot share is used by this seat.

## Invariants

- **I1 — Single writer**: only ui-office-editor writes the record. The document-preview plugin
  reads none of it directly and receives only derived plain data through the seat's inject
  face (FR-004, FR-005).
- **I2 — Address identity**: `remember` keys by the converted address, and the seat receives
  that same address from the preview body, so the lookup cannot miss due to path formatting
  (spec Edge Cases).
- **I3 — Shared dismissal**: one record per address; dismissing through either surface is
  reflected in the other (FR-006; spec Edge Cases, two tabs).
- **I4 — Privacy**: the snapshot never crosses as a ReactNode, module value, or new public
  export; it crosses only as the framework-bound hook of the reserved compartment (FR-004;
  rule 3 and rule 7).
- **I5 — Bounded lifetime**: once no tab shows the converted address, its record is gone —
  office-tab close handler, or the inventory prune for preview-kind tabs (FR-003; US1 #5).
- **I6 — Optionality**: with no contributor (plugin disabled or declaration collapsed) the
  preview body renders without a banner and without error (spec US1 #4, SC-005).

## Requirement trace

| Requirement | Where satisfied |
| --- | --- |
| FR-001 | `NoticeChildSlot` declaration row and `children` entry |
| FR-002 | Seat contribution; `LegacyConversionNotice` read through `hooks.legacyNotice` |
| FR-003 | Derived visibility rule; `remember`/`dismiss` semantics; I5 |
| FR-004 | Type-only edge; no new public values (contract prohibitions) |
| FR-005 | Slot as the only channel; no store edge into preview |
| FR-006 | `dismissLegacyNotice` writes `notices.dismiss` on the shared record |
| FR-007 | Presentation-only; no editable surface is added by this feature |