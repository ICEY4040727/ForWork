# Research: Legacy Conversion Notice on the Preview Tab

**Feature**: `006-legacy-conversion-notice` | **Date**: 2026-11-29

No `NEEDS CLARIFICATION` markers remain in the spec. The decisions below were made from the
repository's own seams (`packages/client/AGENTS.md`, `docs/subsystems/slots.md`) and the
existing implementations of the two participating plugins; each names the alternatives that
were rejected and why.

## D1. Cross-package channel: declared child slot plus owner data

**Decision**: The document-preview plugin's office body declares a child slot and renders it
via `props.renderSlot`; the office-editor plugin registers a contributor through
`ctx.slots.inject`. The notice record itself never leaves the office plugin.

**Rationale**: `packages/client/AGENTS.md` rule 3 and Constitution Principle VI forbid one
feature plugin from importing another feature plugin's values. A slot contribution is the
documented UI composition seam: it waits for the actual declaration, is removed when the
declaration collapses, reruns after redeclaration, and leaves with the contributor's fiber.
The `ui-open-in-app` package already uses exactly this pattern against this same preview
package (`.actions` and `.unpreviewable` list seats), including the type-only import that
makes the SlotMap augmentation visible.

**Alternatives considered**:
- *Publish the notice store as a Cordis service from ui-office-editor and inject it in
  ui-sidebar-documentpreview.* Rejected: it makes plugin-private state a public service, adds
  a runtime dependency in the forbidden direction, and no other consumer needs it.
- *Move the notice store to a neutral shared package.* Rejected: a new package for one
  two-field record; ownership of the record belongs to the plugin that writes it.
- *Import the store module directly across packages.* Rejected: explicit rule violation.
- *Pass a pre-rendered `ReactNode` as owner data.* Rejected: the client rules carry data
  across slots, not elements; the receiving plugin would also lose control of dismissal.

## D2. Seat shape: `list`, session scope, owner `{ resourceAddress }`

**Decision**: Slot key `sidebar.right.tab.document.office.notice`, kind `list`, scope
`session`, owner props `{ readonly resourceAddress: string }`. The office body passes its own
`props.resourceAddress` — the same string it already uses as the tab's `contentId` and the
same key the office plugin uses when it calls `rememberLegacySource(address, source)` before
`openResource(address, { replaceTab: true })`.

**Rationale**: `list` matches the two existing document seats that accept optional
contributions (`.actions`, `.unpreviewable`) and the spec's Key Entities. Session scope
matches per-tab rendering. The address introduces no new identity: conversion and preview
already agree on it, which is why the notice record can be found without copying state.

**Alternatives considered**:
- *`keyed` child dispatched by the owner.* Rejected: there is exactly one notice per address;
  the owner would gain entry-key dispatch for no benefit.
- *`single`.* Viable and slightly narrower, but `list` matches the spec text, and a second
  notice contributor (for example a future font notice on the preview) can coexist without a
  contract change.

## D3. Contributor identity and inject face

**Decision**: Registration `{ name: 'sidebar.right.tab.document.office.notice',
id: 'legacy-source', locale: 'officeEditor', inject: () => seatInjected(notices) }` with
`seatInjected` returning `{ hooks: { legacyNotice: notices.source }, dismissLegacyNotice:
address => notices.dismiss(address) }`.

**Rationale**: Rule 7 of the client rules: inject returns plain data and callbacks; reactive
facts go in the reserved `hooks` compartment, where the renderer binds them as
`props.useLegacyNotice(selector)`. The locale prop gives `t('legacyNotice', { source })` and
`t('dismiss')` from the dictionaries the plugin already carries in eight languages. Dismissal
writes the shared store, so the office tab and the preview agree (FR-006).

**Alternatives considered**:
- *A separate store for the preview.* Rejected: two records for one conversion diverge, and
  dismissing in one would not affect the other.
- *A new locale namespace or new keys.* Rejected: the banner copy is the same guarantee in
  the same words; new keys would multiply eight dictionaries for no user-visible gain.

## D4. Placement: above every post-request state

**Decision**: `OfficeBody` renders the notice seat as the first child of its body wrapper,
before the failure guidance, the loading indicator, and the PDF slot. The pre-request state
(`content.kind !== 'renderer'`) still returns `null`.

**Rationale**: The provenance statement is worth showing even when the office renderer is
unavailable — in fact the web scenario that exercises `.ppt` runs with office previews
unavailable and shows the guidance state, so a banner rendered only in the loaded state would
be invisible exactly there. The pre-request state has nothing to explain yet.

**Alternatives considered**:
- *Loaded state only.* Rejected for the reason above.
- *`PreviewFrame.banner`.* Rejected: the office renderer does not use `PreviewFrame`; that
  prop belongs to the text preview's frame, which is a different body.

## D5. Same surface: shared banner markup, copy, and attributes

**Decision**: Extract the banner JSX from `OfficePanel.tsx` into `LegacyNoticeBanner.tsx`
(same `css.banner` / `css.bannerAction` classes, same `data-office-legacy-notice` and
`data-office-dismiss-legacy` attributes). Both the office panel and the preview seat render
it.

**Rationale**: One implementation keeps the two surfaces visually and semantically identical
and keeps the e2e selectors meaning one thing. The extraction is markup-identical, so the
existing office-tab tests (`legacy-notice.spec.tsx`) stay green unchanged (SC-004).

**Alternatives considered**:
- *Duplicate the markup in the seat.* Rejected: two copies drift, and the CSS module would be
  imported twice for the same classes.
- *Move the banner into a shared UI package.* Rejected: nothing else uses it; a package for
  one element violates the repository's dependency discipline.

## D6. Record lifetime: existing close forget plus an inventory-diff prune

**Decision**: Keep the office tab close handler's `notices.forget(tab.contentId)` and add a
small `notice-lifecycle` helper in the office plugin: subscribe to
`ctx.sidebarRight.openTabs` (an `ObservableSnapshot`), remember the previous set of open
`contentId`s, and call `notices.forget(address)` for each address that was open in the
previous snapshot and is open in none now. Records for addresses never seen open are never
touched, so the conversion's remember-before-open order cannot race the prune.

**Rationale**: US1 scenario 5 requires the record to be dropped when the converted preview tab
closes. The preview tab belongs to another plugin's kind, so the office plugin cannot register
that kind's close handler; the open-tab inventory is the public seam it already consumes for
restore. The prune is idempotent with the office-tab forget (`forget` on a missing record is a
no-op).

**Alternatives considered**:
- *Seat unmount cleanup calling `forget`.* Rejected: preview bodies remount on tab switches
  (`renderer-loading` proves retained state across remounts), so unmount is not close; the
  banner would vanish after switching tabs and back.
- *A generic tab-closed event.* None exists; `registerCloseHandler` is per kind and throws on
  a second handler for the same kind.
- *Leave the record until window end.* Rejected: that is the leak US1 scenario 5 names.

## D7. Type-only edge, tsconfig reference, and `dsh.client.inject` row

**Decision**: Put `import type {} from '@forwork/client-ui-sidebar-documentpreview/client'`
in the seat module, add `{ "path": "../ui-sidebar-documentpreview/tsconfig.client.json" }` to
office-editor's `tsconfig.client.json`, and add
`"@forwork/client-ui-sidebar-documentpreview"` to office-editor's `dsh.client.inject`.

**Rationale**: The SlotMap augmentation lives in the preview package's entry types, so it must
be in office-editor's program for `PropsRuntime<'…notice'>` and the `register` call to
type-check. The type import is erased at build, so no runtime edge appears; the devDependency
is already declared (`package.json` line 64). `ui-open-in-app` proves this exact trio: its
only preview edge is the same type import, and it carries both the tsconfig reference and the
informational `dsh.client.inject` row. `verify-client-packages` treats `inject` as
informational and validates `external` separately, so nothing else changes.

**Alternatives considered**:
- *Duplicate the slot key typing locally.* Rejected: two declarations of the same key would
  collide when both packages are in one build.
- *Runtime import of the preview package.* Rejected: forbidden by rule 3 and would change the
  bundle graph.

## D8. Verification ladder

**Decision**: Component specs in both packages, then `corepack pnpm run test:gui`, then the
assembled web scenario through the snapshot replay if a build can be produced in this
worktree. The e2e `.ppt` block gains a banner assertion and a dismissal, and the expected
snapshot line changes from "opens the read-only preview with no office edit surface" to a line
naming the legacy-source notice.

**Rationale**: AGENTS.md's check ladder: every GUI change runs `test:gui`; visible assembled
output runs the web snapshot. Constitution VI requires reporting only the checks actually run,
so the snapshot replay is recorded honestly if the build is not available here.