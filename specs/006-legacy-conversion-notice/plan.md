# Implementation Plan: Legacy Conversion Notice on the Preview Tab

**Branch**: `006-legacy-conversion-notice` | **Date**: 2026-11-29 | **Spec**: [spec.md](./spec.md)

**Input**: Feature specification from `/specs/006-legacy-conversion-notice/spec.md`

## Summary

The office-editor plugin already records, per converted resource address, a window-scoped
`OfficeLegacyNotice { source, dismissed }` in a private snapshot store, and its office panel
renders a dismissible banner from it. The `.ppt` converted copy opens as a read-only `.pptx`
in the document-preview plugin's office body, which cannot read that store — so the notice is
unreachable on the one converted format that lands in the preview.

The feature closes that gap without a package edge in either direction. The document-preview
office body declares one more child slot — `sidebar.right.tab.document.office.notice`, a
`list`, session-scoped seat carrying `{ resourceAddress }` as owner data — and renders it as
the first child of its body wrapper, above every post-request state (loading, failure
guidance, and the PDF). The office-editor plugin contributes a `LegacyNotice` seat through
`ctx.slots.inject`, reading its own store through the reserved `hooks` compartment and writing
dismissal back through the same store. Copy (`legacyNotice`/`dismiss`) and the
`data-office-legacy-notice` / `data-office-dismiss-legacy` attributes are reused, so the
preview banner is the same surface as the office-tab banner. The office plugin also prunes a
notice once its converted address is no longer open in any tab, so the record does not leak
for the whole window.

## Technical Context

**Language/Version**: TypeScript (strict) with ESM; Node.js >= 24.9; pnpm workspace

**Primary Dependencies**: Cordis DI (`@forwork/cordis`), React 18.2 (peer at runtime),
`@forwork/client-ui-slots` (SlotMap and composed props), `@forwork/client-store` (snapshot
stores), `@forwork/client-test-runtime` (test harness)

**Storage**: None persisted. The existing in-memory
`SnapshotStore<OfficeLegacyNoticeSnapshot>` owned by ui-office-editor, window-scoped

**Testing**: Vitest (`corepack pnpm run test:gui`, jsdom component specs) with the per-file
100% coverage gate; Playwright web snapshot replay (`DSH_SNAPSHOT=replay pnpm run test:web`)
for the assembled document-preview scenario

**Target Platform**: Web client; `packages/bundle/web-app/cordis.patch.yml` mounts both
plugins and neither row is gated

**Project Type**: pnpm monorepo of Cordis plugin packages (client feature plugins)

**Performance Goals**: No new data fetching or timers. One conditional banner element per
office preview body, derived from a snapshot store the office plugin already maintains

**Constraints**: Offline local-first; no new public value export from either plugin; no
runtime import between the two feature plugins; no new locale keys (reuse `legacyNotice` and
`dismiss` in all eight dictionaries); only a type-only devDependency edge, already declared;
per-file 100% coverage

**Scale/Scope**: 2 packages; 1 child-slot declaration; 1 contributor registration; 2 new
client modules (seat component and shared banner), 1 small close-cleanup helper; 1 existing
banner extracted from `OfficePanel`; 1 e2e assertion and 1 snapshot line

## Constitution Check

*GATE: Must pass before Phase 0 research. Re-check after Phase 1 design.*

| Principle | Gate | Status | Evidence |
| --- | --- | --- | --- |
| I Independent Identity | Shipped surfaces name only `@forwork/*` | PASS | Both packages already ship under `@forwork/*`; no new naming, no third-party surface |
| II Offline Local-First | No network, no new service | PASS | The banner reads an in-memory store; no Remote call is added |
| III Documents First-Class | Model-visible facts logged | PASS | No model-facing surface changes; the session log is untouched |
| IV Lossless Non-Destructive | Source never altered | PASS | Presentation only; the conversion path and the source file are untouched |
| V Incremental Reversible | Additive first, destructive last | PASS | The slot and seat are additive; the only refactor is extracting the existing banner markup unchanged |
| VI Evidence Over Claims | Narrowest relevant check passes; cross-package UI only through slots; no new public values | PASS | FR-001/FR-002/FR-004/FR-005 hold by construction: SlotMap row + `children` entry + `ctx.slots.inject`; the office plugin keeps its store private; the docpreview plugin gains no edge |
| VII License Hygiene | MIT base + Apache-2.0 Univer | PASS | No new third-party code or data |
| VIII Selective Upstream Follow | Upstream divergence documented | PASS | No upstream change is involved |
| Technology Constraints | Node >= 24.9, strict ESM pnpm, `.docx/.docm/.xlsx/.xlsm` editable, `.pptx` read-only | PASS | No new dependencies; the converted `.pptx` remains a preview-only format |

Post-design re-check (after Phase 1): PASS. The design adds one declared child slot, one
contributor, one extracted banner, and one inventory-diff cleanup; no principle moves, and
Complexity Tracking stays empty.

## Project Structure

### Documentation (this feature)

```text
specs/006-legacy-conversion-notice/
├── plan.md              # This file
├── research.md          # Phase 0 output
├── data-model.md        # Phase 1 output
├── quickstart.md        # Phase 1 output
├── contracts/
│   └── notice-slot.contract.md
└── tasks.md             # Phase 2 output (/speckit.tasks)
```

### Source Code (repository root)

```text
packages/client/ui-sidebar-documentpreview/
├── src/client/office/contract/slots.ts        # SlotMap rows for the office seats; the client entry
│                                              # re-exports them so a consumer program merges them
├── src/client/office/OfficeBody.tsx           # renders the notice seat above every
│                                              # post-request state (failure guidance, loading, PDF)
├── src/client/office/index.ts                 # children entry declaring 'sidebar.right.tab.document.office.notice'
└── tests/
    ├── office-registration.client.spec.ts     # asserts the declaration in the registration options
    └── renderer-loading.client.spec.tsx       # renders OfficeBody; asserts the seat call and its owner data

packages/client/ui-office-editor/
├── src/client/LegacyNotice.tsx                # seat component; type-only docpreview import; props from SlotMap
├── src/client/LegacyNoticeBanner.tsx          # banner markup/classes/attributes shared with OfficePanel
├── src/client/OfficePanel.tsx                 # uses the shared banner (no markup duplication)
├── src/client/face.ts                         # seat inject face over the private notices store
├── src/client/notice-lifecycle.ts             # forget a notice once its address is no longer open
├── src/client/index.ts                        # ctx.slots.inject contribution + lifecycle effect
├── package.json                               # dsh.client.inject row for the type-only edge
├── tsconfig.client.json                       # reference to ../ui-sidebar-documentpreview/tsconfig.client.json
└── tests/
    ├── legacy-notice-seat.spec.tsx            # seat renders and dismisses through the real store
    ├── notice-lifecycle.spec.ts               # close pruning without races
    └── plugin registration spec (existing)    # contribution name, id, locale, inject face

apps/web/tests/document-preview.e2e.ts         # legacy .ppt block: banner visible, named source, dismissible
snapshots/web/document-preview/document.expected.md  # one updated line
specs/001-office-agent-framework/tasks.md      # T115 checked with evidence
```

**Structure Decision**: The feature stays inside the two existing client feature packages.
The document-preview package owns the seat because its office body renders it; the
office-editor package owns the data and contributes the seat. No package is added, and no
directory layout changes.

## Complexity Tracking

No constitution violations; no complexity entries.