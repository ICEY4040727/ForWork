# Quickstart: Validating the Legacy Conversion Notice

**Feature**: `006-legacy-conversion-notice` | **Date**: 2026-11-29

Run every command from the repository root of the worktree. Node >= 24.9 and
`corepack pnpm` are assumed. The implementation files are listed in [plan.md](./plan.md);
entity and contract details are in [data-model.md](./data-model.md) and
[contracts/notice-slot.contract.md](./contracts/notice-slot.contract.md).

## Prerequisites

```powershell
corepack pnpm install
```

## Scenario 1 — Component tests for the two packages

```powershell
corepack pnpm exec vitest run packages/client/ui-sidebar-documentpreview packages/client/ui-office-editor
```

Expected:

- The document-preview office registration spec reports the new `children` entry with kind
  `list` and scope `session`.
- The office body spec asserts `renderSlot('sidebar.right.tab.document.office.notice',
  { resourceAddress })` in the loaded, loading, and failure states, and that the body still
  renders when the stub returns `null` for it.
- The office-editor seat spec shows no banner with an empty store, the banner naming the
  source with a record, dismissal hiding it and writing the record, and the office panel
  seeing that same dismissal.
- The lifecycle spec forgets a record only after its address leaves the open-tab inventory,
  never while it is still open, and never on a first snapshot.
- All unchanged office-editor tests (including `legacy-open.spec.tsx` and
  `legacy-notice.spec.tsx`) stay green without edits.

## Scenario 2 — The GUI suite

```powershell
corepack pnpm run test:gui
```

Expected: the whole `packages/client` + `packages/host` suite passes, including the per-file
100% coverage gate for every file this feature touches. Coverage is not per-scenario: a file
added without a rendering path exercised in a spec fails the gate.

## Scenario 3 — Static gates

```powershell
corepack pnpm run lint
```

```powershell
corepack pnpm run check:all
```

Expected: lint clean; `check:all` (typecheck, package verification, generated checks) passes.
This proves SC-003 at the package boundary: office-editor still has no runtime import of the
preview package, and the informational `dsh.client.inject` row is accepted.

## Scenario 4 — Assembled web replay (requires a full build)

```powershell
corepack pnpm run build
```

```powershell
$env:DSH_SNAPSHOT = 'replay'
corepack pnpm run test:web:built
Remove-Item Env:DSH_SNAPSHOT
```

`test:web` is exactly build + replay; on a machine without `apps/web/dist` only Scenarios 1–3
can run, and the report must say so (Constitution VI: evidence over claims). With the build
present, the `.ppt` block of `apps/web/tests/document-preview.e2e.ts` must observe:

- the preview URL ends `/legacy.pptx` and the office edit surface stays absent (unchanged);
- an element `[data-office-legacy-notice]` inside the preview body whose text contains the
  legacy source name;
- activating `[data-office-dismiss-legacy]` removes the banner;
- switching to another document-preview tab and back keeps it dismissed (same window record).

The expected snapshot line in `snapshots/web/document-preview/document.expected.md` changes
from "opens the read-only preview with no office edit surface" to a line that also names the
legacy-source notice.

## Manual acceptance scenario

1. Open a legacy `.ppt` from the workspace sidebar. A converted `.pptx` copy opens in the
   document-preview tab; no office edit surface appears.
2. The tab shows the banner "Editing a converted copy of `<source>`; the original is
   unchanged", with a dismiss control.
3. Dismiss it; switch tabs and back — the banner stays dismissed.
4. Open a `.doc` or `.xls`: its office tab shows the same banner exactly as before.
5. Close the converted preview tab, reopen the same `.ppt`: the banner appears again (a new
   conversion creates a fresh record).

## What each scenario proves

| Scenario | Success criteria |
| --- | --- |
| 1 | SC-001, SC-002, SC-004, SC-005 |
| 2 | Per-file coverage gate; no cross-package regressions |
| 3 | SC-003, package and type boundaries |
| 4 | SC-001 end-to-end in the assembled app; snapshot truth |
| Manual | FR-003, FR-006, FR-007 user-visible behavior |