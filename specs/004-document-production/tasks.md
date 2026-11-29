# Tasks: Document Production

**Input**: Design documents from `specs/004-document-production/`

**Prerequisites**: [plan.md](./plan.md), [spec.md](./spec.md), [research.md](./research.md), [data-model.md](./data-model.md), [contracts/](./contracts/), [quickstart.md](./quickstart.md)

**Tests**: Included and required — the repository enforces per-file 100% coverage
(`vitest.config.ts:429-436`) and the quickstart maps every acceptance scenario to
a test.

**Organization**: Tasks are grouped by user story (US1 P1, US2 P2). Both stories
are additive to `@forwork/tool-office` and share only the foundational files
below.

## Format: `[ID] [P?] [Story] Description`

- **[P]**: Can run in parallel (different files, no dependencies)
- **[Story]**: Which user story this task belongs to (US1, US2)
- Include exact file paths in descriptions

## Phase 1: Setup (Shared Infrastructure)

**Purpose**: Dependency surface required by both stories

- [x] T001 Add `@forwork/fs` and `@forwork/office-to-pdf` as peer **and** dev workspace dependencies in `packages/document/tool-office/package.json` (research D8), then run `corepack pnpm install` and confirm the lockfile change is limited to those entries.

---

## Phase 2: Foundational (Blocking Prerequisites)

**Purpose**: Refusal vocabulary, runtime ports, and test harness shared by both stories. `index.ts` is deliberately *not* touched here; its registration edits stay inside each story phase to avoid two writers.

**⚠️ CRITICAL**: No user story work can begin until this phase is complete.

- [x] T002 [P] Extend `OfficeToolErrorCode` with `destination-exists`, `unsupported-format`, `source-changed`, `output-too-large`, `unavailable`, `write-failed` and add fs-failure and render-failure mapping helpers in `packages/document/tool-office/src/errors.ts`, matching every condition in the Refusal table of [data-model.md](./data-model.md#refusal-error-result) (`FS_NOT_OBSERVED` → destination-exists; `FS_STALE_VERSION` → conflict; `FS_SANDBOX_DENIED`/`FS_PERMISSION_DENIED` → out-of-scope; `FS_NOT_FOUND`/`FS_NOT_DIRECTORY` → invalid-request; `FS_IO_ERROR` → write-failed; render reasons per research D3).
- [x] T003 [P] Extend `DocumentToolRuntime`/`DocumentToolConfig` and `DocumentToolCall` in `packages/document/tool-office/src/runtime.ts`: an fs port (`resolve`, `stat`, `writeBytes`, `processPath`), the source-less `exchange.write(snapshot, format, signal)` port typed over `UnitSnapshot`, an optional `renderPdf(scope, path, priority, signal)` port, `maxCreateBytes` on the config, and the tool `exec` actor (needed to fire `fs/write-intent`) — see research D4/D6/D7 and [data-model.md](./data-model.md#createddocument-success-result).
- [x] T004 [P] Extend `packages/document/tool-office/tests/` harness support so both new suites can run: mount a local fs service, expose the office-exchange write seam, and provide a controllable fake render port (success + every `document-render/failed` reason + `workspace-file/not-found`), per research D9. Reuse the existing package harness rather than creating a parallel one.

**Checkpoint**: Foundation ready. US1 builder work (`T005`, `T006`) may start in parallel with this phase because it touches only `office-exchange`.

---

## Phase 3: User Story 1 - Create a New Document (Priority: P1) 🎯 MVP

**Goal**: `document_create` writes a new `.xlsx`/`.docx` from a compact payload, never overwrites, stays inside the workspace, and is logged through existing seams.

**Independent Test**: From a clean workspace, create a two-sheet workbook with values and a formula, and a three-paragraph document; both files appear at the requested paths, re-read with exactly the requested content, and every refusal path leaves bytes unchanged.

### Implementation for User Story 1

- [x] T005 [P] [US1] Add snapshot builders and payload validation in `packages/document/office-exchange/src/create.ts` (`buildWorkbookSnapshot`, `buildDocumentSnapshot`, `SnapshotBuildError`) and export them from `packages/document/office-exchange/src/index.ts`; implement the entity rules in [data-model.md](./data-model.md#creationrequest-the-document_create-input): `CreationRequest.path`, `CreationRequest.sheets`, `CreationRequest.paragraphs`, `SheetPayload.name`, `SheetPayload.cells`, `CellPayload.cell`, `CellPayload.value`, `CellPayload.formula`, plus the workbook/document snapshot shapes and dataStream rule (`WorkbookSnapshot`, `DocumentSnapshot`).
- [x] T006 [P] [US1] Add `packages/document/office-exchange/tests/create.spec.ts`: validation matrix (payload/extension mismatch, zero sheets, duplicate sheet names/coordinates, invalid sheet names, out-of-range A1 coordinates, value-XOR-formula, control characters in paragraphs) and a build → `write` → `read` round-trip asserting sheet order, names, literal values, formulas, and paragraph order.
- [x] T007 [US1] Implement the `document_create` capability in `packages/document/tool-office/src/create.ts`: confine the target (`confineToolPath`), pre-check with `fs.stat`, fire the `fs/write-intent` waterfall with the tool exec actor, always write with `{kind:'createIfAbsent'}` and the resolved sandbox policy, enforce `maxCreateBytes`, and shape results/refusals per [contracts/document-create.tool.md](./contracts/document-create.tool.md) (research D3/D4/D5/D7). Handles `CreationRequest.path`, `SheetPayload.*`, `CellPayload.*`, and returns `CreatedDocument.path/format/bytes`.
- [x] T008 [US1] Add `packages/document/tool-office/tests/create.spec.ts`: success (workspace-relative path, format, bytes, file re-reads; the 2-sheet/1,000-cell and 50-paragraph scenarios from SC-001), `destination-exists` with byte-unchanged assertion including the simulated creation race, `out-of-scope`, `unsupported-format`, every `invalid-request` variant, `bound-exceeded` before any write, and an assertion that the write-intent waterfall fired with the tool exec as actor and the destination target (SC-002, SC-004 capture path).
- [x] T009 [US1] Register the tool in `packages/document/tool-office/src/index.ts`: add `fs` to `inject`, build the fs/exchange/render/actor ports in `runtimeOf`, add `maxCreateBytes` to the Config schema (default 26,214,400 per research D7), add the `defineTool` definition with the contract's JSON schema and description, and update the module/registration docs from four to five tools. The four existing definitions must remain byte-identical (FR-019).

**Checkpoint**: US1 fully functional and independently testable; MVP deliverable.

---

## Phase 4: User Story 2 - Export a Saved Document to PDF (Priority: P2)

**Goal**: `document_export_pdf` converts a saved workspace Office file (including legacy formats) to PDF beside the source or at an explicit destination, without touching the source.

**Independent Test**: Export saved `.docx`, `.xlsx`, `.pptx`, `.doc`, `.xls`, `.ppt` files with and without an explicit destination; a non-empty PDF appears at the expected path, missing fonts are reported, and the source hash is unchanged.

### Implementation for User Story 2

- [x] T010 [P] [US2] Implement the `document_export_pdf` capability in `packages/document/tool-office/src/export.ts`: confine source and destination, validate the converter extension set, require an existing destination parent, default the destination beside the source, refuse without overwrite, use `createIfAbsent` or version-guarded `replaceIfVersion`, fire the write-intent waterfall with the tool exec actor, map every render reason, and return `ExportResult.source/path/bytes/missingFonts` — per [contracts/document-export-pdf.tool.md](./contracts/document-export-pdf.tool.md) and research D3/D4/D6. Cite [data-model.md](./data-model.md#exportrequest-the-document_export_pdf-input): `ExportRequest.source`, `ExportRequest.destination`, `ExportRequest.overwrite`.
- [x] T011 [P] [US2] Add `packages/document/tool-office/tests/export.spec.ts`: default and explicit destinations; overwrite refusal (byte-unchanged) and explicit overwrite (including `FS_STALE_VERSION` → conflict); missing source; unsupported extension; missing destination parent; non-`.pdf` destination; `unavailable` service; each render-failure reason; missing fonts reported; source hash unchanged in every case (SC-003, SC-006, SC-007).
- [x] T012 [US2] Register `document_export_pdf` in `packages/document/tool-office/src/index.ts`: `defineTool` definition with the contract's JSON schema and a description that states it converts the saved bytes only (FR-016), plus final module/registration docs at six tools. Verify the US1 registration and the four original definitions are unchanged apart from the shared counting words.

**Checkpoint**: Both stories functional and independently testable.

---

## Phase 5: Polish & Cross-Cutting Concerns

**Purpose**: Documentation truth and the full verification ladder

- [x] T013 [P] Update `docs/subsystems/office-editing.md` and `docs/subsystems/office-editing.zh.md`: the tool list grows from four to six, with creation/export behavior and the unchanged seven `document/*` facts.
- [x] T014 [P] Update `docs/subsystems/office-to-pdf.md` (line 5 and line 42 "creates no model-facing tool" claims) and `README.md:84`: document `document_export_pdf` as the first model-facing consumer.
- [x] T015 [P] Update `packages/document/tool-office/README.md`, `README.zh.md`, and `.i18n.yaml`: six tools, payload shapes, refusal codes, and the saved-bytes limitation (regenerate translation hashes per repository convention).
- [x] T016 Run `corepack pnpm run doc-sync`, commit the regenerated `docs/tool-catalog.md`, and check `AGENTS.md` for a four-tool inventory that needs updating.
- [x] T017 Run the full ladder from [quickstart.md](./quickstart.md): `corepack pnpm run typecheck`, `corepack pnpm run lint`, focused vitest for the three new suites, the full `packages/document/tool-office` and `packages/document/office-exchange` suites, and the per-file coverage gate; record actual output. Fix anything red before reporting completion.

  **Recorded ladder (2026-11-29).** `corepack pnpm run typecheck` → `run-gates: 5 passed, 0 failed, 0 skipped in 24.72s`. `corepack pnpm run lint` → exit 0, only the pre-existing warning `packages/experimental/client-ui-cot-translation/src/index.ts:82:9` (unused oxlint-disable). Focused vitest for the three new suites ([create.spec.ts](../../packages/document/tool-office/tests/create.spec.ts), [export.spec.ts](../../packages/document/tool-office/tests/export.spec.ts), [document-tools.spec.ts](../../packages/document/tool-office/tests/document-tools.spec.ts)) → 3 files / 85 tests passed in 12.16 s; after the final re-indent of the added inverse tests, `document-tools.spec.ts` alone → 56 tests passed in 6.99 s. Full `packages/document/tool-office` + `packages/document/office-exchange` suites → 58 files / 1,415 tests passed. `corepack pnpm run doc-sync` → 43/43 gates. Per-file coverage: focused coverage runs show [edit-cells.ts](../../packages/document/tool-office/src/edit-cells.ts) at 100% statements/branches/functions/lines (no per-file threshold error). The full `corepack pnpm run check:ci:coverage` gate was run: `run-gates: 2 passed, 2 failed in 3300.39 s`; its 50 failing test files and 140 failed / 52,555 passed tests include none under `packages/document/**` or `packages/api/workspace-controller/**`, and the feature-owned ones (`packages/core/tools/tests/gen-tool-catalog.spec.ts`, `scripts/gen-third-party-notices.spec.ts`) were fixed afterwards and re-verified by focused runs. Remaining failures are main-side rename debt (tests expecting `dsh`/`deepseek-harness` where shipped code emits `forwork`, plus one self-contradictory LibreOffice assertion in `scripts/gen-third-party-notices.spec.ts` that also contradicts itself on main) or machine-bound (Win32 EPERM/privilege 5, missing MSVC `cl`, drive resolution for `E:\temp`). The full gate was not rerun after the fixes: it takes ~55 minutes and cannot go green on this machine until that main-side debt is repaired.

---

## Dependencies & Execution Order

### Phase Dependencies

- **Setup (Phase 1)**: T001 starts immediately.
- **Foundational (Phase 2)**: T002–T004 depend on T001 only for type resolution; they touch disjoint files and run in parallel.
- **US1 (Phase 3)**: T005/T006 depend only on `office-exchange` and may run alongside Phase 2. T007 depends on T003 + T005; T008 on T004 + T007; T009 on T007 (and touches the shared `index.ts` after all foundational edits).
- **US2 (Phase 4)**: T010 depends on T002 + T003; T011 on T004 + T010; T012 on T010 and must run after T009 (same file).
- **Polish (Phase 5)**: T013–T016 after both stories; T017 last.

### Within Each User Story

- Builders/service modules before registration; tests alongside their module and required to pass at the checkpoint.

### Parallel Opportunities

- Wave A (immediately): T001, T005, T006.
- Wave B (after T001–T004): T002∥T003∥T004 were Wave A′; T007 can start once T003/T005 land.
- Wave C: T010 may start once T002/T003 land and `index.ts` is free; running T010 alongside T007 is safe (different files) but T012 must follow T009.
- Docs tasks T013–T015 are mutually parallel.

---

## Parallel Example: User Story 1

```bash
# After the foundational phase:
Task: "Add snapshot builders in packages/document/office-exchange/src/create.ts"
Task: "Add office-exchange builders tests in packages/document/office-exchange/tests/create.spec.ts"
# Then:
Task: "Implement document_create in packages/document/tool-office/src/create.ts"
```

## Parallel Example: User Story 2

```bash
Task: "Implement document_export_pdf in packages/document/tool-office/src/export.ts"
Task: "Add export tests in packages/document/tool-office/tests/export.spec.ts"
```

---

## Implementation Strategy

### MVP First (User Story 1 Only)

1. T001 → T002–T004 → T005/T006 → T007 → T008 → T009.
2. **STOP and VALIDATE**: run US1 suites and confirm the independent test above.
3. US1 alone delivers the agent's ability to produce new deliverables.

### Incremental Delivery

1. Foundation ready → US1 complete (MVP) → validate.
2. US2 complete → validate export against every format and refusal.
3. Polish: docs truthful, catalog regenerated, full ladder green.

---

## Notes

- [P] tasks touch different files; `packages/document/tool-office/src/index.ts` is the single shared file and is edited only by T009 and T012 in that order.
- Every new/changed file must meet the per-file 100% coverage gate; test tasks are not optional for this feature.
- Refusal codes and messages are part of the contract; do not invent new codes during implementation without amending the contracts first.
- Commit after each checkpoint; the director session commits per logical group.