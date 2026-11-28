# Tasks: Saved Document Reading

**Input**: Design documents from `specs/005-read-saved-documents/`

**Prerequisites**: [plan.md](./plan.md), [spec.md](./spec.md), [research.md](./research.md), [data-model.md](./data-model.md), [contracts/](./contracts/), [quickstart.md](./quickstart.md)

**Tests**: Included and required — the repository enforces per-file 100% coverage
(`vitest.config.ts`) and [quickstart.md](./quickstart.md) maps every acceptance
scenario to a test.

**Organization**: One P1 user story. The work is additive to
`@forwork/tool-office`; the foundational phase prepares the three shared files
(runtime port, refusal mapper, harness config) before the story module lands.

## Format: `[ID] [P?] [Story] Description`

- **[P]**: Can run in parallel (different files, no dependencies)
- **[Story]**: Which user story this task belongs to (US1)
- Include exact file paths in descriptions

## Phase 1: Setup

**Purpose**: Start from a known-good tree

- [ ] T001 Confirm the baseline from the worktree root: `corepack pnpm exec vitest run packages/document/tool-office/tests packages/document/office-exchange/tests` is green and `git status` shows only the 005 spec artifacts. Record the command and result for the eventual evidence note; make no source changes.

---

## Phase 2: Foundational (Blocking Prerequisites)

**Purpose**: The port, the refusal vocabulary, and the harness knob shared by the
new tool and its tests. `index.ts` is deliberately *not* touched here; its
binding and schema edits stay inside the user story task to avoid two writers.

**⚠️ CRITICAL**: No story implementation can begin until this phase is complete.

- [ ] T002 [P] Widen the exchange seam in `packages/document/tool-office/src/runtime.ts`: rename `OfficeWritePort` to `OfficeExchangePort`, add `read(path, signal?): Promise<ExchangeReadResult>` beside the existing `write`, and add `maxReadCells`, `maxReadParagraphs`, `maxReadBytes` to `DocumentToolConfig` (research D1, D5, D10). Keep the existing `write` member and all other ports untouched. The `read` result type comes from `@forwork/office-exchange` (`ExchangeReadResult`).
- [ ] T003 [P] Extend `OfficeToolErrorCode` with `malformed-document` and add a dedicated read-failure mapper (exported, e.g. `mapReadFailure`) in `packages/document/tool-office/src/errors.ts`: `conversion-failed` → `malformed-document`, `too-large` → `bound-exceeded`, `unsupported-format` → `unsupported-format`, `unsupported-feature` → `unsupported-feature`, `not-implemented` → `unavailable`, `out-of-scope` → `out-of-scope`; non-`OfficeExchangeError` rethrown (research D6). Do not change `mapFailure`/`mapFsFailure`, which the six existing tools use.
- [ ] T004 [P] Extend the harness config type in `packages/document/tool-office/tests/harness.ts` with optional `maxReadCells`, `maxReadParagraphs`, `maxReadBytes` beside the existing caps, passed through to the plugin as today. No runtime behavior change; existing call sites must compile unchanged.

**Checkpoint**: Foundation ready — the port compiles, the refusal codes exist, and tests can mount lowered read caps.

---

## Phase 3: User Story 1 - Read a Saved File by Path (Priority: P1) 🎯 MVP

**Goal**: `document_read_saved` reads a saved `.xlsx`/`.xlsm`/`.docx`/`.docm`
by workspace path, returns a bounded summary, reports unsupported and preserved
classes, refuses missing/out-of-scope/unsupported/malformed/oversized inputs,
and never opens, writes, or registers a document.

**Independent Test**: From a workspace containing a known workbook and a known
document, neither open in the editor, read each by path; the content matches,
the open-document set and both files' bytes are unchanged, and every refusal
path returns its own stable code.

### Implementation for User Story 1

- [ ] T005 [US1] Implement the tool and its shaping helpers in `packages/document/tool-office/src/read-saved.ts`: validate the request per [contracts/document-read-saved.tool.md](./contracts/document-read-saved.tool.md), classify the extension (legacy → `unsupported-format` naming `document_convert`; presentation/unknown → `unsupported-format`), confine with `confineToolPath`, stat before read (`undefined` → `document-missing`, non-file → `invalid-request`, size over cap → `bound-exceeded`), call `runtime.exchange.read`, shape the workbook/document summaries, and map failures with `mapReadFailure`/`mapFsFailure` (research D2–D4, D6). Export the tool definition for registration and the `reportedSize` helper (`size ?? 0`, research D3). Cite [data-model.md](./data-model.md): `SavedDocumentReadRequest.path`, `SavedDocumentReadRequest.maxCells`, `SavedDocumentReadRequest.maxParagraphs`; `SavedDocumentContent.status`, `.path`, `.format`, `.bytes`, `.workbook`, `.document`, `.unsupported`, `.preserved`, `.truncated`; `WorkbookSummary.sheets`, `.totalCells`, `.cells`; `CellEntry.sheet`, `.row`, `.column`, `.value`, `.formula`; `DocumentSummary.paragraphs`, `.totalParagraphs`; `Refusal.code`, `Refusal.message`. Key rules: formula wins over a stored literal; `truncated` iff returned list shorter than the total; unsupported/preserved are unique ascending kind strings.
- [ ] T006 [US1] Add `packages/document/tool-office/tests/read-saved.spec.ts` covering the independent test and acceptance map: two-sheet 1,000-cell workbook via the product's own writer (sheet order, totals, value and formula cells); 50-paragraph document; empty sheet and empty document; `.xlsm`/`.docm` read like their siblings with `macro` in `preserved` (committed fixtures); lowered cell/paragraph caps set `truncated` with true totals; per-call overrides lower the cap and an override above the deployment cap or a non-positive one is `invalid-request`; refusal matrix (`document-missing`, `out-of-scope` incl. symlink/relative escape, legacy, `.pptx`, unknown, directory, malformed garbage bytes, oversized via lowered `maxReadBytes`, pre-aborted signal rethrow); repeat-read identity; command log and document events empty; source bytes hash-identical; the six existing definitions unchanged; `reportedSize` both ways (research D8). Use the harness from `tests/harness.ts`.
- [ ] T007 [US1] Wire the tool in `packages/document/tool-office/src/index.ts`: bind `read` on the exchange port in `runtimeOf` to `ctx.get('officeExchange').read`, add the three read caps to the Config schema and `resolveToolConfig` (defaults 200 / 200 / 26,214,400, positive safe integers), register the new definition beside the existing loop, and update `tests/document-tools.spec.ts` for seven tool names and the three new resolved-default fields. Update the module JSDoc counting words from six to seven tools. The six existing definitions must remain byte-identical (FR-010, research D10).

**Checkpoint**: US1 fully functional and independently testable; MVP deliverable. Run `corepack pnpm exec vitest run packages/document/tool-office/tests/read-saved.spec.ts packages/document/tool-office/tests/document-tools.spec.ts` before moving on.

---

## Phase 4: Polish & Cross-Cutting Concerns

**Purpose**: Documentation truth and the full verification ladder

- [ ] T008 [P] Update `docs/subsystems/office-editing.md` and `docs/subsystems/office-editing.zh.md`, plus `packages/document/tool-office/README.md`, `README.zh.md`, and `.i18n.yaml`: seven tools, the saved-read behavior, caps and refusal codes, and the non-opening guarantee; regenerate translation hashes per repository convention.
- [ ] T009 [P] Update the tool-office catalog notes in `scripts/gen-tool-catalog.ts` so the `requires` prose covers saved reads, run `corepack pnpm run doc-sync`, and commit the regenerated `docs/tool-catalog.md`; check `AGENTS.md` for a tool inventory that needs updating.
- [ ] T010 Run the full ladder from [quickstart.md](./quickstart.md): `corepack pnpm run typecheck`, `corepack pnpm run lint`, focused vitest for `read-saved.spec.ts`, the full `packages/document/tool-office` and `packages/document/office-exchange` suites, and `corepack pnpm run check:ci:coverage`; record actual output. Fix anything red before reporting completion.

---

## Dependencies & Execution Order

### Phase Dependencies

- **Setup (Phase 1)**: T001 starts immediately.
- **Foundational (Phase 2)**: T002–T004 depend on T001 only for a clean starting state; they touch disjoint files and run in parallel.
- **US1 (Phase 3)**: T005 depends on T002 + T003. T006 depends on T005 + T004. T007 depends on T005 and is the only writer of `src/index.ts` and `tests/document-tools.spec.ts`.
- **Polish (Phase 4)**: T008/T009 after T007 (docs and catalog describe the registered tool set); T010 last.

### Within Each User Story

- Surface module first, then its spec, then registration and the registration-test update; tests must pass at the checkpoint.

### Parallel Opportunities

- Wave A (immediately): T001 alone.
- Wave B (after T001): T002 ∥ T003 ∥ T004.
- Wave C: T005 may start once T002/T003 land and can run alongside T004 (different files).
- Wave D: T006 after T005; T007 after T005 (may run alongside T006 — different files).
- Wave E (docs): T008 ∥ T009.

---

## Parallel Example: Foundational

```bash
Task: "Widen the exchange seam in packages/document/tool-office/src/runtime.ts"
Task: "Add malformed-document and the read-failure mapper in packages/document/tool-office/src/errors.ts"
Task: "Extend harness config with read caps in packages/document/tool-office/tests/harness.ts"
```

## Parallel Example: User Story 1

```bash
# After the foundational phase:
Task: "Implement document_read_saved in packages/document/tool-office/src/read-saved.ts"
# Then, different files, safe together:
Task: "Add read-saved tests in packages/document/tool-office/tests/read-saved.spec.ts"
Task: "Register the tool and update registration tests in packages/document/tool-office/src/index.ts"
```

---

## Implementation Strategy

### MVP First (User Story 1 Only)

1. T001 → T002 ∥ T003 ∥ T004 → T005 → T006 ∥ T007.
2. **STOP and VALIDATE**: run the focused suites and the independent test above.
3. US1 alone delivers the agent's ability to inspect any saved editable file.

### Incremental Delivery

1. Foundation ready → US1 complete (MVP) → validate.
2. Docs and catalog truthful, full ladder green.

---

## Notes

- [P] tasks touch different files; `packages/document/tool-office/src/index.ts` is the single shared file and is edited only by T007.
- Every new/changed file must meet the per-file 100% coverage gate; test tasks are not optional for this feature.
- Refusal codes and messages are part of the contract; amend [contracts/document-read-saved.tool.md](./contracts/document-read-saved.tool.md) before inventing any new code during implementation.
- The exchange package is untouched by this feature; a real seam gap is a blocker to report, not a silent widening.
- Commit after each checkpoint; the director session commits per logical group.