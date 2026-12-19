# Tasks: Rich-Text Residuals and Formula Preservation

**Input**: Design documents from `/specs/003-rich-text-formula-preserve/`

**Prerequisites**: [plan.md](./plan.md), [spec.md](./spec.md), [research.md](./research.md), [data-model.md](./data-model.md), [contracts/](./contracts/), [quickstart.md](./quickstart.md)

**Tests**: Included. The specification and plan make evidence a deliverable (FR-013/FR-014, SC-001–SC-010, Principle VI): every residual class gets a fixture plus a behavior test. Tests are therefore part of the feature, not optional.

**Organization**: Tasks are grouped by user story (US1–US6 from spec.md) so each story is independently implementable and testable.

## Format: `[ID] [P?] [Story] Description`

- **[P]**: Can run in parallel (different files, no dependency on an incomplete task)
- **[Story]**: `US1`–`US6`; setup, foundational, and polish tasks carry no story label
- Every task names an exact file path

## Path Conventions

- Provider source: `packages/document/office-exchange/src/`
- Fixtures and behavior tests: `packages/document/office-exchange/tests/`
- Public record: `docs/user/guide/`, subsystem page: `docs/subsystems/`
- Gates: `scripts/`, registered in the root `package.json`
- Feature deliverables: `specs/003-rich-text-formula-preserve/`

---

## Phase 1: Setup

**Purpose**: Isolate the increment and record the pre-change baseline.

- [x] T001 Create and switch to branch `003-rich-text-formula-preserve` from the current `protective-talk` tip, so `specs/003-rich-text-formula-preserve/` is committed on its own branch and is not swept into PR #1; confirm `git status --short` shows only this feature directory untracked. **Done: the feature branch was cut from `protective-talk`; the spec landed on `main` via `a4ca1b916c` without touching PR #1.**

- [x] T002 Record the pre-change baseline: run `node packages/document/office-exchange/tests/fixtures/generate.mjs --check` (expect 35 fixtures) and `pnpm exec vitest run packages/document/office-exchange/tests/ooxml-preservation.spec.ts packages/document/office-exchange/tests/write-postcondition.spec.ts packages/document/office-exchange/tests/xlsx-splice.spec.ts packages/document/office-exchange/tests/docx-splice.spec.ts`; save the output under an untracked temporary directory outside the repository's `specs/` tree (for example `H:\local\temp\spec-003-baseline\`) for later comparison. **Done at branch start: the 35-fixture baseline and the four spec runs were recorded outside the repo, as instructed (not committed).**

---

## Phase 2: Foundational (Blocking Prerequisites)

**Purpose**: The shared corpus, refusal plumbing, and test scaffolding every user story depends on.

**CRITICAL**: No user story phase starts until this phase is complete.

### Evidence corpus

- [x] T003 Add rich-text spreadsheet fixture builders `buildRichTextSharedXlsx()`, `buildRichTextInlineXlsx()`, and `buildRichTextInlineXlsm()` in `packages/document/office-exchange/tests/fixtures/generate.mjs`: each stores multiple runs (`<si><r>` for shared, `<is><r>` for inline), and at least one cell is visually plain while stored with runs (see `data-model.md` → `RichTextCell.storage`, `RichTextCell.visibleText`).

- [x] T004 Add document fixture builders in `packages/document/office-exchange/tests/fixtures/generate.mjs`: `preserve-formula-display.docx` (display `m:oMathPara`), `preserve-formula-control.docx` (a formula and a field nested inside one `w:sdt`, with the nested constructs inside `<w:sdtContent><w:p>`), `preserve-mixed-run.docx` (text and an image/object marker in one run), and `preserve-formula-macro.docm` (equations, a VBA project, and a mixed text-plus-image paragraph, required by spec US1 scenario 2 and US3 scenario 5); cover `data-model.md` → `Formula.kind`, `ContentControl.scope`, `FieldBlock.kind`.

- [x] T005 Add a plain sibling paragraph to the existing `preserve-multi-media.docx`, `preserve-embedded-object.docx`, and `preserve-field.docx` builders in `packages/document/office-exchange/tests/fixtures/generate.mjs`, so the edit-elsewhere case has a real edit target; keep each block's source-relative position (see `data-model.md` → `InlineObject.relativeOffset`, `FieldBlock.cachedResult`).

- [x] T006 Register the seven new fixtures in the `fixtures` array of `packages/document/office-exchange/tests/fixtures/generate.mjs` in a stable order, growing the corpus from 35 to 42.

- [x] T007 [P] Regenerate the corpus with `node packages/document/office-exchange/tests/fixtures/generate.mjs`, then assert `--check` prints the deterministic count 42 and `git status --short packages/document/office-exchange/tests/fixtures` shows no drift.

- [x] T008 [P] Update the fixture inventory in `packages/document/office-exchange/tests/fixtures/README.md`, `README.zh.md`, and `README.i18n.yaml`: new fixture rows and the deterministic count 42.

### Shared refusal plumbing (R6)

- [x] T009 Expose every coupled candidate from the classifier in `packages/document/office-exchange/src/source/splice.ts` — recurse through content containers (`w:p`, `w:r`) in the candidate scan so constructs nested in `<w:sdtContent>`, `<w:tc>`, or a run are found without reporting the container itself, and return the full candidate list with part and offset instead of callers taking `coupled[0]`; keep the existing independent/coupled vocabulary (see `data-model.md` → `ResidualConstruct.part`, `ResidualConstruct.location`, `ResidualConstruct.element`, `EditAttempt.coupledConstructs`).

- [x] T010 Extend the refusal detail types in `packages/document/office-exchange/src/types.ts` to carry the named-construct list without adding a persisted field; no residual class becomes text-editable and the existing `unsupported-feature` code is reused (see `data-model.md` → `Refusal.code`, `Refusal.constructs`, `Refusal.sourceUnchanged`, `EditOutcome.disposition`, `EditOutcome.errorCode`, `EditOutcome.refusal`, `NamedConstruct.classId`, `NamedConstruct.element`, `NamedConstruct.part`, `NamedConstruct.location`, `NamedConstruct.detail`, `ResidualConstruct.textEditable`).

- [x] T011 [P] Return every coupled construct from the docx provider refusal path in `packages/document/office-exchange/src/provider/docx.ts`: classify `edit.kind === 'delete'` against empty rendered bytes so deleting a unit that carries a coupled construct refuses instead of removing it, and join a deterministic, bounded message in the contract's format (one entry per distinct element in source order, first part and byte offset, occurrence count when repeated) (see `data-model.md` → `Refusal.message`, `NamedConstruct.element`, `NamedConstruct.part`, `NamedConstruct.location`, `EditAttempt.format`, `EditAttempt.sourceDigest`).

- [x] T012 [P] Return every coupled construct from the xlsx provider refusal path in `packages/document/office-exchange/src/provider/xlsx.ts`, including the sheet id and cell reference for each named cell construct (see `data-model.md` → `Refusal.constructs`, `NamedConstruct.location`, `RichTextCell.sheetId`, `RichTextCell.reference`).

- [x] T013 [P] Add classifier coverage in `packages/document/office-exchange/tests/detect.spec.ts` asserting that a unit intersecting several coupled constructs returns all of them, not only the first, and that constructs nested inside `<w:sdtContent><w:p>`, a `<w:tc>` table cell, and a run are found and named (see `data-model.md` → `ResidualConstruct.element`, `ResidualConstruct.location`).

### Corpus and test prerequisites

- [x] T014 Retarget the length-changing corpus edits for `preserve-multi-media.docx`, `preserve-embedded-object.docx`, `preserve-notes.docx`, `preserve-id-collision.docx`, `preserve-header-image.docx`, `preserve-footer-image.docx`, and `preserve-field.docx` in the `EDITS` table of `packages/document/office-exchange/tests/ooxml-preservation.spec.ts` (and any other spec that edits those fixtures) to same-length or after-block edits, so the US3 positional guard does not refuse pre-existing accepted cases.

- [x] T015 Add a reusable assertion helper in `packages/document/office-exchange/tests/write-postcondition.spec.ts` for the refusal postcondition — every construct named, source SHA-256 unchanged, empty `saveFacts()`, content version not advanced — to be reused by US2, US3, and US4 (see `data-model.md` → `Refusal.constructs`, `Refusal.sourceUnchanged`, `EditOutcome.disposition`, `EditOutcome.refusal`, `EditAttempt.coupledConstructs`, `EditAttempt.sourceDigest`).

**Checkpoint**: Corpus is deterministic at 42 fixtures, every coupled construct can be named, and existing preservation tests still pass.

---

## Phase 3: User Story 1 — Formulas survive every edit made elsewhere (Priority: P1)

**Goal**: Prove that an edit outside a formula's paragraph never changes the formula, and that a no-edit save is byte-identical.

**Independent Test**: Edit a different paragraph and a different section in `preserve-formula.docx`, `preserve-formula-display.docx`, and `preserve-formula-macro.docm`; compare every formula byte span with the source, then reopen the saved file in the local LibreOffice smoke.

### Tests for User Story 1

- [x] T016 [US1] Add inline and display formula preservation plus no-op identity cases in `packages/document/office-exchange/tests/ooxml-preservation.spec.ts`: edit a different paragraph/section, assert every `m:oMath` and `m:oMathPara` byte span is identical and the package stays OPC-valid; assert a no-edit save equals the source bytes (see `data-model.md` → `Formula.sourceBytes`).

- [x] T017 [US1] Add the macro-enabled formula case in `packages/document/office-exchange/tests/ooxml-preservation.spec.ts` using `preserve-formula-macro.docm`: edit unrelated text, assert formulas and the VBA project are byte-identical and the macro-enabled content type survives.

- [x] T018 [P] [US1] Add a LibreOffice import/render smoke for the saved formula fixtures in `packages/document/office-exchange/tests/ooxml-engine.spec.ts`, labelled import/render smoke (not a no-repair proof) per plan R9.

### Implementation for User Story 1

- [x] T019 [US1] Verify and, only if evidence shows a gap, correct span coverage so a formula outside the edited span or part is copied verbatim in `packages/document/office-exchange/src/source/splice.ts` and `packages/document/office-exchange/src/provider/docx.ts`; add no re-encode, conversion, or regeneration path (see `data-model.md` → `Formula.kind`, `Formula.part`, `Formula.sourceBytes`). Record the evidence in the story notes; this story is expected to be evidence-only.

**Checkpoint**: US1 passes on its own — formulas preserved off-paragraph, no-op identity proven, macro formula intact.

---

## Phase 4: User Story 2 — A formatted cell keeps its formatting or explains why it cannot (Priority: P1)

**Goal**: Rich-text cells backed by shared strings and by inline strings refuse any edit, name the construct and cell, and never flatten runs; other cells still save.

**Independent Test**: Edit the shared-string and inline-string cells in `preserve-rich-text-shared.xlsx`, `preserve-rich-text-inline.xlsx`, and `preserve-rich-text-inline.xlsm`; verify the documented refusal, unchanged source, and a successful sibling-cell save.

### Tests for User Story 2

- [x] T020 [P] [US2] Add provider-level refusal tests in `packages/document/office-exchange/tests/xlsx-splice.spec.ts` for both storage forms, including a style-only edit, asserting the refusal names the rich-text construct and the cell reference and that a visually plain multi-run cell still refuses (see `data-model.md` → `RichTextCell.storage`, `RichTextCell.visibleText`).

- [x] T021 [P] [US2] Add end-to-end postcondition tests in `packages/document/office-exchange/tests/write-postcondition.spec.ts` for `.xlsx` and `.xlsm` rich-text cells: source SHA-256 unchanged, no `document/save` fact, version not advanced, a sibling cell/sheet still saves, and the `.xlsm` VBA project survives.

### Implementation for User Story 2

- [x] T022 [US2] Make the xlsx provider decide the rich-text outcome from the stored representation and name it for both forms in `packages/document/office-exchange/src/provider/xlsx.ts`; leave `xl/sharedStrings.xml` untouched and do not repoint indices (see `data-model.md` → `RichTextCell.storage`, `RichTextCell.sharedStringIndex`, `RichTextCell.visibleText`, `RichTextCell.styleIndex`, `RichTextCell.sheetId`, `RichTextCell.reference`, `ResidualConstruct.classId` for the two rich-text class ids).

**Checkpoint**: US1 and US2 both work independently; rich-text cells refuse, adjacent cells save.

---

## Phase 5: User Story 3 — Text next to an image, object, or field survives the edit (Priority: P1)

**Goal**: Mixed paragraphs are carried byte-for-byte when the edit is elsewhere; an edit that changes the block's position or drops it refuses naming the element; a complex field is owned as one block.

**Independent Test**: Edit a plain sibling paragraph beside `w:drawing`, `w:pict`, `w:object`, `w:sdt`, and field blocks and verify byte identity; then attempt same-paragraph position changes and verify the named refusal.

### Tests for User Story 3

- [x] T023 [US3] Add raw-block anchor tests in `packages/document/office-exchange/tests/docx-splice.spec.ts`: a same-length, position-preserving edit accepts and re-emits the block exactly once; a length change before the block, a move, or a drop refuses naming the element (see `data-model.md` → `InlineObject.relativeOffset`, `InlineObject.rawXml`).

- [x] T024 [P] [US3] Add edit-elsewhere survival tests in `packages/document/office-exchange/tests/ooxml-preservation.spec.ts` for `preserve-multi-media.docx`, `preserve-embedded-object.docx`, `preserve-field.docx`, `preserve-mixed-run.docx`, `preserve-formula-control.docx`, and the mixed text-plus-image paragraph in `preserve-formula-macro.docm`: raw block XML, media entries, and relationship entries stay byte-identical (see `data-model.md` → `FieldBlock.cachedResult`, `ContentControl.rawXml`, `InlineObject.mediaParts`, `InlineObject.relationshipIds`).

- [x] T025 [P] [US3] Add coupled-refusal postcondition tests in `packages/document/office-exchange/tests/write-postcondition.spec.ts` naming `w:drawing`, `w:pict`, `w:object`, `w:sdt`, `w:fldSimple`, `w:fldChar`, or `w:instrText` as applicable for both a coupled replace and a delete of the carrying unit, with unchanged source and no save fact (see `data-model.md` → `Refusal.constructs`, `NamedConstruct.element`).

- [x] T026 [P] [US3] Extend the LibreOffice image/object import smoke in `packages/document/office-exchange/tests/ooxml-engine.spec.ts` so a saved mixed fixture opens with the image or object visible.

### Implementation for User Story 3

- [x] T027 [US3] Capture a complex field as one raw block from `w:fldChar` begin through its end marker, including instruction and cached result, in `packages/document/office-exchange/src/provider/docx.ts`, so the result is no longer an editable model run (see `data-model.md` → `FieldBlock.kind`, `FieldBlock.rawXml`, `FieldBlock.instruction`, `FieldBlock.cachedResult`, `FieldBlock.paragraphKey`, `FieldBlock.relativeOffset`).

- [x] T028 [US3] Add the raw-block positional anchor guard in `packages/document/office-exchange/src/provider/docx.ts`: re-emit the block once only when its source-relative paragraph offset is unchanged; otherwise refuse naming the element instead of guessing (see `data-model.md` → `InlineObject.element`, `InlineObject.rawXml`, `InlineObject.relativeOffset`).

- [x] T029 [US3] Keep `w:sdt` whole — body-level as its own anchor unit, inline as a paragraph raw child — and refuse a coupled control edit, including a delete of the control's unit, naming `w:sdt` without removing or flattening the control, in `packages/document/office-exchange/src/provider/docx.ts` (see `data-model.md` → `ContentControl.scope`, `ContentControl.rawXml`, `ContentControl.unitKey`, `ContentControl.paragraphKey`, `ContentControl.boundText`).

**Checkpoint**: US1–US3 work independently; mixed content survives edit-elsewhere and refuses on coupling.

---

## Phase 6: User Story 4 — Editing a formula's paragraph refuses instead of corrupting it (Priority: P1)

**Goal**: Any edit inside a formula-bearing paragraph refuses before writing, names `m:oMath` or `m:oMathPara` (and every other coupled construct), and leaves the source intact.

**Independent Test**: Edit text inside inline and display formula paragraphs and verify the named refusal, unchanged digest, and zero save facts; confirm a different paragraph still saves.

### Tests for User Story 4

- [x] T030 [P] [US4] Add formula paragraph refusal tests in `packages/document/office-exchange/tests/write-postcondition.spec.ts`: inline `m:oMath` and display `m:oMathPara` edits — both replace and delete — refuse naming the exact element, source hash unchanged, no save fact, version unchanged, and a different equation-free paragraph still saves (see `data-model.md` → `Formula.kind`, `Formula.element`, `Formula.sourceBytes`).

- [x] T031 [P] [US4] Add a reopen/render assertion in `packages/document/office-exchange/tests/ooxml-preservation.spec.ts` (or the engine smoke) confirming a refused formula edit leaves the equation intact and renderable on reopen.

- [x] T032 [US4] Add the multi-construct naming test in `packages/document/office-exchange/tests/write-postcondition.spec.ts` using `preserve-formula-control.docx`, whose formula and field sit inside `<w:sdtContent><w:p>`, asserting `w:sdt`, `m:oMath`, and `w:fldSimple` are all named in one refusal even though the scan starts from the outer control (see `data-model.md` → `Refusal.constructs` — non-empty, and `Refusal.message` contains every construct's `NamedConstruct.element`).

### Implementation for User Story 4

- [x] T033 [US4] Couple any paragraph containing `m:oMath` and name the exact element in the refusal for both a replace and a delete of the paragraph in `packages/document/office-exchange/src/provider/docx.ts` (and `packages/document/office-exchange/src/detect.ts` if the vocabulary lives there), guaranteeing no partial paragraph rewrite (see `data-model.md` → `ResidualConstruct.representation` = `math`, `Formula.kind`, `Formula.element`, `Formula.paragraphKey`).

- [x] T034 [US4] Verify display math (`m:oMathPara`) is classified as coupled and named; add the classification if only inline math is currently covered, in `packages/document/office-exchange/src/provider/docx.ts` and `packages/document/office-exchange/src/detect.ts` (see `data-model.md` → `Formula.kind`, `Formula.element`).

**Checkpoint**: All four P1 stories pass independently; every formula paragraph edit refuses with full naming.

---

## Phase 7: User Story 5 — Known limitations are public and match actual behavior (Priority: P2)

**Goal**: One user-facing English/Chinese record lists exactly the nine residual classes with outcome, reason, alternative, and evidence; a gate keeps it consistent with tested behavior.

**Independent Test**: Run the record gate and compare each row with its fixture and test; confirm the refusal messages name the same elements and no row claims an editable capability.

### Content

- [x] T035 [P] [US5] Author `docs/user/guide/office-limitations.md` with exactly the nine closed class ids, once each, each row carrying construct, outcome, reason, alternative, `elements`, `fixture`, `test`, and `editable: false` (see `data-model.md` → `KnownLimitationEntry.classId`, `KnownLimitationEntry.construct`, `KnownLimitationEntry.outcome`, `KnownLimitationEntry.reason`, `KnownLimitationEntry.alternative`, `KnownLimitationEntry.elements`, `KnownLimitationEntry.fixture`, `KnownLimitationEntry.test`, `KnownLimitationEntry.editable`; each row's fixture/test pair comes from `ResidualConstruct.evidence`).

- [x] T036 [P] [US5] Author the Chinese pair `docs/user/guide/office-limitations.zh.md` and the pairing record `docs/user/guide/office-limitations.i18n.yaml` with the same class ids and rows; run `pnpm run verify-translation-pairing --write docs/user/guide/office-limitations.md`.

- [x] T037 [P] [US5] Link the record from the "Continue" navigation in `docs/user/guide/index.md` and `docs/user/guide/index.zh.md`, and register the page pair in the `homeAndGuide` `pairedPages([...])` list in `website/docs.ts` with its route, `label {root, en}`, `sidebar {root: 'zh-guide', en: 'en-guide'}`, section, and order, so the documentation website publishes both locales.

### Gate

- [x] T038 [US5] Implement `scripts/verify-office-limitations.ts`: closed class set with no duplicate or missing id, a non-empty `elements` list on every entry, every refusal element token for a class present in that class entry's `elements`, referenced fixture exists under `packages/document/office-exchange/tests/fixtures/`, referenced test name exists in the named spec, no residual is described as editable, and the formula entry makes no delivery claim (see `data-model.md` → `KnownLimitationsRecord.schemaVersion`, `KnownLimitationsRecord.generatedFor`, `KnownLimitationsRecord.entries`, `KnownLimitationsRecord.locales`, `KnownLimitationsRecord.feasibilityRef`, `KnownLimitationEntry.elements`).

- [x] T039 [P] [US5] Add `scripts/verify-office-limitations.spec.ts` covering a missing class, an extra class, a duplicate class, a missing fixture, an unknown test name, and an editable-formula claim.

- [x] T040 [US5] Register the gate: add `"verify-office-limitations": "tsx scripts/verify-office-limitations.ts"` to the root `package.json` scripts and a `pnpmScript('office-limitations', 'verify-office-limitations', { label: 'office limitations', quick: true })` entry to the doc-sync leaf gates in `scripts/run-gates.ts`.

### Developer and subsystem docs

- [x] T041 [P] [US5] Update `packages/document/office-exchange/README.md`, `README.zh.md`, and `README.i18n.yaml` to keep only implementation-level limitations, link the public record instead of duplicating its rows, and link the feature-local feasibility report named by the record's `feasibilityRef` (see `data-model.md` → `KnownLimitationsRecord.feasibilityRef`); keep `verify-package-readme-limitations` green.

- [x] T042 [P] [US5] Update `docs/subsystems/office-exchange.md`, `docs/subsystems/office-exchange.zh.md`, and `docs/subsystems/office-exchange.i18n.yaml` with the residual and formula semantics and a link to the public record.

**Checkpoint**: Record, gate, and docs agree with the behavior proven in US1–US4.

---

## Phase 8: User Story 6 — Decide any editable-formula investment from evidence without shipping it (Priority: P2)

**Goal**: A written feasibility validation answers the fixed six questions with local evidence, adopts no dependency, and ships no formula capability.

**Independent Test**: Review `feasibility-validation.md` against the six questions, confirm each is answered with cited evidence, and confirm the package has no new dependency or editable-formula surface.

- [x] T043 [US6] Write `specs/003-rich-text-formula-preserve/feasibility-validation.md` answering the fixed six questions from plan R8 with cited local evidence (`@univerjs/docs` 1.4.0 types, `packages/document/office-exchange/package.json`, `pnpm-lock.yaml`); include building blocks with `exists` / `must-build` / `unproven`, fidelity and round-trip risks, a recommendation with conditions, and the statements that no capability ships and no date is promised (see `data-model.md` → `FeasibilityValidation.questions`, `FeasibilityValidation.buildingBlocks`, `FeasibilityValidation.risks`, `FeasibilityValidation.recommendation`, `FeasibilityValidation.conditions`, `FeasibilityValidation.deliveryCommitment`, `FeasibilityValidation.dependenciesAdopted`).

- [x] T044 [P] [US6] Verify and record in the report that no product OMML/LaTeX dependency was added and no editable-formula surface exists, by inspecting `packages/document/office-exchange/package.json` and `pnpm-lock.yaml`.

**Checkpoint**: US6 is evidence-only; the product surface is unchanged.

---

## Phase 9: Polish & Cross-Cutting Concerns

**Purpose**: Product-visible refusal evidence, coverage, and the full gate ladder.

- [x] T045 First author the refused-save case in `apps/web/tests/document-preview.e2e.ts`: open a formula-bearing fixture, attempt a coupled edit, assert the localized refusal message and no `document/save`, and confirm the original file is unchanged. Then refresh and verify the keyless Web save-refusal snapshot: run `DSH_SNAPSHOT=refresh pnpm run test:web`, inspect the office save-refusal snapshot under `snapshots/web/document-preview/`, then re-run without refresh and confirm it passes with no `document/save` and the original file unchanged.

- [x] T046 Run the focused coverage command from [quickstart.md](./quickstart.md) S9 against `packages/document/office-exchange/src/**/*.ts` and close any uncovered branch in `src/source/splice.ts`, `src/provider/docx.ts`, `src/provider/xlsx.ts`, or `src/types.ts`.

- [x] T047 Run the full local gate ladder: `pnpm run typecheck`, `pnpm run lint`, `pnpm run build:artifacts`, `pnpm run build:check`, `pnpm run verify-translation-pairing`, and `pnpm run doc-sync`; fix any documentation, pairing, or budget failure in the same change.

- [x] T048 [P] Reconcile `specs/003-rich-text-formula-preserve/quickstart.md` with any command, fixture name, or path that changed during implementation.

- [x] T049 Defer committing until the user explicitly asks; then commit the feature on branch `003-rich-text-formula-preserve` as one reviewed change set and open a PR only when asked; do not push to the upstream remote and do not commit `specs/003-*` onto `protective-talk`. **Done: the feature landed on `main` as reviewed commits `a0f053c094`, `fbe19f3895`, `81b210613a`, `55e0dc55ac`, and `13b4211dc7`; nothing was pushed to `protective-talk` and no `specs/003-*` was committed there.**

---

## Dependencies & Execution Order

### Phase Dependencies

- **Setup (Phase 1)**: starts immediately.
- **Foundational (Phase 2)**: depends on Setup; blocks every user story.
- **User Stories (Phase 3–8)**: depend on Foundational. US1, US2, and US6 are independent of each other. US5 depends on the evidence produced by US1–US4. US3 and US4 both edit `src/provider/docx.ts`, so they are ordered (US3 before US4) rather than parallel.
- **Polish (Phase 9)**: depends on all desired stories.

### User Story Dependencies

- **US1 (P1)**: after Foundational; no dependency on another story.
- **US2 (P1)**: after Foundational; no dependency on another story.
- **US3 (P1)**: after Foundational; no dependency on US1/US2, but shares `src/provider/docx.ts` with US4.
- **US4 (P1)**: after Foundational and after US3 (same provider file; multi-construct naming builds on the US3 field/control capture).
- **US5 (P2)**: after US1–US4, because every record row must cite a fixture and a test that already exist.
- **US6 (P2)**: after Foundational; independent of all code stories.

### Within Each Story

- Tests first, then implementation; tests must fail before the implementation lands.
- Fixture builders precede fixture registration, regeneration, and inventory updates.
- Provider behavior precedes the end-to-end postcondition test that asserts it.
- Docs and the record gate land with the behavior they describe.

### Parallel Opportunities

- Foundational: T007/T008 (regeneration and inventory), T011/T012 (docx and xlsx providers), T013 (classifier test), T015 (assertion helper) run in parallel; T003–T006 are one file (`generate.mjs`) and stay sequential.
- US1: T016, T017, and T019 touch `ooxml-preservation.spec.ts` and `src/` and stay sequential; T018 (`ooxml-engine.spec.ts`) is parallel.
- US2: T020 (`xlsx-splice.spec.ts`) and T021 (`write-postcondition.spec.ts`) are parallel.
- US3: T023–T026 are parallel across four spec files; T027–T029 are sequential in `src/provider/docx.ts`.
- US5: T035–T037 and T039 are parallel; T038 and T040 are sequential with them.
- US6: T044 is parallel with T043 once the report draft exists.

---

## Parallel Example: User Story 3

```text
# Launch the four US3 test tasks together (four different spec files):
Task T023: raw-block anchor tests in packages/document/office-exchange/tests/docx-splice.spec.ts
Task T024: edit-elsewhere survival in packages/document/office-exchange/tests/ooxml-preservation.spec.ts
Task T025: coupled-refusal naming in packages/document/office-exchange/tests/write-postcondition.spec.ts
Task T026: image/object import smoke in packages/document/office-exchange/tests/ooxml-engine.spec.ts
```

```text
# US3 implementation stays sequential (one provider file):
Task T027: whole-field raw capture in src/provider/docx.ts
Task T028: raw-block positional anchor guard in src/provider/docx.ts
Task T029: content-control carry and refusal in src/provider/docx.ts
```

---

## Implementation Strategy

### MVP First (P1 stories)

1. Complete Phase 1 (Setup) and Phase 2 (Foundational).
2. Complete US1 (formula preservation evidence), then US2 (rich-text cells), then US3 (mixed content), then US4 (formula refusal).
3. **STOP and VALIDATE**: run the quickstart S2–S6 checks; each P1 story must pass independently.
4. The record gate and feasibility report can follow as the P2 increment.

### Incremental Delivery

1. Foundational corpus + naming plumbing → no behavior change, existing tests still pass.
2. US1 → formula preservation proven and documented in tests.
3. US2 → rich-text cells refuse with naming; adjacent cells save.
4. US3 → mixed content anchored and carried; coupled edits refuse.
5. US4 → formula paragraphs refuse with full naming.
6. US5 → public record matches every proven outcome and is gate-checked.
7. US6 → feasibility evidence delivered without shipping capability.
8. Polish → Web refusal snapshot, coverage, full gate ladder.

---

## Notes

- `[P]` marks different files only; tasks in one file (notably `generate.mjs` and `src/provider/docx.ts`) stay sequential to avoid conflicting writes.
- No new dependency, no new persisted field, no `SESSION_FORMAT_VERSION` change, and no new Remote error code (plan R10); refusals keep `unsupported-feature`.
- Do not modify `specs/001-office-agent-framework/` or `specs/002-in-place-ooxml-save/`, and do not amend the constitution (stays 3.2.0).
- Every refusal must name every coupled construct, leave the source byte-identical, produce no output, and append no save fact.
- Verify tests fail before each implementation task; do not commit or push until the user explicitly asks (see T049).
