# Quickstart: Rich-Text Residuals and Formula Preservation

**Feature**: 003-rich-text-formula-preserve

Validation guide only. Implementation lives in `tasks.md`; contracts and entity fields live in [contracts/](./contracts/) and [data-model.md](./data-model.md).

## Prerequisites

- Node >= 24.9 and `pnpm@11.28.5` (`corepack enable` once).
- `pnpm install` at the repository root.
- Windows for the LibreOffice smoke when the engine package is installed; hosts without it skip with the kit's unavailable message. This is an import/render smoke, not a no-repair proof. Desktop Word and Excel are not installed on the validation host.
- The fixture generator writes deterministic binaries; do not hand-edit a fixture.

## S1. Fixture regeneration and inventory

```sh
node packages/document/office-exchange/tests/fixtures/generate.mjs
node packages/document/office-exchange/tests/fixtures/generate.mjs --check
git status --short packages/document/office-exchange/tests/fixtures
```

Expected: `--check` prints the deterministic count 42, the working tree shows no fixture drift, and the inventory in `tests/fixtures/README.md` names the new rich-text, mixed-run, display-formula, formula-in-control (`preserve-formula-control.docx`), and macro formula (`preserve-formula-macro.docm`) fixtures.

## S2. Rich-text cell edit-or-refuse

Use `preserve-rich-text-shared.xlsx`, `preserve-rich-text-inline.xlsx`, and `preserve-rich-text-inline.xlsm`.

```sh
pnpm exec vitest run packages/document/office-exchange/tests/xlsx-splice.spec.ts -t "rich"
pnpm exec vitest run packages/document/office-exchange/tests/write-postcondition.spec.ts -t "run-bearing"
```

Expected per case:

- Editing the shared-string cell or the inline-string cell rejects as `unsupported-feature` and names the rich-text construct and the cell reference.
- A formatting-only change to either cell follows the same refusal.
- The source SHA-256 is unchanged, no `document/save` fact exists, and the content version does not advance.
- Editing a different cell in the same sheet, or a cell in another sheet, saves normally and preserves the untouched rich-text cell.
- The `.xlsm` save keeps the VBA project and the macro-enabled content type.

## S3. Edit beside an inline image, object, or field

Use `preserve-multi-media.docx` (image), `preserve-embedded-object.docx` (object), `preserve-field.docx` (field), and `preserve-mixed-run.docx` (text plus marker in one run). The fixture change adds a plain sibling paragraph to each so the edit-elsewhere case is real.

```sh
pnpm exec vitest run packages/document/office-exchange/tests/ooxml-preservation.spec.ts -t "preserved construct"
pnpm exec vitest run packages/document/office-exchange/tests/docx-splice.spec.ts -t "raw"
```

Expected:

- Editing the plain paragraph saves; the mixed paragraph's `w:drawing`, `w:pict`, `w:object`, or field block is byte-identical, its media/relationship entries are identical, and the saved file opens in LibreOffice with the image or object visible.
- An edit in the same paragraph that keeps the raw block at its source-relative position and XML re-emits the block exactly once.
- An edit that changes a preceding text length, moves the block, or drops it rejects as `unsupported-feature` naming the element (`w:drawing`, `w:pict`, `w:object`, `w:fldSimple`, `w:fldChar`, or `w:instrText`); the source hash is unchanged and no save fact exists.
- A field's cached result is not editable independently; the whole field block is carried.

## S4. Formula preservation beside an edit

```sh
pnpm exec vitest run packages/document/office-exchange/tests/ooxml-preservation.spec.ts -t "formula"
pnpm exec vitest run packages/document/office-exchange/tests/ooxml-preservation.spec.ts -t "no-op save identity"
```

Expected:

- Editing a different paragraph succeeds; every `m:oMath` and `m:oMathPara` byte span is identical to the source, and no formula is re-encoded, converted, or dropped.
- A no-edit save of a formula fixture returns the source bytes unchanged.
- A LibreOffice import/render of the saved file shows the equations in their original places.
- A macro-enabled formula document keeps its VBA project.

## S5. Formula paragraph refusal

```sh
pnpm exec vitest run packages/document/office-exchange/tests/write-postcondition.spec.ts -t "math|equation"
```

Expected:

- Editing any text in a paragraph with `m:oMath` rejects as `unsupported-feature` naming `m:oMath`.
- Editing a display-equation paragraph (`m:oMathPara`) in `preserve-formula-display.docx` rejects naming `m:oMathPara`.
- The source hash is unchanged, no partial rewrite occurs, no `document/save` fact exists, and the content version does not advance.
- A different, equation-free paragraph in the same document still saves.

## S6. Several coupled constructs at once

Use `preserve-formula-control.docx`, which carries a formula and a field inside one content control.

```sh
pnpm exec vitest run packages/document/office-exchange/tests/write-postcondition.spec.ts -t "coupled"
```

Expected: the refusal names every construct that intersects the edit, for example `w:sdt`, `m:oMath`, and `w:fldSimple`; the message lists each construct's part and offset or cell reference; the source is unchanged and no save fact exists.

## S7. Known Limitations record gate

```sh
pnpm exec tsx scripts/verify-office-limitations.ts
pnpm run verify-translation-pairing --write docs/user/guide/office-limitations.md
pnpm run doc-sync
```

Expected:

- The record `docs/user/guide/office-limitations.md` conforms (the gate exits 0) and contains exactly the nine closed class ids, once each.
- Every referenced fixture exists and every referenced test exists.
- No entry describes a residual as editable, and the formula entry makes no delivery claim.
- The English and Chinese pages carry the same rows and the pairing record is current.
- `doc-sync` accepts the new user-guide page, its links, and its budgets.

## S8. Editable-LaTeX feasibility validation

Write and review `specs/003-rich-text-formula-preserve/feasibility-validation.md` against the fixed question set:

1. Does the installed Univer Docs platform expose an equation node or equation plugin? Record the inspected package and type evidence.
2. Which OMML-to-LaTeX and LaTeX-to-OMML paths exist, under which licenses and maintenance, and is any installed?
3. Can an equation render and be edited without re-encoding untouched formulas?
4. Which fidelity and round-trip risks affect matrices, delimiters, fonts, spacing, and Office-specific math?
5. Which building blocks exist, must be built, or are unproven?
6. Is the recommendation feasible, feasible under conditions, or not feasible, and what conditions apply?

Expected: every question has a cited answer, the recommendation follows from the evidence, no dependency is adopted, no delivery date is promised, and the report states that no editable-formula capability ships in this increment.

## S9. Focused coverage and build checks

```sh
pnpm exec vitest run packages/document/office-exchange/tests/ooxml-preservation.spec.ts \
  packages/document/office-exchange/tests/write-postcondition.spec.ts \
  packages/document/office-exchange/tests/xlsx-splice.spec.ts \
  packages/document/office-exchange/tests/docx-splice.spec.ts \
  --coverage \
  --coverage.include='packages/document/office-exchange/src/**/*.ts'
```

```sh
pnpm run typecheck
pnpm run lint
pnpm run build:artifacts
pnpm run build:check
```

Expected: focused coverage is 100% per file for `packages/document/office-exchange/src`; typecheck, lint, and the built-source check pass. Run `pnpm run test:coverage` once before landing and let CI own the full matrix.

## S10. Web save evidence

The refused save is exercised end-to-end in the web shell. `apps/web/tests/document-preview.e2e.ts` seeds a `formula.docx` from `formulaDocxBytes()` (which reads the package fixture `packages/document/office-exchange/tests/fixtures/preserve-formula.docx`), opens it in the Office tab, applies an agent edit to paragraph 1 (`Function: E=mc^2`) through `scaffold.ctx.officeDocument.dispatchCommand`, clicks `[data-office-save]`, and asserts:

- the refusal banner `This edit touches content the editor cannot change, so it was not saved.` appears;
- no `document/save` session event is emitted for the document;
- the file's bytes and modification time are unchanged;
- the tab-dirty marker is absent; the recorded row pins `Tab dirty after refusal: false` (the programmatic apply advances the content version without firing the editor's `onChange`);
- the aria snapshot matches `snapshots/web/document-preview/office-save-refusal.expected.md`, and `snapshots/web/document-preview/document.expected.md` gains a `## Office save refusal` section with `document/save events: 0`, `File bytes unchanged: true`, `Tab dirty after refusal: false`.

The existing `## Office tabs` row (`DOCX save: completed without error; 1 preserved media part unchanged`) stays. Package-level refusal proof remains in S2, S5, and S6; the public record is `docs/user/guide/office-limitations.md`.

```sh
DSH_SNAPSHOT=refresh pnpm exec vitest run --config vitest.web.config.ts apps/web/tests/document-preview.e2e.ts
pnpm exec vitest run --config vitest.web.config.ts apps/web/tests/document-preview.e2e.ts
```

Expected: the refresh run rewrites both goldens and passes 7 tests; the replay run passes 7 tests without touching either file. Do not spell the focused filter as `pnpm run test:web:built -- <file>`: npm forwards the literal `--`, vitest drops the filter, and the whole web suite runs. The full lane remains `pnpm run test:web` (build plus the built web suite).

## Failure triage

- A rich-text cell that saves instead of refusing means the class was decided from visible text rather than the stored representation; inspect the worksheet `<c>` type and the shared-string `<si>` runs.
- A refusal naming only one of several constructs means the provider still returns the first candidate; the contract requires every candidate.
- An image or object moved after an edit usually means a raw block was re-emitted at a stale paragraph offset; the guard should have refused.
- A formula changed after an accepted edit means the span did not cover the formula or the part was regenerated; inspect the span plan before changing the renderer.
- A record gate failure means the public row, fixture, or test was not updated with the behavior; fix the row, not the test name.
- A LibreOffice failure with `invalid-document` indicates a structurally invalid package; run the OPC validator before changing the engine smoke.
