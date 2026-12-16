# Implementation Plan: Rich-Text Residuals and Formula Preservation

**Branch**: `003-rich-text-formula-preserve` (created from the `protective-talk` tip and switched to before feature work; `protective-talk` and its open PR stay untouched) | **Date**: 2026-11-25 | **Spec**: [spec.md](./spec.md)

**Input**: Feature specification from `/specs/003-rich-text-formula-preserve/spec.md`

**Note**: This template is filled in by the `/speckit.plan` command; its definition describes the execution workflow.

## Summary

Make every rich-text residual and formula case in a `.docx`, `.docm`, `.xlsx`, or `.xlsm` file an explicit, evidence-backed outcome: the construct is carried unchanged when an edit does not couple to it, and an edit that couples to it is refused with every blocking construct named before any byte is written. The existing in-place save already copies untouched local records and refuses a coupled construct; this feature makes the residual set closed, closes the remaining safety gaps (a complex field's result is currently editable, a refusal names only the first coupled construct, a delete edit bypasses the coupled check, the construct scan stops at paragraph and run containers instead of finding nested constructs, and a raw block can be re-emitted at a stale paragraph offset), and adds the public Known Limitations record plus the editable-LaTeX feasibility validation.

No editable rich-text or formula capability is added. The feasibility validation is a written evidence deliverable: it inspects the editor platform and the available OMML/LaTeX building blocks, states whether editable LaTeX is feasible under stated conditions, and adopts no dependency.

## Technical Context

**Language/Version**: TypeScript (strict, ESM), Node >= 24.9; Host process for provider and save changes

**Primary Dependencies**: existing `@forwork/office-exchange` with `fast-xml-parser` 5.11.1, `exceljs` 4.4.0, `fflate` 0.8.3, and built-in `node:zlib`; `@univerjs/core` and `@univerjs/docs` 1.4.0; `@deepseek-ai/libreoffice-kit` for the local load smoke. No new dependency, including for the feasibility validation.

**Storage**: Local filesystem through the `Fs` seam; existing version guards and `replaceIfVersion` publication. No new persisted state and no `SESSION_FORMAT_VERSION` change.

**Testing**: Vitest unit and behavior specs; the existing OPC/byte-diff harness and fixture corpus under `packages/document/office-exchange/tests/`; a new record-to-fixture gate; LibreOffice import/render smoke; a keyless Web save-refusal snapshot; per-file 100% coverage on `packages/*/*/src`.

**Target Platform**: Electron desktop on Windows and macOS; implementation validation runs on the current Windows host. The provider and docs changes are platform-neutral.

**Project Type**: pnpm monorepo, desktop application and capability-seam packages.

**Performance Goals**: No new whole-package scan beyond the existing per-save construct scan and per-part span index. A refusal returns before any write. The existing 5 MB / 10,000-cell / 30 s save target and entry, anchor, cell, and byte bounds remain unchanged.

**Constraints**: Offline only; no document bytes leave the device; no new dependency; no editable formula or LaTeX implementation; no `.pptx` editing or legacy write-back; no change to `specs/001-*` or `specs/002-*`; existing accepted saves outside the residual classes must keep saving with byte identity; the constitution remains at 3.2.0.

**Scale/Scope**: `packages/document/office-exchange` provider source and tests, `docs/user/guide/office-limitations.*`, the package README pair, the subsystem page pair, one docs gate, the documentation-site page registry (`website/docs.ts`), the Web refused-save e2e snapshot (`apps/web/tests/document-preview.e2e.ts`), and the feature's feasibility report. No new package and no Client component change.

## Constitution Check

*GATE: Must pass before Phase 0 research. Re-check after Phase 1 design.*

| Principle | Gate | Status |
| --- | --- | --- |
| I. Independent Identity | All changes stay inside `@forwork/office-exchange`, the ForWork docs tree, and this spec directory; no scope, artifact, CLI, or brand change | PASS |
| II. Offline, Local-First Desktop | Provider and docs work reads local files only; the LibreOffice smoke is local and skippable; no network path is added | PASS |
| III. Documents Are First-Class Session Entities | No new model-visible input, event, or session fact. Refusals remain the existing `unsupported-feature` save failure and append no `document/save` | PASS |
| IV. Lossless, Non-Destructive Editing | Governing principle: untouched local records stay byte-identical; a coupled edit refuses before writing; formulas and raw blocks are carried unchanged; field results and positional raw blocks stop being editable instead of being silently rewritten | PASS |
| V. Incremental, Reversible Delivery | Fixtures, tests, docs, and the record gate are additive. The scoped provider safety fixes are small, separately testable, and revertible without data migration | PASS |
| VI. Evidence Over Claims | Governing principle: every residual class gets a fixture and a behavior test; byte identity, refusal naming, no-write, and no-save-fact postconditions are asserted; the feasibility report is evidence, not a capability claim | PASS (planned evidence, not yet executed) |
| VII. License and Dependency Hygiene | No dependency is added. KaTeX remains a documentation-toolchain package and is not adopted into the product by this feature | PASS |
| VIII. Selective Upstream Follow | Fork-local provider modules, fixtures, and docs; no diverged upstream file is rewritten | PASS |
| Technology Constraints | The editable format set, Univer editor core, and OOXML conversion stack are unchanged | PASS |
| Development Workflow | Constitution -> specification -> plan -> tasks -> implementation; tests and docs land with the behavior they describe | PASS |

No constitution amendment is required. No gate fails.

## Project Structure

### Documentation (this feature)

```text
specs/003-rich-text-formula-preserve/
├── spec.md                         # Feature specification
├── plan.md                         # This file
├── research.md                     # Phase 0 decisions R1-R10
├── data-model.md                   # Residual classes, outcomes, refusals, record
├── quickstart.md                   # Runnable validation guide
├── contracts/
│   ├── edit-or-refuse.contract.md
│   └── known-limitations.contract.md
├── checklists/
│   └── requirements.md
└── feasibility-validation.md       # Implementation deliverable, not created by /plan
```

### Source Code (repository root)

```text
packages/document/office-exchange/
├── src/
│   ├── provider/
│   │   ├── docx.ts                 # Whole-field raw capture, raw-block anchor guard, all coupled names
│   │   └── xlsx.ts                 # Keep rich-text refusals; name every coupled cell construct
│   ├── source/
│   │   ├── splice.ts               # Classifier exposes every coupled candidate
│   │   └── apply-splices.ts        # Unchanged byte application
│   ├── detect.ts                   # Preserved and coupled classification, unchanged vocabulary where possible
│   └── types.ts                    # No new persisted type; refusal detail carries the construct list
└── tests/
    ├── fixtures/
    │   ├── generate.mjs            # New deterministic fixtures
    │   └── README.md               # Fixture inventory
    ├── write-postcondition.spec.ts # Refusal naming, byte identity, no save fact
    ├── ooxml-preservation.spec.ts  # Edit-elsewhere survival and no-op identity
    ├── docx-splice.spec.ts         # Raw-block and field coupling
    ├── xlsx-splice.spec.ts         # Rich-text cell refusal
    └── ooxml-engine.spec.ts        # LibreOffice import/render smoke

docs/user/guide/office-limitations.md       # Public Known Limitations record
docs/user/guide/office-limitations.zh.md
docs/user/guide/office-limitations.i18n.yaml
docs/subsystems/office-exchange.md          # Residual and formula semantics
docs/subsystems/office-exchange.zh.md
packages/document/office-exchange/README.md # Developer contract, links the public record
packages/document/office-exchange/README.zh.md
scripts/verify-office-limitations.ts        # Record-to-fixture/test gate
scripts/run-gates.ts                        # Registers the gate in doc-sync
website/docs.ts                             # Publishes the guide page pair (homeAndGuide)
apps/web/tests/document-preview.e2e.ts      # Keyless refused-save snapshot step
specs/003-rich-text-formula-preserve/feasibility-validation.md
```

**Structure Decision**: The work is additive inside the existing `office-exchange` provider and its test corpus. The public record is a user-guide page because the package README is developer-facing; the package README keeps implementation-level limitations and links the public record. The page must be registered in `website/docs.ts` to be published, and the product-visible refusal needs its own step in the existing Web e2e file. No new package, no new persisted type, and no Client component is created.

## Phase 0: Research Output

See [research.md](./research.md). Decisions R1-R10 cover the outcome policy, rich-text cell classes, mixed-run objects and raw-block anchor stability, fields and content controls, formula preservation and refusal, naming every coupled construct, the public record, the feasibility validation, evidence, and compatibility.

Key conclusions:

- The residual set is closed by a single rule: carry when independent, refuse when coupled, never flatten or rewrite. Rich-text cells always refuse on edit; formula paragraphs always refuse on edit; objects, fields, and controls are carried unless the edit moves or drops their source block.
- A raw block is positional. A length-changing edit before it must not re-emit it at the old offset; the writer proves the block keeps its position relative to the surrounding text or refuses naming the element.
- A complex field's result text is not independently editable. The field is captured as one raw block from `begin` to `end`, so its cached result cannot be rewritten without the field.
- A refusal must list every coupled construct, not just the first. The current provider paths return `coupled[0]`; the plan closes that gap.
- Deleting a unit follows the same coupled rule as replacing it. The deleted source span is classified against empty rendered bytes, so deleting a formula paragraph, field, object, or content control refuses naming the construct instead of silently removing it.
- The candidate scan recurses through `w:p` and `w:r` containers. A formula, field, or control nested inside `<w:sdtContent><w:p>`, a `<w:tc>` table cell, or a run is found and named; the container elements themselves are not reported as candidates.
- The feasibility validation uses a fixed question set and adopts no dependency. The product currently has no OMML/LaTeX dependency; KaTeX appears only in the documentation toolchain.

## Phase 1: Design Output

- [data-model.md](./data-model.md): closed residual classes, rich-text construct, formula, edit attempt and outcome, refusal, known-limitation entry and record, feasibility validation; validation rules and relationships.
- [contracts/edit-or-refuse.contract.md](./contracts/edit-or-refuse.contract.md): the outcome matrix, refusal and acceptance postconditions, error behavior, and compatibility.
- [contracts/known-limitations.contract.md](./contracts/known-limitations.contract.md): the public record's entry fields, closed coverage, evidence links, and update rules.
- [quickstart.md](./quickstart.md): fixture regeneration, rich-text refusal, edit-beside survival, formula preservation and refusal, multi-construct naming, record gate, feasibility review, focused checks, and Web refusal snapshot.

## Constitution Check (post-design)

| Principle | Re-check |
| --- | --- |
| I. Independent Identity | PASS — package-local provider, tests, docs; no shipped surface renamed |
| II. Offline | PASS — local files and local smoke only; no network added |
| III. Session entities | PASS — no new event or persisted fact; refusal stays a failed save |
| IV. Lossless | PASS — acceptance and refusal postconditions make byte identity and named refusal contractual; field results and moving raw blocks stop being editable instead of being silently rewritten |
| V. Incremental | PASS — additive evidence and docs first; scoped provider fixes are separately revertible; no migration |
| VI. Evidence | PASS — every class maps to a fixture and test; the record gate rejects a missing or untested claim |
| VII. License | PASS — no dependency added; KaTeX is not adopted |
| VIII. Upstream | PASS — fork-local modules only |
| Technology Constraints | PASS — format set, editor core, and conversion stack unchanged |

No violation is introduced by the design, so **Complexity Tracking** records none.

## Complexity Tracking

| Violation | Why Needed | Simpler Alternative Rejected Because |
| --- | --- | --- |
| None | No constitution gate fails | Not applicable |

## Risks and Mitigations

| Risk | Mitigation |
| --- | --- |
| Capturing a complex field as one raw block removes editing of its cached result | This is the required coupling behavior: the field owns the result. Retarget the corpus edit to a plain sibling paragraph, test the refusal, and state the limitation in the public record |
| The raw-block anchor guard refuses an edit the old writer accepted | The old writer could move the object or split surrounding text when a preceding edit changed length. The guard trades an accidental rewrite for a named refusal; fixtures cover same-length, before-block, and after-block edits |
| A refusal message becomes long when many constructs intersect one edit | Use the fixed format from the edit-or-refuse contract: one entry per distinct element in source order, first part and byte offset or cell reference, plus an occurrence count when the element repeats. The message is bounded by the closed element vocabulary and never drops a distinct element; keep the existing error code and append no new event |
| The public record drifts from tested behavior | `scripts/verify-office-limitations.ts` checks the closed class set, fixture existence, and test reference; `doc-sync` runs it; the record updates in the same change as a behavior change |
| The feasibility validation expands into implementation | Fixed six-question scope, a recommendation without a delivery date, no dependency, and a quickstart review that confirms no formula capability ships |
| LibreOffice repair is mistaken for a no-repair proof | Name the check as an import/render smoke and disclose the desktop Word/Excel residual risk, following `specs/002-in-place-ooxml-save` R15 |
| A rich-text or formula fixture is non-deterministic | Build it in `generate.mjs` with the fixed timestamp and run `--check`; never hand-edit the binary |

## Validation Ladder

1. `node packages/document/office-exchange/tests/fixtures/generate.mjs --check` — fixture determinism and inventory.
2. `pnpm exec vitest run packages/document/office-exchange/tests/xlsx-splice.spec.ts packages/document/office-exchange/tests/docx-splice.spec.ts` — rich-text, field, and raw-block coupling.
3. `pnpm exec vitest run packages/document/office-exchange/tests/write-postcondition.spec.ts` — refusal names every construct, source hash unchanged, no save fact, version not advanced.
4. `pnpm exec vitest run packages/document/office-exchange/tests/ooxml-preservation.spec.ts` — edit-elsewhere survival, formula byte identity, no-op identity, OPC validity.
5. `pnpm exec vitest run packages/document/office-exchange/tests/ooxml-engine.spec.ts` — LibreOffice import/render smoke, including formula and image fixtures.
6. `pnpm exec tsx scripts/verify-office-limitations.ts` — record coverage, fixture existence, test reference, and no editable-formula claim.
7. `pnpm exec vitest run packages/document/office-exchange/tests/ooxml-preservation.spec.ts packages/document/office-exchange/tests/write-postcondition.spec.ts packages/document/office-exchange/tests/xlsx-splice.spec.ts packages/document/office-exchange/tests/docx-splice.spec.ts --coverage --coverage.include='packages/document/office-exchange/src/**/*.ts'` — focused per-file coverage.
8. Author the refused-save step in `apps/web/tests/document-preview.e2e.ts` (coupled edit, localized refusal message, no `document/save`, original file unchanged), then `DSH_SNAPSHOT=refresh pnpm run test:web` and re-run without refresh — Web save-refusal snapshot.
9. `pnpm run doc-sync`, `pnpm run typecheck`, `pnpm run lint`, `pnpm run build:artifacts`, `pnpm run build:check`.
10. `pnpm run test:coverage` once before landing; CI owns the full matrix.

## Out of Scope

- Implementing editable formulas, LaTeX input, formula authoring, replacement, or recalculation. The feasibility validation is the only editable-formula deliverable.
- Making rich-text cell runs, mixed-run object text, field results, or content-control text editable.
- Converting, normalizing, or regenerating formulas in any representation.
- Adding a dependency, cloud service, or network path for formula rendering or conversion.
- Editing `.pptx`, converting legacy binary formats, or writing legacy formats back.
- Repairing files corrupted by another application or promising rendering beyond an independent application.
- Showing a per-construct, localized construct name inside the editor panel itself. The panel keeps its existing class-level localized refusal copy; construct names appear in the refusal diagnostic and the public record. A localized construct-naming banner is a recorded follow-up and would require a Client change outside this feature.
- Changing `specs/001-office-agent-framework` or `specs/002-in-place-ooxml-save`.
