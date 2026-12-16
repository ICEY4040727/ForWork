# Research: Rich-Text Residuals and Formula Preservation

**Input**: Feature specification from `/specs/003-rich-text-formula-preserve/spec.md`

**Date**: 2026-11-25

## R1. Outcome policy: carry when independent, refuse when coupled

**Decision**: Every residual construct class in this feature gets one rule: it is carried byte-for-byte when the edit does not couple to it, and an edit that couples to it is refused with the construct named and with no write. A rich-text cell is always coupled to any edit of that cell; a formula paragraph is always coupled to any edit of that paragraph; an inline object, field, or content control is coupled when the edit would change its text, move its source position, or drop it. No accepted edit may flatten, normalize, or regenerate the construct. A delete is such an edit, not an exemption: the deleted source span is classified against empty rendered bytes, so deleting a formula paragraph, field, object, or content control refuses instead of removing the construct.

**Rationale**: This is the existing in-place rule from `specs/002-in-place-ooxml-save` and the only rule that satisfies FR-001, FR-017, and Principle IV together. It also gives the public record one sentence per class instead of an implementation narrative.

**Alternatives considered**:
- Make the constructs editable — requires new run, field, content-control, and formula mappings; out of scope and not justified by the saved byte identity the product already guarantees.
- Regenerate a normalized version and warn — violates FR-001 and Principle IV.
- Refuse any file containing a residual — violates FR-017 and the existing edit-elsewhere scenarios.

**Evidence**: `packages/document/office-exchange/src/source/splice.ts:457-537` (`classifyIndependentProperties`); `src/provider/docx.ts:34-48` (preserved-opaquely contract), `:1091-1110` (the coupled check that must also classify a delete); `specs/002-in-place-ooxml-save/research.md` R12.

## R2. Rich-text spreadsheet cells: both storage forms refuse on edit

**Decision**: A cell whose value is a shared string carrying runs and a cell whose value is an inline string carrying runs both follow one outcome: any edit to the cell, including a formatting-only edit, refuses as `unsupported-feature` before any write, names the stored rich-text construct and the cell reference, leaves the source byte-identical, and records no save fact. Other cells, sheets, and a later save of an untouched rich-text cell continue to work.

**Rationale**: A shared-string cell stores only an index; changing its text requires touching `xl/sharedStrings.xml`, and an entry may be referenced by other cells. An inline rich string is self-contained, but the writer's changed-string path emits a plain `<is><t>` and would flatten the runs. Both classes therefore have no faithful accepted edit in this increment. The implementation already refuses both at the cell writer: shared strings at `src/provider/xlsx.ts:6307-6312`, inline strings at `:6314-6318`. The feature makes the outcome public and fixture-backed rather than incidental.

**Alternatives considered**:
- Rewrite runs in place — requires a run-level mapper and a second-part splice, and would still risk another cell that shares the entry.
- Append a new shared string and repoint the cell — two part splices plus a root count update, and leaves an unreferenced entry.
- Convert to a plain inline string — silently flattens visible formatting; forbidden by FR-002/SC-002.

**Evidence**: `packages/document/office-exchange/src/provider/xlsx.ts:6307-6318`; `tests/xlsx-splice.spec.ts:1008` (shared), `:2175` (inline); `tests/detect.spec.ts:749`; fixtures currently have no rich-text cells, so the plan adds them.

## R3. Mixed-run inline objects: raw-block carry, positional anchor, named refusal

**Decision**: A run that carries text together with a `w:drawing`, `w:pict`, `w:object`, or field marker is captured byte-for-byte in `body.docxRawBlocks`; its text is not placed in the editable model. A paragraph that contains such a block may be edited only when the block keeps the same position relative to the surrounding text and its XML is re-emitted once. A length-changing edit before the block, a move, or a drop refuses naming the element (`w:drawing`, `w:pict`, `w:object`, `w:fldSimple`, `w:fldChar`, or `w:instrText`). An edit to another paragraph carries the block untouched.

**Rationale**: A raw block is anchored by a stream offset. Re-emitting it at a stale offset can split the surrounding text or place the object in the wrong position, which is a partial rewrite even though the bytes survive. An image in its own run is not a mixed run: the paragraph's text remains editable and the image is carried, subject to the same anchor guard. The public record states this boundary; the class names the unrepresentable run, not every paragraph that contains a drawing. The current writer re-emits a raw block inside an edited paragraph (`src/provider/docx.ts:5396-5419`) and only the same-length fixture edit proves it safe (`tests/docx-splice.spec.ts:385-399`). Corpus edits that change length before a block (`preserve-multi-media.docx`, `preserve-notes.docx`, `preserve-id-collision.docx`, `preserve-header-image.docx`, `preserve-footer-image.docx`) must be retargeted or made same-length. The guard refuses rather than guessing, which is the Principle IV behavior for a coupled construct.

**Alternatives considered**:
- Allow any same-paragraph edit and reposition raw blocks through the edit — requires an offset-mapping capability and new failure modes; not needed for this increment.
- Refuse every paragraph that contains any raw block — adds refusals for bookmarks and other independent raw elements outside this feature's classes, violating FR-017.
- Drop or re-create the object from the model — forbidden; the editable model has no drawing/object representation.

**Evidence**: `src/provider/docx.ts:34-48`, `:748-751` (raw element tags), `:3160-3167` (`appendRawElement`), `:3382-3386` (raw run capture), `:5396-5419` (raw emission); `tests/docx-splice.spec.ts:385-399`; `tests/ooxml-preservation.spec.ts:125-158` (edits).

## R4. Fields and content controls: whole-block carry, coupled-only refusal

**Decision**: `w:fldSimple` remains a whole raw element. A complex field is captured as one raw block from its `w:fldChar` begin through its end marker, including its instruction and cached result, so the result text is not independently editable. A body-level `w:sdt` anchors to its whole element and an inline `w:sdt` is carried as a raw element; neither is flattened or removed. An edit outside the block carries it; an edit that changes its captured text or moves/drops the block refuses naming `w:sdt`, `w:fldSimple`, `w:fldChar`, or `w:instrText`.

**Rationale**: A field's displayed result is owned by the field. The current reader captures the field markers and instruction as raw runs but leaves the result run in the editable model, so a same-length result edit is accepted and can make the cached result inconsistent. Capturing the whole field is the smallest lossless change and matches the verified "field text is not editable" rule. Body-level content controls already anchor whole (`src/provider/docx.ts:3176-3180`, `:4348-4370`), and inline controls are already paragraph raw elements.

**Alternatives considered**:
- Detect a field-owned text range and refuse only that range — more code and more edge cases than capturing the whole field; the result is the same non-editable outcome.
- Leave the result editable — a same-length edit silently creates a stale or misleading field result; violates FR-006.
- Flatten the control or field — forbidden by FR-006/SC-006.

**Evidence**: `src/provider/docx.ts:748-751`, `:3160-3167`, `:3176-3180`, `:4348-4370`; `tests/write-postcondition.spec.ts:308-327` (field anchor refusal); `tests/ooxml-preservation.spec.ts:274-297` (field/content-control survival); `preserve-field.docx` builder at `tests/fixtures/generate.mjs:877-897`.

## R5. Formula preservation and paragraph refusal

**Decision**: `m:oMath` and `m:oMathPara` bytes are never re-encoded. A formula outside the edited span is copied with the part; a formula in an untouched part is copied from its local record. A no-edit save is byte-identical. Editing a paragraph that contains either inline or display math refuses as `unsupported-feature` naming `m:oMath` or `m:oMathPara`; the refusal writes nothing, records no save fact, and leaves the source byte-identical. A formula inside a content control or field is carried when untouched; a coupled edit names every blocking construct.

**Rationale**: The editable document model has no equation node, and the feature explicitly does not deliver editable formulas. The in-place save already preserves formulas outside the edited span, and the generic coupled-construct classifier already refuses a changed paragraph whose rendered form cannot reproduce the math element. The feature adds display-equation and nested-construct evidence and makes the rule public.

**Alternatives considered**:
- Convert a formula to text, an image, or a different representation — forbidden by FR-010/FR-011.
- Re-encode OMML through a new mapping — new capability, new dependency, and a fidelity risk; deferred to the feasibility validation.
- Allow edits to surrounding words in the same paragraph — the verified default is refusal, because any rewrite of the paragraph can disturb the math.

**Evidence**: `tests/write-postcondition.spec.ts:329-353` (inline math refusal); `tests/ooxml-preservation.spec.ts:299-303` (formula survival); `tests/fixtures/generate.mjs:914-929`; `packages/document/office-exchange/README.md:176`; `specs/002-in-place-ooxml-save/research.md` R1-R2.

## R6. A refusal names every coupled construct

**Decision**: When several coupled constructs intersect one edited unit, the refusal detail lists each construct with its element name, part, and byte offset or cell reference. The provider returns all candidates from the classification, not only the first. The candidate scan recurses through `w:p` and `w:r` containers so a formula, field, or control nested inside `<w:sdtContent>`, a `<w:tc>` table cell, or a run is found and named; the container elements themselves stay content and are not candidates. The wire error code stays `office-document/unsupported-feature`; no new error code, event, or persisted field is introduced.

**Rationale**: FR-007 and the spec's edge case require every coupled construct to be named. The current provider paths use `classification.coupled[0]` (`src/provider/docx.ts:1102`, `src/provider/xlsx.ts:6260`), so a content control containing a formula and a field names only the first. Joining the existing candidate records is a local change and keeps the error vocabulary stable.

**Alternatives considered**:
- Return one error per construct — the Remote and tool layers expose one failure per save; multiple errors would require a wire change.
- Add a `multiple` construct kind — the element names are the useful information; a new kind would not name them.
- Leave the first-only behavior — directly violates FR-007.

**Evidence**: `src/provider/docx.ts:1091-1110`; `src/provider/xlsx.ts:6258-6272`; `src/source/splice.ts:118-123`, `:457-537`, `:1162-1173` (container cutoff that needs recursion); `src/types.ts:80-98`.

## R7. Public Known Limitations record: one user-facing page, evidence-linked

**Decision**: Add `docs/user/guide/office-limitations.md` as the public record, with a Chinese pair and pairing record. Each entry has a closed class id, the construct, the documented outcome, the reason, an alternative the user can follow, and evidence (`fixture`, `test`). The package README keeps developer-level limitations and links the public page. A new `scripts/verify-office-limitations.ts` gate, registered in `scripts/run-gates.ts`, checks that the record contains exactly the closed class set, every referenced fixture exists, every referenced test exists, and the formula section makes no editable claim.

**Rationale**: FR-013 asks for a record users and support can reach; the package README is developer-facing and currently splits the facts across several sections. A user-guide page is published by the documentation website, pairs bilingually, and can be gate-checked. One page prevents the "missing tested residual" and "untested claim" failures in FR-014/SC-007.

**Alternatives considered**:
- Keep the package README only — not a user-facing home, and its limitations are mixed with implementation constraints.
- Generate the page from source — no generator exists, and a source constant would add a public surface for a documentation fact.
- In-app help — a new UI capability outside this increment.

**Evidence**: `docs/user/guide/schedule.md` (existing guide pattern), `docs/user/guide/schedule.i18n.yaml`, `scripts/run-gates.ts:895` (doc gate registration), `packages/document/office-exchange/README.md:165-184`.

## R8. Editable-LaTeX feasibility validation: fixed questions, no dependency, no capability

**Decision**: Deliver `specs/003-rich-text-formula-preserve/feasibility-validation.md` as a written report that answers a fixed question set: (1) does the installed Univer Docs platform expose an equation node or equation plugin, or only text and drawing nodes; (2) which OMML-to-LaTeX and LaTeX-to-OMML paths exist, their licenses and maintenance, and whether any is installed; (3) can an equation render and be edited without re-encoding untouched formulas; (4) which fidelity and round-trip risks affect matrices, delimiters, fonts, spacing, and Office-specific math; (5) which building blocks exist, must be built, or are unproven; (6) does the evidence support feasible, feasible-under-conditions, or not feasible, and under which conditions. The report states that no editable-formula capability is delivered, promises no date, and adopts no dependency.

**Rationale**: FR-015 asks for evidence, not a prototype. The workspace has no OMML or LaTeX product dependency; `katex` appears only in the documentation toolchain (`pnpm-lock.yaml`), so a rendering choice would be a separate dependency decision under Principle VII. Installed package types and the lockfile are local evidence; any upstream reference is a one-time research input, not a runtime dependency or a network path in the product.

**Alternatives considered**:
- Build a prototype equation editor — out of scope, would adopt dependencies, and would not answer the preservation question.
- Skip the validation — fails FR-015/SC-008.
- Promise a delivery date — forbidden by the spec's assumption and the user's instruction.

**Evidence**: `pnpm-lock.yaml` (`katex` entries, no OMML/LaTeX product dependency); `packages/document/office-exchange/package.json`; `@univerjs/docs` 1.4.0; `spec.md` FR-015 and US6.

## R9. Evidence: fixture corpus, behavior tests, and the validation ladder

**Decision**: Add deterministic fixtures `preserve-rich-text-shared.xlsx`, `preserve-rich-text-inline.xlsx`, `preserve-rich-text-inline.xlsm`, `preserve-formula-display.docx`, `preserve-formula-control.docx`, `preserve-mixed-run.docx`, and `preserve-formula-macro.docm` (equations, a VBA project, and a mixed paragraph). Add or retarget behavior tests so every class has a refusal or carry case, a source-hash check, a no-save-fact check, a byte-identity check, and an OPC-validity check. Add a Web save-refusal snapshot. Use LibreOffice import/render as the independent-application evidence and disclose that desktop Word/Excel no-repair is not claimed.

**Rationale**: Principle VI and the spec's success criteria require observable evidence per class. The existing corpus has 35 fixtures but no rich-text XLSX fixture, no display formula, no mixed-run fixture, and no nested formula-in-content-control case; the seven additions bring the deterministic count to 42. Retargeting length-changing edits in existing mixed fixtures is necessary for the raw-block anchor guard and is itself evidence that the guard is active.

**Alternatives considered**:
- Reuse the synthetic in-memory packages from `xlsx-splice.spec.ts` — they prove the writer branch but not the end-user save path or the public record.
- Rely on LibreOffice for no-repair — its API returns no repair diagnostics; the claim would be unsupported.
- Skip the Web snapshot — the product-visible refusal changes, and repository policy requires a keyless snapshot for product-visible behavior.

**Evidence**: `packages/document/office-exchange/tests/fixtures/README.md`; `tests/ooxml-preservation.spec.ts:125-158`; `tests/write-postcondition.spec.ts`; `tests/ooxml-engine.spec.ts`; `snapshots/web/document-preview/document.expected.md`.

## R10. Compatibility and scope boundaries

**Decision**: Keep `SESSION_FORMAT_VERSION` at 4. Do not add a session event, a persisted construct list, a new Remote error code, a new Config field, or a new package. Refusals continue to use the provider's `unsupported-feature` code and the Remote's `office-document/unsupported-feature` code. `.docx`, `.docm`, `.xlsx`, and `.xlsm` remain the editable set; `.pptx` remains read-only; legacy write-back remains out of scope. An accepted edit outside the residual classes keeps its current bytes and disposition behavior.

**Rationale**: The feature adds guarantees, documentation, and small safety corrections; none requires a durable format change. Keeping the error vocabulary and event set stable preserves older readers and avoids a persistence acknowledgement.

**Alternatives considered**:
- Persist a residual-class list in the snapshot — duplicates a source fact, increases every read/write payload, and needs a persistence decision.
- Add a new error code for mixed content — clients and tools already branch on `unsupported-feature`; a new code would require a compatibility round.
- Widen formats or add editable formula state — explicitly out of scope.

**Evidence**: `specs/002-in-place-ooxml-save/contracts/document-save-disposition.contract.md`; `specs/002-in-place-ooxml-save/research.md` R13; `packages/document/office-exchange/src/types.ts:292-308`; `docs/persistence-changes/README.md`.
