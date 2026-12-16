# Contract: Edit-or-Refuse Outcome

**Feature**: 003-rich-text-formula-preserve

**Consumers**: `OfficeExchange.write`, `OfficeDocumentRemote.save`, `document_edit` through the Remote, the Web office editor's Save action.

## Outcome matrix

Every residual construct class has one rule. An edit elsewhere is accepted with byte fidelity; an edit that couples to the construct is refused with the construct named.

| Class | Accepted when | Refused when | Named construct |
| --- | --- | --- | --- |
| Rich-text shared-string cell | Never for that cell; other cells and sheets | Any edit of the cell, value or style | `rich-text shared string` and the cell reference |
| Rich-text inline-string cell | Never for that cell; other cells and sheets | Any edit of the cell, value or style | `rich inline text` and the cell reference |
| Mixed text and image (`w:drawing`, `w:pict`) | The edit keeps the raw block at its source-relative paragraph offset and its XML unchanged | The edit moves or drops the block, or changes its position relative to the text | `w:drawing` or `w:pict` |
| Mixed text and object (`w:object`) | Same as above | Same as above | `w:object` |
| Mixed text and field (`w:fldChar`, `w:instrText`) | A single `<w:r>` mixing `<w:t>` with a complex-field marker keeps the captured field block at its source-relative paragraph offset and its XML unchanged | The edit changes the field text or result, or moves or drops the block | `w:fldChar` or `w:instrText` |
| Body content control (`w:sdt`) | A sibling edit does not touch the control unit | Any edit of the control unit | `w:sdt` |
| Inline content control (`w:sdt`) | The edit keeps the raw block at its source-relative paragraph offset and its XML unchanged | The edit changes the control text or moves or drops the block | `w:sdt` |
| Field at paragraph level (`w:fldSimple`, or a complex field spanning runs) | The edit keeps the captured field block at its source-relative paragraph offset and its XML unchanged | The edit changes the field text or result, or moves or drops the block | `w:fldSimple`, `w:fldChar`, or `w:instrText` |
| Formula (`m:oMath`, `m:oMathPara`) | The edit is outside the formula's paragraph | Any edit of the formula's paragraph, including surrounding words | `m:oMath` or `m:oMathPara` |

A paragraph containing more than one coupled construct follows the strictest applicable row and names every construct. `mixed-text-and-field` covers only the single-run case where `<w:t>` and the field marker share one `<w:r>`; a paragraph-level `w:fldSimple` or a complex field spanning several runs is the `field` class, so each stored construct maps to exactly one class.

## Preconditions

1. The source bytes are the exact sequence the caller stat-verified at `expectedVersion`.
2. The snapshot carries `data.officeExchange.source`; otherwise the legacy regeneration path applies and does not claim this contract.
3. The format matches the snapshot kind and is `docx`, `docm`, `xlsx`, or `xlsm`.
4. Every edited unit has an anchor in the source package.
5. A rich-text cell's outcome is determined by its stored representation, not by its visible text.

## Refusal postconditions

When the outcome is `refused-named`:

1. The failure code is `unsupported-feature` at the provider boundary and `office-document/unsupported-feature` at the Remote boundary.
2. The message names every coupled construct in a deterministic, bounded format: one entry per distinct element in source order, carrying its first part and byte offset or cell reference, plus an occurrence count when the element appears more than once. Repeated occurrences of the same element add only a count, so the message is bounded by the closed element vocabulary, never drops a distinct element, and never presents a duplicate-only list. When several constructs intersect one edit, all are named.
3. The source file is byte-identical to the bytes read at `expectedVersion`; its SHA-256 is unchanged.
4. No output bytes are produced, no temporary file is published, and no partial splice is applied.
5. No `document/save` fact is appended and the document content version does not advance.
6. A draft or open-document record is not modified by the refusal.
7. A later edit that does not touch the refused construct can still save.
8. The editor panel keeps its existing localized refusal-class copy; the named construct list remains in the refusal diagnostic and the public record, so no refusal is presented as a successful save.

## Acceptance postconditions

When the outcome is `accepted-with-fidelity`:

1. The output is a well-formed OPC package with every relationship, content type, and part reference resolving.
2. Every local record outside the edited set is byte-identical to the source, including compressed data, CRC, timestamps, extra fields, entry order, and the archive comment.
3. Inside an edited part, every byte outside the reported span operations is identical to the source.
4. Every carried residual construct's XML is present exactly once and byte-identical; a raw block keeps its source-relative paragraph offset.
5. Every untouched formula's `m:oMath` or `m:oMathPara` bytes appear unchanged; no formula is re-encoded, normalized, converted, or regenerated.
6. The save disposition truthfully reports what was carried, spliced, added, and removed.
7. The save fact is appended with the correct actor and content version.

## No-op postcondition

A save that changes no unit returns the source bytes unchanged, including every formula, rich-text entry, raw block, and package entry.

## Errors

| Code | Condition | Source effect |
| --- | --- | --- |
| `unsupported-feature` | An edit couples to a rich-text cell, a raw block, a content control, a field, or a formula paragraph | None |
| `conflict` | Source version or package digest changed since read | None |
| `bound-exceeded` | A configured file, entry, anchor, or cell bound is exceeded | None |
| `conversion-failed` | A malformed sidecar, unlocatable span, unsupported container, or post-splice validation failure | None |

A refusal never writes bytes and never records a save fact.

## Invariants

- A class outcome is decided by the stored construct, not by appearance.
- A rich-text cell's visible plain text does not make it editable.
- A formula paragraph never partially rewrites its paragraph.
- A raw block is emitted once, at its source-relative position; a position mismatch is a refusal, not a guess.
- A complex field's result is part of its raw block and is not a separate editable text run.
- Every named construct's element matches an entry's `elements` list in the `KnownLimitationsRecord`.
- The set of coupled constructs is computed from the source span of the edited units, not from a whole-file construct list.

## Verification

- `packages/document/office-exchange/tests/write-postcondition.spec.ts` asserts, per class: refusal code, every construct name, unchanged source hash, no save fact, and unchanged content version.
- `packages/document/office-exchange/tests/ooxml-preservation.spec.ts` asserts edit-elsewhere survival, formula byte identity, no-op identity, and OPC validity.
- `packages/document/office-exchange/tests/xlsx-splice.spec.ts` and `docx-splice.spec.ts` assert the provider-level refusal and raw-block position behavior.
- `packages/document/office-exchange/tests/ooxml-engine.spec.ts` imports and renders the saved formula and image fixtures through the local LibreOffice kit; this is an import/render smoke, not a no-repair proof.
- A Web keyless snapshot triggers a refusal and asserts that no save occurred.

## Compatibility

- The error codes, `document/save` event, `SESSION_FORMAT_VERSION`, and persisted `DocumentFormat` union are unchanged.
- An older reader sees the same save failure and the same unchanged document.
- An accepted edit outside the residual classes keeps its existing bytes and disposition behavior.
- No new dependency, network path, or cloud service is implied.
