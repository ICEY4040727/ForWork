# Data Model: Rich-Text Residuals and Formula Preservation

**Input**: Feature specification from `/specs/003-rich-text-formula-preserve/spec.md`

**Date**: 2026-11-25

## Overview

The model has three layers. The **document** is the existing session entity with its source package, format, version, and editable snapshot. The **residual construct** is a stored OOXML feature that the editable model cannot faithfully represent: a run-bearing spreadsheet string, an inline object, a field, a content control, or an equation. The **outcome** is the one documented result of an edit attempt against a construct: accepted with fidelity, or refused with every coupled construct named and the source unchanged. The **public record** and the **feasibility validation** are evidence artifacts, not editable capabilities.

### Mapping to the specification entities

| Spec entity | Implementation entities |
| --- | --- |
| Document | `Document`, `OfficeSourceState`, `SourcePackage` (existing) |
| Rich-Text Construct | `ResidualConstruct`, `RichTextCell`, `InlineObject`, `FieldBlock`, `ContentControl` |
| Formula | `Formula`, `FormulaParagraph` |
| Edit Outcome | `EditAttempt`, `EditOutcome`, `Refusal` |
| Known Limitations Record | `KnownLimitationEntry`, `KnownLimitationsRecord` |
| Feasibility Validation | `FeasibilityValidation` |

The existing `OfficeSourceState`, `UnitAnchor`, and `ConstructIntersection` types from `specs/002-in-place-ooxml-save` remain the source identity and splice vocabulary. This feature adds no persisted field.

## ResidualConstruct

One occurrence of a construct that the editable model cannot represent faithfully.

| Field | Type | Meaning |
| --- | --- | --- |
| `classId` | `ResidualClassId` | Closed class from the table below |
| `part` | `string` | OPC part name, e.g. `word/document.xml`, `xl/sharedStrings.xml`, `xl/worksheets/sheet1.xml` |
| `location` | `ConstructLocation` | Paragraph key, table cell path, sheet and cell reference, or source byte offset |
| `representation` | `'shared-string' \| 'inline-string' \| 'raw-run' \| 'raw-element' \| 'math' \| 'content-control' \| 'field'` | Stored form that makes the construct non-editable |
| `element` | `string` | The OOXML element or marker named in a refusal, e.g. `w:drawing`, `w:sdt`, `m:oMath`, `m:oMathPara` |
| `textEditable` | `boolean` | `false` for every construct in this feature |
| `evidence` | `EvidenceRef` | Fixture and test that prove the outcome |

`ResidualClassId` is closed for this feature:

| Class id | Construct | Storage form | Documented outcome |
| --- | --- | --- | --- |
| `rich-text-shared-string-cell` | Spreadsheet cell backed by a run-bearing shared string | `<si>` with `<r>` in `xl/sharedStrings.xml` | Refuse any edit to the cell; carry untouched |
| `rich-text-inline-string-cell` | Spreadsheet cell backed by a run-bearing inline string | `<is>` with `<r>` in the worksheet | Refuse any edit to the cell; carry untouched |
| `mixed-text-and-image` | Document run carrying text with a drawing or picture | `w:drawing` or `w:pict` inside a run | Carry; the run text is not editable; refuse if the edit moves or drops the block |
| `mixed-text-and-object` | Document run carrying text with an embedded object | `w:object` inside a run | Carry; the run text is not editable; refuse if the edit moves or drops the block |
| `mixed-text-and-field` | Document run mixing text with a complex-field marker | `<w:t>` beside `w:fldChar`/`w:instrText` in one `<w:r>` | Carry; the field text and result are not editable; refuse if the edit moves or drops the block |
| `body-content-control` | Body-level structured document tag | whole `w:sdt` element | Refuse an edit of the control unit; carry a sibling edit |
| `inline-content-control` | Structured document tag inside a paragraph | `w:sdt` paragraph child | Carry; the control text is not editable; refuse if the edit moves or drops the block |
| `field` | Field at paragraph level, simple or complex | `w:fldSimple` as a paragraph child, or a complex field spanning runs including its result | Carry; the field text and result are not editable; refuse if the edit moves or drops the block |
| `formula` | Inline or display equation | `m:oMath` or `m:oMathPara` | Carry when untouched; refuse any edit of the formula paragraph |

**Validation**:
- `classId` is one of the nine closed values above.
- `part` exists in the source package.
- `location` resolves to exactly one anchored unit or one worksheet cell.
- `textEditable` is `false`; no entry may claim editable text for a residual class.
- `evidence` names a fixture present in the corpus and a test that asserts the outcome.

`mixed-text-and-field` covers only the single-run case where `<w:t>` shares one `<w:r>` with the field marker. A paragraph-level `w:fldSimple` or a complex field spanning several runs is the `field` class, so each stored construct maps to exactly one class.

## RichTextCell

A spreadsheet cell whose stored string carries runs.

| Field | Type | Meaning |
| --- | --- | --- |
| `sheetId` | `string` | Model sheet id |
| `reference` | `string` | A1 reference, e.g. `A1` |
| `storage` | `'shared' \| 'inline'` | Which source representation backs the cell |
| `sharedStringIndex` | `number \| undefined` | Present for `shared`; the `<si>` index |
| `runs` | `readonly RichTextRun[]` | Concatenated text and run properties as stored |
| `visibleText` | `string` | Concatenation of the runs; may look plain while stored with multiple runs |
| `styleIndex` | `string \| undefined` | The cell's `s` style index |

`RichTextRun`: `text`, `bold`, `italic`, `underline`, `strike`, `fontFamily`, `fontSize`, `color`, `rawProperties` (the stored `rPr` XML when a run property is not mapped).

**Validation**: a cell edit refuses whether it changes the value or only the style; `visibleText` never decides the outcome; a sibling cell in the same sheet or another sheet saves normally.

## InlineObject

A drawing, picture, or embedded object carried as raw XML.

| Field | Type | Meaning |
| --- | --- | --- |
| `element` | `'w:drawing' \| 'w:pict' \| 'w:object'` | Start element name |
| `rawXml` | `string` | Exact source element XML, re-emitted unchanged |
| `part` | `string` | Owning document part |
| `paragraphKey` | `string` | Model paragraph id that holds the block |
| `relativeOffset` | `number` | Stream offset relative to the paragraph content start |
| `mediaParts` | `readonly string[]` | Media entries the block references |
| `relationshipIds` | `readonly string[]` | Relationship ids used by the block |

**Validation**: `rawXml` is re-emitted exactly once; `relativeOffset` must equal the source-relative offset when the paragraph is edited; a mismatch refuses naming `element`. The block adds no stream character.

## FieldBlock

A simple or complex field carried as one raw block.

| Field | Type | Meaning |
| --- | --- | --- |
| `kind` | `'simple' \| 'complex'` | `w:fldSimple` or the `w:fldChar` sequence |
| `rawXml` | `string` | Exact source XML from the field start through its end marker |
| `instruction` | `string` | Field instruction text, e.g. ` PAGE ` |
| `cachedResult` | `string` | Displayed result text; carried, not editable |
| `paragraphKey` | `string` | Model paragraph id that holds the block |
| `relativeOffset` | `number` | Stream offset relative to the paragraph content start |

**Validation**: a complex field's whole block is captured; its result is not a model text run; an edit that changes the block's position or XML refuses naming `w:fldSimple`, `w:fldChar`, or `w:instrText`.

## ContentControl

A structured document tag carried whole.

| Field | Type | Meaning |
| --- | --- | --- |
| `scope` | `'body' \| 'inline'` | Body-level unit or paragraph child |
| `rawXml` | `string` | Exact `w:sdt` element XML |
| `part` | `string` | Owning document part |
| `unitKey` | `string \| undefined` | Anchor key for a body-level control |
| `paragraphKey` | `string \| undefined` | Paragraph id for an inline control |
| `boundText` | `string` | Text inside the control; carried, not editable |

**Validation**: a body-level control is its own anchor unit; editing that unit refuses naming `w:sdt`; an inline control keeps its relative paragraph offset; no path removes or flattens the control.

## Formula

An equation embedded in document text. Workbook cell formulas are not this entity; they retain their existing support and are outside this feature's preservation rules.

| Field | Type | Meaning |
| --- | --- | --- |
| `kind` | `'inline' \| 'display'` | `m:oMath` inside a paragraph, or `m:oMathPara` |
| `part` | `string` | Owning document part |
| `paragraphKey` | `string` | Model paragraph id that contains the formula |
| `element` | `'m:oMath' \| 'm:oMathPara'` | Element named in a refusal |
| `sourceBytes` | `Uint8Array` | Exact source byte span, for evidence comparison |
| `textBefore` | `string` | Text before the formula in the same paragraph; recorded for evidence, with any edit of that paragraph refused |
| `textAfter` | `string` | Text after the formula in the same paragraph; recorded for evidence, with any edit of that paragraph refused |

**Validation**: `sourceBytes` appear unchanged in the output when the edit is outside the paragraph; an edit to the paragraph refuses; `sourceBytes` are never re-encoded, converted, or dropped; a formula inside a content control or field is carried when untouched and named with the other coupled constructs when the enclosing unit is edited.

## EditAttempt

One user or agent save attempt against one or more edited units.

| Field | Type | Meaning |
| --- | --- | --- |
| `documentId` | `string` | Session document identity |
| `format` | `OfficeFormat` | `docx`, `docm`, `xlsx`, or `xlsm` |
| `expectedVersion` | `string` | Version the editor read |
| `editedUnits` | `readonly EditedUnit[]` | Paragraphs or cells whose canonical digest changed |
| `coupledConstructs` | `readonly ResidualConstruct[]` | Constructs intersecting the edited units |
| `sourceDigest` | `string` | SHA-256 of the source bytes at the read version |

`EditedUnit`: `kind` (`paragraph` or `sheetCell`), `part`, `key`, and the changed text or style field.

## EditOutcome

The one documented result of an `EditAttempt`.

| Variant | Fields | Meaning |
| --- | --- | --- |
| `accepted-with-fidelity` | `bytes`, `disposition`, `carriedConstructs` | The edit is written; untouched records and every carried construct are byte-identical |
| `refused-named` | `errorCode`, `refusal` | Nothing is written; every coupled construct is named |

**Validation**:
- An `accepted-with-fidelity` outcome has no coupled construct; every carried construct's bytes equal the source and every formula's `sourceBytes` appear unchanged.
- A `refused-named` outcome has at least one named construct, leaves the source digest unchanged, appends no `document/save`, and does not advance the content version.
- Exactly one outcome applies to one attempt.
- A formatting-only edit to a rich-text cell is an edit and follows the class outcome.

## Refusal

The structured refusal payload.

| Field | Type | Meaning |
| --- | --- | --- |
| `code` | `'unsupported-feature'` | Existing Exchange and Remote code |
| `constructs` | `readonly NamedConstruct[]` | Every coupled construct, not just the first |
| `message` | `string` | Deterministic, user-readable detail; every construct's element, part, and offset or cell reference |
| `sourceUnchanged` | `true` | Postcondition asserted by the caller |

`NamedConstruct`: `classId`, `element`, `part`, `location`, `detail`.

**Validation**: `constructs` is non-empty; each entry's `element` matches the public record; the message contains every `element`; the refusal writes nothing and appends no fact even when several constructs intersect.

## KnownLimitationEntry

One row of the public Known Limitations record.

| Field | Type | Meaning |
| --- | --- | --- |
| `classId` | `ResidualClassId` | Closed class id |
| `construct` | `string` | What the user sees, in plain language |
| `outcome` | `string` | Carried/not editable and the refusal condition |
| `reason` | `string` | Why the editor cannot change it faithfully |
| `alternative` | `string` | What the user can do instead |
| `elements` | `readonly string[]` | Exact refusal tokens for the class: XML element names (`w:drawing`, `w:sdt`, `m:oMath`, ...) or the XLSX prose names (`rich-text shared string`, `rich inline text`); at least one |
| `fixture` | `string` | Corpus fixture that demonstrates the class |
| `test` | `string` | Test name that asserts the outcome |
| `editable` | `false` | No residual class is editable in this increment |

**Validation**:
- Exactly one entry per `ResidualClassId`.
- Every entry's `fixture` exists in `packages/document/office-exchange/tests/fixtures/`.
- Every entry's `test` exists in the referenced spec file.
- Every refusal construct's `element` appears in its class entry's `elements` list.
- No entry claims editable formula input; the formula entry links the feasibility validation as an assessment, not a capability.

## KnownLimitationsRecord

The public record as a whole.

| Field | Type | Meaning |
| --- | --- | --- |
| `schemaVersion` | `1` | Record format version for the gate |
| `generatedFor` | `'003-rich-text-formula-preserve'` | Feature that established the record |
| `entries` | `readonly KnownLimitationEntry[]` | One per closed class |
| `locales` | `readonly ['en', 'zh']` | Published pair |
| `feasibilityRef` | `string` | Reference label for the feature-local feasibility assessment; the developer README links the report, and the public record makes no delivery promise |

**Validation**: `entries` covers the closed class set with no duplicate and no missing class; the bilingual pair matches; the record is reachable from the package README and the user-guide navigation; `verify-office-limitations` passes.

## FeasibilityValidation

The written editable-LaTeX assessment. It is evidence, not a capability.

| Field | Type | Meaning |
| --- | --- | --- |
| `questions` | `readonly FeasibilityQuestion[]` | Fixed question set from FR-015 |
| `buildingBlocks` | `readonly BuildingBlock[]` | Required component and status (`exists`, `must-build`, `unproven`) |
| `risks` | `readonly FidelityRisk[]` | Formula fidelity, round-trip safety, untouched-content preservation |
| `recommendation` | `'feasible' \| 'feasible-under-conditions' \| 'not-feasible'` | Evidence-based conclusion |
| `conditions` | `readonly string[]` | Conditions attached to a positive conclusion |
| `deliveryCommitment` | `false` | No date or capability promise |
| `dependenciesAdopted` | `readonly []` | No dependency is added by this feature |

**Validation**: every question is answered with cited evidence; every building block has a status; every risk is covered; the recommendation follows from the evidence; the report states that no editable-formula capability ships and no dependency is adopted.

## Relationships

```text
Document 1 ── * ResidualConstruct
Document 1 ── * Formula
ResidualConstruct 1 ── 1 EditOutcome (per edit attempt)
EditAttempt 1 ── 0..1 EditOutcome
EditOutcome 0..1 ── 1 Refusal (only for refused-named)
Refusal 1 ── * NamedConstruct
KnownLimitationsRecord 1 ── * KnownLimitationEntry
KnownLimitationEntry 1 ── 1 ResidualConstruct class
KnownLimitationEntry 1 ── 1 EvidenceRef
FeasibilityValidation 1 ── * FeasibilityQuestion
FeasibilityValidation 1 ── * BuildingBlock
FeasibilityValidation 1 ── * FidelityRisk
```

## State transitions

| From | Event | To | Guard |
| --- | --- | --- | --- |
| Document open | read | Anchored | Source package and editable snapshot recorded |
| Anchored | edit outside residual | Anchored (edited) | No coupled construct intersects |
| Anchored | edit coupled to residual | Refused | Construct named; no bytes written; no save fact |
| Anchored | save accepted | Saved | Source version and digest match; every carried construct byte-identical |
| Anchored | save with stale version | Conflict | Existing version guard; no preservation work |
| Saved | read | Anchored | New source digest and anchors |

## Persistence and compatibility

- No new persisted field, event, or `SESSION_FORMAT_VERSION` change. The record and the feasibility report are repository documents, not session state.
- The refusal uses the existing `unsupported-feature` code and the existing save-failure path. An older reader sees the same save failure and the same unchanged document.
- `DocumentFormat` remains `docx`, `docm`, `xlsx`, `xlsm` for editing; `.pptx` remains read-only.
- `KnownLimitationsRecord.schemaVersion` is local to the docs gate, not a session or wire format.
