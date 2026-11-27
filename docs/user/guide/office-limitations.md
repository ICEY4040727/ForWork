# Office exchange known limitations

English | [中文](office-limitations.zh.md)

This page records the known limitations of Office exchange for `docx`, `docm`, `xlsx`, and `xlsm` documents in this increment. The exchange layer carries every supported construct byte-for-byte while it is untouched, and refuses an edit whose effect would reach one of the nine closed residual classes listed below. A refusal is reported with the error code `unsupported-feature` at the provider boundary and `office-document/unsupported-feature` at the document boundary; the source file stays byte-identical (its SHA-256 is unchanged), no output bytes are written, no save fact is appended, and the document content version does not advance. A later edit that does not touch the refused construct can still save.

Each class below names the stored construct, the reason a faithful edit is not available, and what you can do instead. None of the residual classes is editable in this increment; every entry in the machine-readable record carries `editable: false`. The feasibility report `specs/003-rich-text-formula-preserve/feasibility-validation.md` assesses an editable formula surface and is an assessment, not a commitment: it makes no delivery claim, and this page carries no such claim either.

The machine-readable block below is the `KnownLimitationsRecord` read by the documentation gates. It lists one evidence fixture and one vitest title per class; the prose sections that follow give the plain-language detail, including the refusal message format.

```json
{
  "schemaVersion": 1,
  "generatedFor": "003-rich-text-formula-preserve",
  "locales": [
    "en",
    "zh"
  ],
  "feasibilityRef": "specs/003-rich-text-formula-preserve/feasibility-validation.md",
  "entries": [
    {
      "classId": "rich-text-shared-string-cell",
      "construct": "a cell whose visible text is one rich shared string entry (multiple runs with run properties) in xl/sharedStrings.xml",
      "outcome": "carried byte-for-byte while the cell is untouched; an edit of the cell's value or style is refused and names rich-text shared string together with the cell reference",
      "reason": "several cells can reference the same shared string entry, so rewriting this cell's text would rewrite shared data other cells depend on",
      "alternative": "edit another cell or sheet, or change the stored representation so the cell stops referencing a rich shared string",
      "elements": [
        "rich-text shared string"
      ],
      "fixture": "preserve-rich-text-shared.xlsx",
      "test": "packages/document/office-exchange/tests/xlsx-splice.spec.ts › writeWorkbookFromSource › refuses a rich-text shared string cell whose text changes",
      "editable": false
    },
    {
      "classId": "rich-text-inline-string-cell",
      "construct": "a cell whose value is held inline in the worksheet and carries rich formatting (multiple runs with run properties inside an inline string)",
      "outcome": "carried byte-for-byte while the cell is untouched; an edit of the cell's value or style is refused and names rich inline text together with the cell reference",
      "reason": "the inline string is part of the sheet's XML and its rich content lives inside the cell, so a value or style rewrite cannot be spliced faithfully",
      "alternative": "edit another cell or sheet, or change the stored representation so the cell stores plain text",
      "elements": [
        "rich inline text"
      ],
      "fixture": "preserve-rich-text-inline.xlsx",
      "test": "packages/document/office-exchange/tests/xlsx-splice.spec.ts › writeWorkbookFromSource › refuses a rich inline-text cell whose text changes",
      "editable": false
    },
    {
      "classId": "mixed-text-and-image",
      "construct": "a paragraph that mixes text with an inline picture stored as w:drawing or as the legacy w:pict element",
      "outcome": "the raw drawing block is carried byte-for-byte while an edit keeps it at its source-relative paragraph offset with its XML unchanged; an edit that moves or drops the block, or changes its position relative to the text, is refused and names w:drawing or w:pict",
      "reason": "the writer emits paragraph units from the document model and does not reproduce picture markup, so a displaced or missing block would silently change the document",
      "alternative": "edit the surrounding text without moving the block's paragraph offset, or handle the picture in an editor that supports it",
      "elements": [
        "w:drawing",
        "w:pict"
      ],
      "fixture": "preserve-mixed-run.docx",
      "test": "packages/document/office-exchange/tests/docx-splice.spec.ts › writeDocumentFromSource › re-emits a raw drawing block exactly once inside an edited paragraph",
      "editable": false
    },
    {
      "classId": "mixed-text-and-object",
      "construct": "a run that mixes text with an embedded object stored as w:object",
      "outcome": "the embedded object is carried byte-for-byte while an edit keeps it at its source-relative paragraph offset with its XML unchanged; an edit that moves or drops the object is refused and names w:object",
      "reason": "the writer does not reproduce object markup, so an object cannot be re-encoded into an edited unit without losing fidelity",
      "alternative": "edit the surrounding text outside the object's block, or handle the object in an editor that supports it",
      "elements": [
        "w:object"
      ],
      "fixture": "preserve-embedded-object.docx",
      "test": "packages/document/office-exchange/tests/docx-splice.spec.ts › writeDocumentFromSource › preserves a run-level object exactly once through an edit",
      "editable": false
    },
    {
      "classId": "mixed-text-and-field",
      "construct": "a single run that mixes text with a complex-field marker stored as w:fldChar and w:instrText",
      "outcome": "the captured field block is carried byte-for-byte while an edit keeps it at its source-relative paragraph offset with its XML unchanged; an edit that changes the field text or result, or moves or drops the block, is refused and names w:fldChar or w:instrText",
      "reason": "a field's result is part of its raw block and not a separate editable text run, so changing the visible number or text would desynchronize the field",
      "alternative": "edit the paragraph without touching the field block, or update the field in Word where its result is refreshed",
      "elements": [
        "w:fldChar",
        "w:instrText"
      ],
      "fixture": "preserve-field.docx",
      "test": "packages/document/office-exchange/tests/detect.spec.ts › coupled construct classification › finds field markers nested in a run without naming the run or text",
      "editable": false
    },
    {
      "classId": "body-content-control",
      "construct": "a block-level content control that wraps a container such as a paragraph or table and is stored as w:sdt",
      "outcome": "a sibling edit that does not touch the control unit is accepted and carries the w:sdt bytes unchanged; an edit of the control unit is refused and names w:sdt",
      "reason": "the writer does not model the content control, so editing inside its unit cannot be rendered faithfully",
      "alternative": "edit outside the control unit, or change the control's content in Word",
      "elements": [
        "w:sdt"
      ],
      "fixture": "preserve-content-control.docx",
      "test": "packages/document/office-exchange/tests/write-postcondition.spec.ts › refuses a content control that wraps the edited text",
      "editable": false
    },
    {
      "classId": "inline-content-control",
      "construct": "an in-line content control wrapped as w:sdt with its own source paragraph",
      "outcome": "the control is carried byte-for-byte while an edit keeps its block at its source-relative paragraph offset with its XML unchanged; an edit that changes the control text or moves or drops the block is refused and names w:sdt",
      "reason": "the writer treats the control unit as opaque, so text inside it cannot be spliced faithfully",
      "alternative": "edit the paragraph without touching the control, or change the control's text in Word",
      "elements": [
        "w:sdt"
      ],
      "fixture": "preserve-content-control.docx",
      "test": "packages/document/office-exchange/tests/detect.spec.ts › reports a content control as preserved and its wrap as coupled",
      "editable": false
    },
    {
      "classId": "field",
      "construct": "a paragraph-level field stored as w:fldSimple, or a complex field built from w:fldChar and w:instrText across several runs",
      "outcome": "the captured field block is carried byte-for-byte while an edit keeps it at its source-relative paragraph offset with its XML unchanged; an edit that changes the field text or result, or moves or drops the block, is refused and names w:fldSimple, w:fldChar, or w:instrText",
      "reason": "a field's displayed result belongs to the field structure, so editing it as plain text would separate the result from its field",
      "alternative": "edit the paragraph without touching the field, or update the field in Word so the result is refreshed there",
      "elements": [
        "w:fldSimple",
        "w:fldChar",
        "w:instrText"
      ],
      "fixture": "preserve-field.docx",
      "test": "packages/document/office-exchange/tests/write-postcondition.spec.ts › refuses a field whose preserved anchor would not survive the edit",
      "editable": false
    },
    {
      "classId": "formula",
      "construct": "an Office Math expression stored as m:oMath (inline math) or m:oMathPara (display math) inside a paragraph of word/document.xml",
      "outcome": "carried byte-for-byte while its paragraph is untouched; an edit of the paragraph that carries the math is refused and names m:oMath or m:oMathPara, including an edit to surrounding words in that paragraph",
      "reason": "the writer splices at paragraph granularity and does not reproduce OMML, so an edit reaching the formula's paragraph cannot keep the math faithful and is refused instead of guessed",
      "alternative": "edit a different paragraph; an editable formula surface is not part of this increment and its feasibility is assessed, not promised, in the feasibility validation",
      "elements": [
        "m:oMath",
        "m:oMathPara"
      ],
      "fixture": "preserve-formula.docx",
      "test": "packages/document/office-exchange/tests/write-postcondition.spec.ts › refuses an edit to the paragraph that carries inline math",
      "editable": false
    }
  ]
}
```

## rich-text-shared-string-cell

A cell whose value is a rich-text shared string draws its visible text from one entry in `xl/sharedStrings.xml`, and several cells can reference the same entry. The construct is carried byte-for-byte while no edit touches the cell. An edit of the cell's value or style is refused with the construct named as `rich-text shared string` together with the cell reference; for example `rich-text shared string in xl/worksheets/sheet1.xml at sheet-1!A1: is a rich-text shared string in xl/sharedStrings.xml`. A refusal never rewrites the cell's XML and never changes the file. A cell that stores plain text (an ordinary shared string, or a numeric or formula cell) is outside this class. Evidence: fixture `preserve-rich-text-shared.xlsx` with the test `writeWorkbookFromSource › refuses a rich-text shared string cell whose text changes`.

## rich-text-inline-string-cell

A cell whose value is held inline in the worksheet stores several runs with run properties inside its inline string. The construct is carried byte-for-byte while no edit touches the cell. An edit of the cell's value or style is refused with the construct named as `rich inline text` together with the cell reference; for example `rich inline text in xl/worksheets/sheet1.xml at sheet-1!A1: carries rich inline text coupled to the edited value`. A refusal never rewrites the inline string and never changes the file. Evidence: fixture `preserve-rich-text-inline.xlsx` with the test `writeWorkbookFromSource › refuses a rich inline-text cell whose text changes`.

## mixed-text-and-image

A paragraph that mixes text with an inline picture stores the picture either as a `w:drawing` element or as the legacy `w:pict` element. Both are carried byte-for-byte while an edit elsewhere keeps the block at its source-relative paragraph offset with its XML unchanged. An edit that moves or drops the block, or changes its position relative to the surrounding text, is refused and names `w:drawing` or `w:pict` in `word/document.xml`. The DOCX refusal message uses the format `<element> in <part> at bytes <start>-<end>: <detail>`, for example `w:drawing in word/document.xml at bytes 4300-6400: construct w:drawing is not reproduced by the renderer`. Evidence: fixture `preserve-mixed-run.docx` with the test `writeDocumentFromSource › re-emits a raw drawing block exactly once inside an edited paragraph`.

## mixed-text-and-object

A run that mixes text with an embedded object stores the object as a `w:object` element. The object is carried byte-for-byte while an edit elsewhere keeps it at its source-relative paragraph offset with its XML unchanged. An edit that moves or drops the object is refused and names `w:object` in `word/document.xml`; for example `w:object in word/document.xml at bytes 8500-9900: construct w:object is not reproduced by the renderer`. A refusal never re-encodes the object bytes. Evidence: fixture `preserve-embedded-object.docx` with the test `writeDocumentFromSource › preserves a run-level object exactly once through an edit`.

## mixed-text-and-field

A single run that mixes a text run with a complex-field marker stores `w:fldChar` and `w:instrText` nested inside the run. The captured field block is carried byte-for-byte while an edit keeps it at its source-relative paragraph offset with its XML unchanged. An edit that changes the field text or result, or moves or drops the block, is refused and names `w:fldChar` or `w:instrText` in `word/document.xml`. Locating the markers inside a run always names the marker elements themselves and never the run or the surrounding text. Evidence: fixture `preserve-field.docx` with the test `coupled construct classification › finds field markers nested in a run without naming the run or text`.

## body-content-control

A block-level content control wraps a container such as a paragraph or a table and stores its unit as a `w:sdt` element. A sibling edit that does not touch the control unit is accepted and carries the `w:sdt` bytes unchanged. An edit of the control unit is refused and names `w:sdt` in `word/document.xml`, for example `w:sdt in word/document.xml at bytes 2000-3900: content control w:sdt wraps the edited text`. Evidence: fixture `preserve-content-control.docx` with the test `refuses a content control that wraps the edited text`.

## inline-content-control

An in-line content control wraps its own source paragraph and is stored as a `w:sdt` element. The control is carried byte-for-byte while an edit keeps its block at its source-relative paragraph offset with its XML unchanged. An edit that changes the control text or moves or drops the block is refused and names `w:sdt` in `word/document.xml`. Evidence: fixture `preserve-content-control.docx` with the test `reports a content control as preserved and its wrap as coupled`.

## field

A paragraph-level field is stored as a `w:fldSimple` element, or as a complex field built from `w:fldChar` and `w:instrText` spanning several runs. A field's displayed result is part of its captured field block. The block is carried byte-for-byte while an edit elsewhere preserves its source-relative paragraph offset and its XML. An edit that changes the field text or result, or moves or drops the block, is refused and names `w:fldSimple`, `w:fldChar`, or `w:instrText` in `word/document.xml`; for example `w:fldSimple in word/document.xml at bytes 1200-2100: field markup w:fldSimple owns the edited text`. Evidence: fixture `preserve-field.docx` with the test `refuses a field whose preserved anchor would not survive the edit`.

## formula

An Office Math expression is stored as `m:oMath` (inline math) or `m:oMathPara` (a display-math paragraph) inside `word/document.xml`. The math is carried byte-for-byte while its paragraph is untouched, and an untouched formula in an otherwise edited document keeps its exact bytes; no formula is re-encoded, normalized, converted, or regenerated. An edit of the paragraph that carries the math — including an edit to surrounding words in that paragraph — is refused and names `m:oMath` or `m:oMathPara`; for example `m:oMath in word/document.xml at bytes 5600-7400: formula m:oMath overlaps the edited unit`. The refusal never partially rewrites the paragraph. Evidence: fixture `preserve-formula.docx` with the test `refuses an edit to the paragraph that carries inline math`.

The formula entry above describes an assessment, not a capability. Editing Office Math is not part of this increment, no editable-formula surface is shipped here, and the feasibility report `specs/003-rich-text-formula-preserve/feasibility-validation.md` records what an edit surface would require without making a commitment. Formulas inside a text or Markdown message are a different surface from the residual class documented here; this page only records the Office-exchange limitation.