# Office 交换已知限制

[English](office-limitations.md) | 中文

本页记录本增量中 Office 交换对 `docx`、`docm`、`xlsx` 与 `xlsm` 文档的已知限制。交换层在构造未被触碰时逐字节携带它们，并对任何其影响会触及下面列出的九个已关闭残留类的编辑予以拒绝。拒绝在 provider 边界以错误码 `unsupported-feature` 报出，在文档边界以 `office-document/unsupported-feature` 报出；源文件保持逐字节一致（其 SHA-256 不变），不写出任何输出字节，不追加 save 事实，文档内容版本不前进。之后不触及被拒构造的编辑仍可保存。

下面的每个类都会说明所存储的构造、为何无法提供忠实的编辑，以及你可以改做什么。本增量中没有任何残留类是可编辑的；机器可读记录中的每一条都带有 `editable: false`。可行性报告 `specs/003-rich-text-formula-preserve/feasibility-validation.md` 评估了可编辑的公式输入界面，它是一份评估而非承诺：它不作任何交付声明，本页也不作此类声明。

下面的机器可读块即是文档门禁读取的 `KnownLimitationsRecord`。它为每个类列出一份证据 fixture 和一个 vitest 标题；随后的散文小节以通俗的语言给出细节，包括拒绝消息的格式。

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

值为富文本共享字符串的单元格，其可见文本取自 `xl/sharedStrings.xml` 中的某一条目，而且多个单元格可能引用同一条目。在没有编辑触及该单元格时，该构造被逐字节携带。对单元格值或样式的编辑会被拒绝，并以 `rich-text shared string` 连同单元格引用一起命名该构造；例如 `rich-text shared string in xl/worksheets/sheet1.xml at sheet-1!A1: is a rich-text shared string in xl/sharedStrings.xml`。一次拒绝绝不会改写该单元格的 XML，也绝不改变文件。存储纯文本的单元格（普通共享字符串，或数值或公式单元格）不属于此类。证据：fixture `preserve-rich-text-shared.xlsx` 配合测试 `writeWorkbookFromSource › refuses a rich-text shared string cell whose text changes`。

## rich-text-inline-string-cell

值内联存放在工作表单元格中的单元格，会在其内联字符串内部存储多个带 run 属性的 run。在没有编辑触及该单元格时，该构造被逐字节携带。对单元格值或样式的编辑会被拒绝，并以 `rich inline text` 连同单元格引用一起命名该构造；例如 `rich inline text in xl/worksheets/sheet1.xml at sheet-1!A1: carries rich inline text coupled to the edited value`。一次拒绝绝不会改写内联字符串，也绝不改变文件。证据：fixture `preserve-rich-text-inline.xlsx` 配合测试 `writeWorkbookFromSource › refuses a rich inline-text cell whose text changes`。

## mixed-text-and-image

将文本与内嵌图片混排的段落，会把图片存为 `w:drawing` 元素或旧式 `w:pict` 元素。当编辑发生在别处并把该块保持在其源相对段落偏移且 XML 不变时，两者都会被逐字节携带。会移动或丢弃该块、或改变其相对周围文本位置的编辑会被拒绝，并在 `word/document.xml` 中命名 `w:drawing` 或 `w:pict`。DOCX 拒绝消息使用 `<element> in <part> at bytes <start>-<end>: <detail>` 格式，例如 `w:drawing in word/document.xml at bytes 4300-6400: construct w:drawing is not reproduced by the renderer`。证据：fixture `preserve-mixed-run.docx` 配合测试 `writeDocumentFromSource › re-emits a raw drawing block exactly once inside an edited paragraph`。

## mixed-text-and-object

将文本与嵌入对象混排的 run 会把对象存为 `w:object` 元素。当编辑发生在别处并把该对象保持在其源相对段落偏移且 XML 不变时，对象会被逐字节携带。会移动或丢弃对象的编辑会被拒绝，并在 `word/document.xml` 中命名 `w:object`；例如 `w:object in word/document.xml at bytes 8500-9900: construct w:object is not reproduced by the renderer`。一次拒绝绝不会重新编码对象字节。证据：fixture `preserve-embedded-object.docx` 配合测试 `writeDocumentFromSource › preserves a run-level object exactly once through an edit`。

## mixed-text-and-field

把文本 run 与复杂字段标记混在同一个 run 中时，`w:fldChar` 与 `w:instrText` 会嵌套在该 run 内部。当编辑把捕获的字段块保持在其源相对段落偏移且 XML 不变时，该块被逐字节携带。会改变字段文本或结果、或移动或丢弃该块的编辑会被拒绝，并在 `word/document.xml` 中命名 `w:fldChar` 或 `w:instrText`。在 run 内部定位这些标记时，一律会命名标记元素本身，而绝不会命名 run 或其周围的文本。证据：fixture `preserve-field.docx` 配合测试 `coupled construct classification › finds field markers nested in a run without naming the run or text`。

## body-content-control

块级内容控件包裹段落或表格这样的容器，并把其单元存为 `w:sdt` 元素。不触及该控件单元的兄弟编辑会被接受，且 `w:sdt` 字节保持不变。对控件单元的编辑会被拒绝，并在 `word/document.xml` 中命名 `w:sdt`，例如 `w:sdt in word/document.xml at bytes 2000-3900: content control w:sdt wraps the edited text`。证据：fixture `preserve-content-control.docx` 配合测试 `refuses a content control that wraps the edited text`。

## inline-content-control

行内内容控件包裹它自己的源段落，并存为 `w:sdt` 元素。当编辑把该控件的块保持在其源相对段落偏移且 XML 不变时，控件会被逐字节携带。会改变控件文本或移动或丢弃该块的编辑会被拒绝，并在 `word/document.xml` 中命名 `w:sdt`。证据：fixture `preserve-content-control.docx` 配合测试 `reports a content control as preserved and its wrap as coupled`。

## field

段落级字段存为 `w:fldSimple` 元素，或者存为由 `w:fldChar` 与 `w:instrText` 构成的、横跨多个 run 的复杂字段。字段的显示结果属于其捕获字段块的一部分。当编辑在别处发生并保持其源相对段落偏移和 XML 时，该块会被逐字节携带。会改变字段文本或结果、或移动或丢弃该块的编辑会被拒绝，并在 `word/document.xml` 中命名 `w:fldSimple`、`w:fldChar` 或 `w:instrText`；例如 `w:fldSimple in word/document.xml at bytes 1200-2100: field markup w:fldSimple owns the edited text`。证据：fixture `preserve-field.docx` 配合测试 `refuses a field whose preserved anchor would not survive the edit`。

## formula

Office Math 表达式存为 `m:oMath`（行内公式）或 `m:oMathPara`（显示公式段落），位于 `word/document.xml` 内部。在其段落未被触碰时，公式被逐字节携带；在其余内容被编辑的文档中，未被触碰的公式保持其精确字节；任何公式都不会被重新编码、规范化、转换或重新生成。对承载公式的段落的编辑——包括对该段落周围文字的编辑——都会被拒绝，并命名 `m:oMath` 或 `m:oMathPara`；例如 `m:oMath in word/document.xml at bytes 5600-7400: formula m:oMath overlaps the edited unit`。拒绝绝不会部分改写该段落。证据：fixture `preserve-formula.docx` 配合测试 `refuses an edit to the paragraph that carries inline math`。

上面的公式条目描述的是评估，而非能力。编辑 Office Math 不是本增量的一部分，这里不提供任何可编辑的公式输入界面，可行性报告 `specs/003-rich-text-formula-preserve/feasibility-validation.md` 记录了编辑界面所需的各项条件，而不作任何承诺。文本或 Markdown 消息中的公式与这里记录的残留类是不同界面；本页只记录 Office 交换的限制。