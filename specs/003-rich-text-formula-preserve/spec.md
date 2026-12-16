# Feature Specification: Rich-Text Residuals and Formula Preservation

**Feature Branch**: `003-rich-text-formula-preserve` (created from the `protective-talk` tip and switched to before any feature work, so `specs/003-*` is never committed onto `protective-talk` or swept into its open PR)

**Created**: 2026-11-24

**Status**: Draft

**Input**: User description: "补齐 Office 文档的富文本残留并采用公式保留优先：(1) 让 XLSX 富文本单元格、DOCX 内联内容控件、文字与图片混排的段落获得明确、可预期的编辑行为——要么可编辑且保真，要么在编辑时清晰拒绝并说明原因，并把已知残留写进公开限制；(2) 对含公式的文档采用保留优先——文档整体可编辑、公式在未触碰处逐字节保留不被破坏，编辑含公式的段落时行为明确（保留或拒绝），可编辑 LaTeX 仅进行技术可行性验证，不纳入本期交付。"

## User Scenarios & Testing *(mandatory)*

### User Story 1 - Formulas survive every edit made elsewhere (Priority: P1)

A user opens a `.docx` or `.docm` that contains equations, changes ordinary text in another paragraph, another table cell, or another section, and saves. Every equation in the document remains exactly as it was: same content, same layout, same stored representation. The edit succeeds, the file opens normally, and the equations render as before.

**Why this priority**: Preserve-first formula behavior is the core of this feature. The product must guarantee that an edit elsewhere can never touch a formula, and that guarantee must be explicit, tested, and visible to users rather than incidental.

**Independent Test**: Open fixtures that contain inline and display equations, edit text in a different paragraph and in a different section, save, and compare every formula and its surrounding content with the source; then open the saved file in an independent document application and confirm the equations render.

**Acceptance Scenarios**:

1. **Given** a `.docx` with an inline equation and a display equation, **When** the user edits an unrelated paragraph and saves, **Then** both equations are identical to the source and render correctly when reopened.
2. **Given** a `.docm` with equations and macros, **When** the user edits unrelated text and saves, **Then** the equations and macro content are identical to the source and the file stays macro-enabled.
3. **Given** a document with several equations, **When** the user edits one equation-free section and saves, **Then** every equation in every untouched section is identical to the source.
4. **Given** any document containing equations, **When** the user saves without making an edit, **Then** the saved file is identical to the source, including every equation.

---

### User Story 2 - A formatted cell either keeps its formatting or explains why it cannot (Priority: P1)

A user edits a cell whose value is stored as rich text, with several differently formatted runs inside one cell. The product either saves the edit with every part of the cell's formatting preserved, or refuses the edit before anything is written, naming rich-text cell content as the reason. Other cells and sheets remain editable either way, and the original formatting is never silently flattened.

**Why this priority**: Rich-text cells are the last common spreadsheet case where an edit can silently destroy formatting the user cannot see. A refusal that explains itself is acceptable; invisible loss is not.

**Independent Test**: Use fixtures containing a cell backed by a shared-string entry with multiple runs and a cell backed by an inline string with multiple runs. Attempt an edit in each and verify the documented outcome: either the save succeeds with all run formatting preserved, or the edit is refused with the rich-text cell named and the source unchanged.

**Acceptance Scenarios**:

1. **Given** an `.xlsx` cell whose value is a shared string with multiple formatting runs, **When** the user edits the cell and saves, **Then** the edit either succeeds with every run's formatting preserved or is refused with rich-text cell content named and the source unchanged.
2. **Given** an `.xlsm` cell whose value is an inline string with multiple formatting runs, **When** the user edits the cell and saves, **Then** the same documented outcome applies and the file stays macro-enabled.
3. **Given** a rich-text cell, **When** the user applies only a formatting change to it, **Then** the documented outcome applies and the original run formatting is never silently flattened.
4. **Given** a refusal on one rich-text cell, **When** the user edits a different cell or sheet, **Then** that edit can still be saved and the save control remains available for content that does not touch the refused cell.
5. **Given** a cell that looks like plain text but is stored with multiple runs, **When** the user edits it, **Then** the outcome follows the stored construct rather than the cell's appearance.

---

### User Story 3 - Text next to an image, object, or field survives the edit (Priority: P1)

A user opens a document whose paragraph mixes text with an inline image, an embedded object, or a field. When the user edits other text, that mixed paragraph and its embedded content are preserved exactly. The embedded content itself is never editable. A text edit in that same paragraph is accepted only when the embedded block keeps its source-relative position and its stored XML; an edit that would move, drop, or rewrite the block is refused with a clear mixed-content reason instead of dropping or converting the image, object, or field.

**Why this priority**: Users must be able to edit around rich inline content safely. Losing an image or field because an unrelated edit triggered a rewrite is a visible data-loss defect.

**Independent Test**: Use fixtures with text-plus-image, text-plus-object, and text-plus-field paragraphs. Edit another paragraph and verify the mixed paragraph is unchanged; then attempt an edit that moves or drops the embedded block and verify the documented refusal and unchanged source.

**Acceptance Scenarios**:

1. **Given** a paragraph containing text and an inline image, **When** the user edits a different paragraph and saves, **Then** the mixed paragraph and image are identical to the source and the image renders.
2. **Given** a paragraph containing text and an embedded object or a field, **When** the user edits a different paragraph and saves, **Then** the object or field is identical to the source and remains usable.
3. **Given** a mixed paragraph, **When** the user attempts an edit that changes the block's position — a different-length edit before it, a move, or a deletion — **Then** the edit is refused before any write, the mixed content is named, and the source is unchanged.
4. **Given** a mixed paragraph, **When** the user edits text after the embedded block, or replaces text before it at the same length, **Then** the edit is saved and the block keeps its source-relative position with its XML unchanged.
5. **Given** a `.docm` with a mixed paragraph, **When** the user edits elsewhere and saves, **Then** the mixed paragraph and the macro content survive and the file stays macro-enabled.

---

### User Story 4 - Editing a formula's paragraph refuses instead of corrupting it (Priority: P1)

A user places the cursor in a paragraph that contains an equation, changes surrounding words, and tries to save. The product refuses before writing anything, names the formula in the refusal diagnostic, and leaves the source unchanged. The editor panel keeps its existing localized refusal-class message, and the public Known Limitations record explains that formulas are preserved but not editable in this release. The product never partially rewrites the paragraph or strips the equation.

**Why this priority**: While editable formula input is not delivered, an explicit refusal is the only lossless alternative. Silent corruption of an equation is worse than a blocked edit.

**Independent Test**: Use fixtures with inline and display equations. Attempt an edit inside each formula's paragraph, verify the refusal names the formula, verify the source digest is unchanged, and verify the equation remains intact and renderable on reopen.

**Acceptance Scenarios**:

1. **Given** a paragraph with an inline equation, **When** the user edits any text in that paragraph and saves, **Then** the save is refused, the formula is named, and the source is unchanged.
2. **Given** a paragraph that is itself a display equation, **When** the user attempts to edit it, **Then** the save is refused, the display formula is named, and no partial rewrite occurs.
3. **Given** a refused formula paragraph, **When** the user edits a different equation-free paragraph, **Then** that separate edit can still be saved.
4. **Given** a refused formula edit, **When** the document is reopened, **Then** the equation is intact and renders as before.

---

### User Story 5 - Known limitations are public and match actual behavior (Priority: P2)

A user or support engineer can find every known rich-text residual and formula limitation in one public record: which construct is affected, what happens when it is edited, why, and what the user can do instead. Every refusal names the same construct the record lists, and the record contains neither an untested claim nor a missing tested residual.

**Why this priority**: A defined behavior is only useful if it is discoverable. A public limitations record turns refusals into predictable product behavior and removes support guesswork.

**Independent Test**: Compare the public record against the documented residual fixtures and the refusal messages. Confirm that every record entry maps to a tested behavior and every tested residual appears in the record.

**Acceptance Scenarios**:

1. **Given** the public known-limitations record, **When** a reader looks up spreadsheet residuals, **Then** it lists rich-text cells backed by shared strings and by inline strings, with the outcome for each.
2. **Given** the same record, **When** a reader looks up document residuals, **Then** it lists paragraphs mixing text with images, embedded objects, or fields; body-level and inline content controls; fields; and formulas.
3. **Given** any documented limitation, **When** the user triggers it, **Then** the observed behavior matches the record and the refusal diagnostic names the same construct the record lists.
4. **Given** the record, **When** a capability has not been delivered, **Then** the record does not claim it as editable.

---

### User Story 6 - Decide any editable-formula investment from evidence without shipping it (Priority: P2)

A product stakeholder receives a technical-feasibility validation for editable LaTeX formula input. It answers whether the capability is feasible, which building blocks are required and whether they are available, which risks affect fidelity and byte preservation, and what the recommendation is. It does not implement the capability and does not promise a delivery date.

**Why this priority**: LaTeX support is explicitly validation-only. A clear evidence-based answer prevents speculative scheduling and keeps this increment's scope honest.

**Independent Test**: Review the feasibility validation against a fixed question set, confirm each question is answered with evidence, and confirm that no editable-formula capability is included in the delivered product.

**Acceptance Scenarios**:

1. **Given** the feasibility validation, **When** a stakeholder reads its conclusion, **Then** it states whether editable LaTeX input is feasible, not feasible, or feasible under stated conditions.
2. **Given** the validation, **When** a planner reads its building blocks, **Then** it lists the required components and whether each exists, must be built, or is unproven.
3. **Given** the validation, **When** a reviewer checks risks, **Then** it covers formula fidelity, round-trip safety, and preservation of untouched content.
4. **Given** the delivered increment, **When** its capability surface is inspected, **Then** no editable-formula capability is present and none is promised.

---

### Edge Cases

- An edit elsewhere in the same paragraph that also contains an equation is treated as an edit to the formula's paragraph and follows the documented refusal outcome; no part of the paragraph is partially rewritten.
- A document with a formula is edited in a different paragraph of the same document part: the edit succeeds and the formula is preserved exactly.
- A display equation and an inline equation are both covered; neither is converted to text, an image, or a different formula representation.
- A formula inside a content control or a tracked change is preserved when untouched, and a coupled edit is refused naming every coupled construct without partially rewriting any of them.
- A formatting-only operation on a rich-text cell counts as an edit and follows the documented outcome rather than silently flattening the cell's runs.
- Copying, moving, or clearing a rich-text cell follows the same documented outcome; a refusal leaves the source unchanged and does not block edits that do not touch that cell.
- A cell whose stored construct is run-bearing follows the documented rich-text outcome even when it visually appears as plain text.
- A document contains both a mixed text-plus-image paragraph and a formula: an edit elsewhere preserves both; an edit to either refusing paragraph names the relevant construct and writes nothing.
- A field that is not coupled to the edited content is carried through and remains usable; updating a field by an automatic refresh is not treated as an edit.
- A content control is carried when the edit is outside it; an edit inside it is refused naming the content control instead of removing the control or flattening its bound content.
- Several coupled constructs intersect one edit: the refusal names each of them and no partial write occurs.
- The same document is saved twice with the same edit: the second output is identical to the first, including every formula and rich-text construct.
- A stale document version is saved: the existing conflict behavior applies and no preservation work is written.
- A macro-enabled document with formulas or rich-text residuals is saved: the macro content and macro-enabled identity survive.
- A residual construct absent from the documented fixture corpus may still be preserved, but no public claim is made about it until evidence exists.

## Requirements *(mandatory)*

### Functional Requirements

**Defined behavior for rich-text residuals**

- **FR-001**: For each residual construct class in this feature, the product MUST have exactly one documented outcome, applied consistently to every attempt: the edit is accepted with fidelity, or the edit is refused with the construct named. The classes are rich-text cells backed by shared strings, rich-text cells backed by inline strings, paragraphs mixing text with an image or embedded object, paragraphs mixing text with a field, body-level content controls, inline content controls, and fields. No class may remain undefined, and no accepted edit may silently drop, flatten, or normalize the construct.
- **FR-002**: For a rich-text cell class whose documented outcome is acceptance, every run's text and formatting that the user did not change MUST be preserved exactly. For a class whose documented outcome is refusal, the refusal MUST name rich-text cell content as the reason, MUST write nothing, and MUST leave the source unchanged.
- **FR-003**: The documented outcome for a rich-text cell MUST be determined by the construct stored in the source, not by how the cell looks. A visually plain cell stored with multiple runs MUST follow the same outcome as a visibly formatted one.
- **FR-004**: Refusing an edit to one rich-text cell MUST NOT disable or block edits and saves for other cells, other sheets, or content that does not touch the refused cell.
- **FR-005**: For a paragraph mixing text with an image, an embedded object, or a field, the mixed content MUST be carried unchanged when the edit is elsewhere and MUST survive every accepted edit. A text edit in that same paragraph MUST be accepted only when the embedded block keeps its source-relative position and its stored XML is re-emitted exactly once; any other attempt — a different-length edit before the block, a move, a deletion, or an edit of the block's own text — MUST be refused naming the mixed content. The embedded image, object, or field itself is not editable in this increment.
- **FR-006**: A content control or field MUST be carried unchanged when the edit does not couple to it, and an edit that couples to it MUST be refused with the construct named. The product MUST NOT silently remove a content control, flatten it to plain text, or lose its bound content or placeholder.
- **FR-007**: Every refusal MUST name the construct or constructs that blocked it and MUST leave the source byte-identical without any partial write. When several coupled constructs intersect one edit, each MUST be named. The named constructs MUST reach the user in a readable form: the editor panel keeps its existing localized refusal-class copy, and the public Known Limitations record turns each named construct into a localized explanation of what it is and why the edit cannot be made. The in-app copy is class-level and localized in this increment; per-construct names live in the refusal diagnostic and the public record, not in the editor panel's copy. No refusal is presented as a successful save.

**Formula preservation**

- **FR-008**: When an edit does not touch a formula, the product MUST keep every formula intact in the saved file: the same equation content, layout, and stored representation, whether the formula is in a different paragraph, a different document part, or the same part outside the edited range. Unchanged formulas MUST NOT be re-encoded, normalized, converted, or regenerated.
- **FR-009**: An edit in a different paragraph of the same document part MUST succeed without affecting any formula, and an edit outside a formula's paragraph MUST NOT be refused merely because a formula exists elsewhere in the document. Refusing such an edit is a defect.
- **FR-010**: Editing a paragraph that contains an inline or display formula MUST follow the documented outcome; the chosen default is refusal naming the formula. The product MUST NOT partially rewrite the paragraph, strip the formula, convert it to text or an image, or delete its stored markup.
- **FR-011**: A no-edit save MUST be byte-identical to the source, including every formula and package entry, and repeating the same edit MUST produce identical output on a second save.
- **FR-012**: A saved file that contains formulas MUST remain structurally valid and openable, and each formula MUST render in an independent document application after a save in which it was untouched.

**Public limitations**

- **FR-013**: The product MUST publish a Known Limitations record, reachable by users and support, that enumerates every residual construct class covered by this feature and states for each: what the construct is, the documented outcome, the reason, and an alternative the user can follow. It MUST cover rich-text shared-string cells, rich-text inline-string cells, mixed text-and-image/object/field paragraphs, body-level and inline content controls, fields, and formulas.
- **FR-014**: The Known Limitations record MUST match tested behavior: every entry maps to evidence, every tested residual appears, no untested claim is made, and no capability is described as editable when it is not delivered. The record MUST be updated whenever a documented outcome changes.

**Technical-feasibility validation for editable LaTeX**

- **FR-015**: The increment MUST deliver a written technical-feasibility validation for editable LaTeX formula input. It MUST answer: whether the capability is feasible and under which conditions; which building blocks are required and whether each exists, must be built, or is unproven; which risks affect formula fidelity, round-trip safety, and preservation of untouched content; and what the recommendation is. The validation is an evidence deliverable only: it MUST NOT implement editable formulas, MUST NOT be presented as a delivery commitment, and no editable-formula capability may ship in this increment.

**Scope, compatibility, and regressions**

- **FR-016**: The feature applies to `.docx`, `.docm`, `.xlsx`, and `.xlsm` under the existing preservation and refusal rules. Macro-enabled files MUST stay macro-enabled, and macro content MUST be preserved.
- **FR-017**: The feature MUST NOT regress existing in-place save behavior: an edit that does not couple to a residual construct or formula MUST still save, every untouched part MUST remain identical, and no new refusal may appear for such an edit.
- **FR-018**: Existing attribution, version-guard, and offline behavior MUST remain unchanged: saves stay attributable to their actor, stale versions are refused, and no document bytes leave the device.

### Key Entities

- **Document**: A `.docx`, `.docm`, `.xlsx`, or `.xlsm` file opened as a session entity, with its source content and version. Its constructs determine which edits save and which refuse.
- **Rich-Text Construct**: Stored content with multiple formatting runs in one unit: a spreadsheet cell backed by a shared string or an inline string, or a document paragraph mixing text with an image, embedded object, or field. Content controls and fields are carried or coupled constructs rather than rich-text runs.
- **Formula**: An inline or display equation embedded in document text, with its content, layout, and stored representation. A formula is either untouched and preserved exactly, or inside a paragraph whose edit is refused.
- **Edit Outcome**: The documented result of attempting an edit: accepted with fidelity, or refused with the construct named and the source unchanged. Exactly one outcome applies per construct class.
- **Known Limitations Record**: The public list of residual constructs, their documented outcomes, reasons, and alternatives, kept consistent with tested behavior.
- **Feasibility Validation**: The written assessment of editable LaTeX input, covering feasibility, required building blocks, risks, and recommendation, without delivering the capability.

## Success Criteria *(mandatory)*

### Measurable Outcomes

- **SC-001**: In the documented residual corpus, 100% of residual construct classes have exactly one documented outcome that is observable by the user; zero classes are undefined.
- **SC-002**: In 100% of accepted rich-text cell edits, every run's text and formatting that the user did not change is preserved; zero accepted edits silently flatten formatting.
- **SC-003**: In 100% of refused rich-text, mixed-content, content-control, field, and formula edits, the construct is named and the source is unchanged; zero partial writes occur.
- **SC-004**: In 100% of documents with formulas edited elsewhere, every formula is identical before and after the save, including no-edit saves; zero formulas are changed, dropped, converted, or re-encoded.
- **SC-005**: In 100% of attempts to edit a formula's paragraph, the documented refusal outcome occurs, the formula is named, and the saved source is unchanged; zero corrupted outputs occur.
- **SC-006**: In 100% of edits elsewhere, mixed paragraphs, content controls, fields, images, and embedded objects remain identical; zero are lost or flattened.
- **SC-007**: The Known Limitations record covers 100% of tested residual constructs, and comparison with observed behavior finds zero mismatches and zero untested claims.
- **SC-008**: The feasibility validation is delivered and answers all required questions (feasibility, building blocks, risks, recommendation) before any scheduling commitment for editable formulas; zero editable-formula capabilities ship in this increment.
- **SC-009**: 100% of previously passing preservation cases still pass, and zero new refusals appear for edits that do not couple to a residual construct or formula.
- **SC-010**: 100% of saved files that contain formulas or rich-text constructs remain structurally valid and open in an independent application, with formulas and embedded content rendering as before.
- **SC-011**: Zero document bytes leave the device during editing, saving, or limitation reporting.

## Assumptions

- "Defined behavior" allows either a faithful edit or an explicit refusal. This increment chooses conservative defaults: refusals are acceptable where fidelity cannot be guaranteed, and becoming editable is not required for success.
- Rich-text cell edits default to refusal rather than risking silent flattening. A cell whose stored construct is run-bearing follows this outcome even when it looks plain; accepted edits, if any construct becomes supported, must preserve every run.
- Paragraphs mixing text with an image, embedded object, or field are carried unchanged, and the embedded block itself is never editable. Surrounding text in that paragraph is accepted only when the block keeps its source-relative position and its stored XML; an edit that would move, drop, or rewrite the block refuses and names the mixed content.
- Editing a formula paragraph refuses even when the user's intended change is only to the surrounding words, because any change to that paragraph could disturb the formula. Editable formula input, including LaTeX, is not delivered.
- Content controls and fields keep their existing behavior: carried when the edit does not couple to them, refused with the construct named when it does.
- "Formula" in this feature means an equation embedded in document text. Workbook cell formulas retain their existing support and are not the subject of this feature's preservation rules.
- The existing in-place preservation rules remain the baseline: this feature adds explicit guarantees and public limitations, and does not weaken byte preservation outside edited content.
- The existing refusal and preserved-not-editable messaging stays localized at rejection-class granularity and visible; this feature adds the named construct diagnostic and the public limitations record on top of it, and does not add per-construct copy to the editor panel in this increment.
- Evidence is fixture-based: a construct absent from the corpus may still be preserved, but no public claim is made without a test.
- The file-size, entry-count, cell-count, and conversion-time bounds of the existing save path remain in force, with bounded failures and no write on failure.
- `.pptx` remains read-only, and legacy `.doc`/`.xls`/`.ppt` conversion and write-back remain out of scope.

### Out of Scope

- Implementing editable LaTeX formulas, or any editable formula input. The feasibility validation is the only LaTeX deliverable.
- Making formula content editable, or offering formula authoring, replacement, or recalculation.
- Converting, normalizing, or regenerating formulas in any representation.
- Adding editing support for mixed-run paragraph text, rich-text cell formatting, content controls, or fields; these remain carried or refused as documented.
- Changing how documents are read or stored at the format level, the package structure, or the editable-format set.
- Editing `.pptx`, converting legacy binary formats, or writing legacy formats back.
- Repairing files already corrupted by another application, or guaranteeing rendering beyond what an independent application provides.
