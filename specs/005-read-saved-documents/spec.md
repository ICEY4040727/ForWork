# Feature Specification: Saved Document Reading

**Feature Branch**: `005-read-saved-documents`

**Created**: 2026-11-29

**Status**: Draft

**Input**: User description: "Feature 005: document_read_saved — model-facing reading of a saved workspace Office file without opening it. The existing document_read tool only reads the live editor unit by documentId. An agent cannot inspect a file that exists on disk but is not open in the editor, for example a file it just created with document_create or one the user names by path."

## User Scenarios & Testing *(mandatory)*

### User Story 1 - Read a Saved File by Path (Priority: P1)

A user points the agent at a document already saved in the workspace — "summarize last week's report.xlsx", "what does the memo.docx say?" — without opening it in the editor. The agent reads the file's structure and content by path and answers or plans its next edit. The user keeps working in whichever file they already have open; no tab opens and the file on disk is untouched.

**Why this priority**: This is the missing half of the agent's document awareness. Today the agent can only see a document the user has opened. Reading a saved file by path unlocks every workflow where the user names a file, the agent created a file in an earlier turn, or the agent must inspect before editing. It is a complete, independently valuable slice on its own.

**Independent Test**: From a workspace containing a known workbook and a known word-processing document, neither open in the editor, ask the agent to read each by path. The returned content matches the files, the open-document set and both files' bytes are unchanged, and every refusal path produces a stable code.

**Acceptance Scenarios**:

1. **Given** a saved `.xlsx` workbook that is not open in the editor, **When** the agent reads it by workspace path, **Then** the result names the detected format, lists the sheets in order, reports the total non-empty cell count, and returns each cell's sheet, row, column, and literal value or formula.
2. **Given** a saved `.docx` document that is not open in the editor, **When** the agent reads it by path, **Then** the result names the detected format and returns the paragraph text in document order with the total paragraph count.
3. **Given** a saved `.xlsm` or `.docm` file, **When** the agent reads it by path, **Then** the content is read exactly as its non-macro sibling and the macro construct is reported among the preserved classes.
4. **Given** a workbook with more non-empty cells than the configured cell cap, **When** the agent reads it, **Then** the returned cells stop at the cap, the result carries an explicit truncated marker and the true total cell count, and the truncation order is deterministic (sheet order, then row, then column).
5. **Given** a document with more paragraphs than the configured paragraph cap, **When** the agent reads it, **Then** the returned paragraphs stop at the cap with an explicit truncated marker and the true total paragraph count.
6. **Given** a path that resolves outside the Session workspace, **When** the agent reads it, **Then** the read is refused as out of scope and no bytes are returned.
7. **Given** a path with no file at it, **When** the agent reads it, **Then** the read is refused as document-missing.
8. **Given** a legacy `.doc`/`.xls`, a `.pptx`, or an unknown extension, **When** the agent reads it, **Then** the read is refused as unsupported-format with a message that names the supported formats; a legacy file's message points to the existing conversion tool.
9. **Given** a file whose size exceeds the configured read byte cap, **When** the agent reads it, **Then** the read is refused before its content is parsed.
10. **Given** any successful or refused read, **Then** the source file's bytes are byte-identical before and after, no editor tab opens, and the Session's open-document set is unchanged.
11. **Given** a saved file that carries constructs an edit-and-save could not preserve, **When** the agent reads it, **Then** the result reports the unsupported construct classes alongside the content, so the agent can warn the user before editing.

### Edge Cases

- A workbook with an empty sheet: the sheet is listed with zero cells rather than omitted.
- A workbook with cells that hold only a formula: the formula is returned and no literal value is invented.
- A cell whose stored value is `null` or an empty string is treated as non-empty only when it carries a value or a formula.
- A `.docx` with zero paragraphs: the result returns an empty paragraph list and a zero count, not a refusal.
- A file whose bytes do not match its extension (for example a renamed `.docx` saved as `.xlsx`): the read refuses as unsupported-format or malformed rather than guessing.
- A file read while another process is writing it: the read either returns a consistent snapshot or refuses as malformed; it never returns a partial structure as complete.
- A path that names a directory: refused as invalid input, not as document-missing.
- Symlinks and relative paths that escape the workspace: refused as out of scope, consistent with the existing path tool.
- The same file read twice in a row returns identical content while it is unchanged on disk.

## Requirements *(mandatory)*

### Functional Requirements

- **FR-001**: The agent MUST be able to read a saved `.xlsx`, `.xlsm`, `.docx`, or `.docm` file by workspace-relative or workspace-resolved path without the file being open in the editor.
- **FR-002**: The read MUST confine the path to the Session workspace using the same path confinement as the other path-based document tools, and MUST refuse any path that resolves outside it.
- **FR-003**: The read MUST NOT modify the source file, open an editor tab, or change the Session's open-document set.
- **FR-004**: For a workbook, the result MUST report the detected format, the sheet names in workbook order, the total non-empty cell count, and each returned cell's sheet, row, column, and either its literal value or its formula.
- **FR-005**: For a word-processing document, the result MUST report the detected format, the paragraph text in document order, and the total paragraph count.
- **FR-006**: The result MUST stop returning cells and paragraphs at configurable caps, and MUST carry an explicit truncated marker and the true totals whenever a cap is hit. Truncation MUST be deterministic: sheet order, then row, then column for workbooks, and document order for paragraphs.
- **FR-007**: The result MUST report the unsupported construct classes and the preserved construct classes reported for the source, so the agent knows what an edit-and-save would risk.
- **FR-008**: The read MUST refuse with stable, distinct codes for: a missing file, a path outside the workspace, an unsupported format (legacy `.doc`/`.xls`, `.pptx`, unknown extension, or content that does not match the extension), a malformed file, and a file larger than the configured read byte cap. A legacy file's refusal MUST name the existing conversion tool as the next step.
- **FR-009**: The read MUST be model-visible and therefore logged: the invocation and its outcome (including the truncated markers and totals) are recorded through the product's existing tool-execution logging.
- **FR-010**: The existing six document tools and their input schemas MUST remain unchanged; the new read is an additional tool beside them.
- **FR-011**: The cell cap, paragraph cap, and read byte cap MUST be configurable with documented defaults; the implementation MUST NOT hardcode them at the call site.
- **FR-012**: The read MUST be repeatable and non-destructive: reading the same unchanged file twice returns the same content.

### Key Entities *(include if data involved)*

- **Saved Document Read Request**: the workspace path to read plus optional per-call overrides of the cell and paragraph caps; everything else follows the Session workspace and the configured defaults.
- **Saved Document Content**: the detected format, source byte size, one of a workbook summary or a document summary, the unsupported and preserved construct classes, and the truncation state.
- **Workbook Summary**: ordered sheet names, total non-empty cell count, and the returned cell entries.
- **Cell Entry**: sheet name, row, column, and the cell's literal value or formula, never both invented from the other.
- **Document Summary**: ordered paragraph text and the total paragraph count.

## Success Criteria *(mandatory)*

### Measurable Outcomes

- **SC-001**: The agent can read a two-sheet workbook with 1,000 populated cells and a 50-paragraph document by path in one call each, and the returned content matches an independent re-read of the same files.
- **SC-002**: Every read, successful or refused, leaves the source file's bytes byte-identical and the workspace otherwise unchanged.
- **SC-003**: Every refusal in FR-008 returns its own stable code, and no refusal leaves the workspace changed.
- **SC-004**: A file above the configured byte cap is refused before any content is parsed, and the refusal names the cap.
- **SC-005**: No read opens an editor tab or alters the open-document set; the user's editor state is identical before and after.
- **SC-006**: The truncated marker appears exactly when a cap is hit, and the reported totals remain accurate regardless of truncation.
- **SC-007**: All six existing document tools keep their behavior and input schemas unchanged after the new tool is registered.

## Assumptions

- The Session workspace is the same root used by the other path-based document tools; path confinement reuses that existing seam rather than inventing a second one.
- The product's existing Office file reading capability already maps `.xlsx`, `.xlsm`, `.docx`, and `.docm` to editable structure and reports unsupported and preserved classes; the read tool formats and bounds that result rather than adding a parser.
- Legacy binary `.doc`/`.xls` stay out of this read because they must first be converted to a modern format by the existing conversion tool; `.ppt`/`.pptx` stay out because the editable structure the read returns covers only workbooks and word-processing documents.
- The default caps follow the sizes already used by the existing live-document read summary, and the byte cap follows the configured Office file size bound; exact defaults are recorded at planning time.
- Unsupported and preserved classes are reported as the classes the source carries, not as a promise that a future edit will succeed.
- A read never creates a durable session document fact beyond its logged tool invocation; it is not the same as opening the document.