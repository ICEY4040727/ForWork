# Feature Specification: Document Production

**Feature Branch**: `claude/busy-payne-034581`

**Created**: 2026-11-29

**Status**: Draft

**Input**: User description: "Document production for the ForWork office agent: agents can create new Office deliverables and export them to PDF. US1: a new model-facing tool document_create writes a new .xlsx or .docx file into the Session workspace from a compact content payload. US2: a new model-facing tool document_export_pdf converts a saved Office file in the workspace to PDF."

## User Scenarios & Testing *(mandatory)*

### User Story 1 - Create a New Document (Priority: P1)

A user asks the agent to produce a new deliverable — a two-sheet quarterly figures workbook, or a short memo — when no such file exists yet. The agent creates the file in the workspace from the content it composed, and the user can open it in the editor and continue from there, or ask the agent to edit it.

**Why this priority**: Today the agent can only read and edit documents that already exist. Blank-document creation was deferred in the first release; without it the agent cannot produce a deliverable from a conversation, which is the core promise of an office agent.

**Independent Test**: From a clean workspace, ask the agent for a workbook with two named sheets, cell values, and a formula, and separately for a document with three paragraphs. Both files appear at the requested paths, open in the editor, and contain exactly the requested content.

**Acceptance Scenarios**:

1. **Given** a workspace with no file at the target path, **When** the agent creates a workbook with named sheets, cell values, and formulas, **Then** a valid spreadsheet file exists at the path, every requested sheet name and cell is present, and the result reports the workspace-relative path, the format, and the byte size.
2. **Given** a workspace with no file at the target path, **When** the agent creates a word-processing document with ordered paragraph text, **Then** a valid document file exists at the path and the paragraphs appear in the requested order.
3. **Given** a file already exists at the target path, **When** the agent attempts to create there, **Then** the creation is refused with a stable `destination-exists` code and the existing file is byte-unchanged.
4. **Given** a target path outside the Session workspace, **When** the agent attempts to create there, **Then** the creation is refused with `out-of-scope` and nothing is written.
5. **Given** a path whose extension is neither `.xlsx` nor `.docx`, **When** the agent attempts to create there, **Then** the creation is refused with `unsupported-format` naming the supported formats.
6. **Given** a payload with a duplicate sheet name, an invalid cell coordinate, or no sheets, **When** the agent attempts to create a workbook, **Then** the creation is refused with `invalid-request` and nothing is written.
7. **Given** a successfully created file, **When** the user opens it in the editor, **Then** it opens like any workspace Office file, its content version starts at the initial value, and the agent can read and edit it through the existing document tools.
8. **Given** two creation requests racing for the same target path, **Then** at most one succeeds and the other is refused with `destination-exists`.
9. **Given** a successful creation, **Then** the session record contains the calling tool event and the turn's workspace change record for the new file, attributed to the agent and its turn, so the creation survives restart and is visible to the model.

---

### User Story 2 - Export a Saved Document to PDF (Priority: P2)

A user asks the agent to "make a PDF of budget.xlsx" or "send me the memo as PDF". The agent exports the saved Office file to a PDF in the workspace, next to the source or at a destination the user names, and reports where it went.

**Why this priority**: PDF is the distribution format users share and print. The local conversion engine and its rendering service already exist for previews, but the agent has no way to produce a PDF file; this closes the produce-and-share loop after creation and editing.

**Independent Test**: Take a saved `.docx`, `.xlsx`, `.pptx`, `.doc`, `.xls`, and `.ppt` file in a workspace; export each with and without an explicit destination; verify a non-empty PDF appears at the expected path and the source bytes are unchanged.

**Acceptance Scenarios**:

1. **Given** a saved Office file and no destination, **When** the agent exports it, **Then** a PDF with the same base name appears beside the source, and the result reports both paths and the PDF byte size.
2. **Given** a saved Office file and an explicit destination, **When** the agent exports it, **Then** the PDF appears at that destination and the source bytes are unchanged.
3. **Given** an existing file at the destination and no explicit overwrite request, **When** the agent exports, **Then** the export is refused with `destination-exists` and the existing destination file is byte-unchanged.
4. **Given** a legacy `.doc`, `.xls`, or `.ppt` source, **When** the agent exports it, **Then** a PDF is produced through the same conversion path and the legacy source is byte-unchanged.
5. **Given** a missing source file, **When** the agent exports it, **Then** the export is refused with `document-missing`.
6. **Given** a source whose format the converter does not support, **When** the agent exports it, **Then** the export is refused with `unsupported-format` before any conversion starts.
7. **Given** the conversion engine is unavailable or conversion fails, **When** the agent exports, **Then** the result is a stable `conversion-failed` refusal carrying the engine's reason, and no partial PDF is left at the destination.
8. **Given** the source changes while the conversion is running, **When** the export completes, **Then** it is refused with `source-changed` and no PDF is written.
9. **Given** a conversion that lacks some font families, **When** the export succeeds, **Then** the result lists the missing font families.
10. **Given** the source document is open in the editor with unsaved edits, **When** the agent exports it, **Then** the PDF reflects the last saved file bytes, and the result does not claim to include unsaved editor state.

---

### Edge Cases

- The target or destination path is absolute and lands outside the Session workspace; confinement refuses it even when the file would be readable.
- The requested extension differs only by case (`.XLSX`); format detection still recognizes it, and the resulting file keeps the user's requested name.
- The creation payload is larger than the deployment bound; the refusal names the bound and writes nothing.
- The creation payload uses a cell coordinate beyond the spreadsheet's row or column limits; it is refused as `invalid-request` rather than clamped.
- A word-processing payload carries only whitespace or an empty paragraph list; the result is a valid empty document, not a refusal.
- The export destination is inside a non-existent directory; the export is refused with `invalid-request` and the directory is not created implicitly.
- The PDF exceeds the provider's output cap; the export is refused with `output-too-large` and nothing is written.
- The source file disappears between the existence check and conversion start; the export is refused as `document-missing` rather than producing an empty PDF.
- The document is open without unsaved edits; export uses the saved bytes and does not block on the open editor.

## Requirements *(mandatory)*

### Functional Requirements

- **FR-001**: The agent MUST be able to create a new spreadsheet (`.xlsx`) or word-processing (`.docx`) file inside the Session workspace from content supplied in the conversation.
- **FR-002**: A creation request MUST carry a workspace-relative target path that determines both the file name and the format.
- **FR-003**: A workbook payload MUST describe named sheets, each with cells addressed by spreadsheet coordinates; a cell MUST carry either a literal value or a formula.
- **FR-004**: A word-processing payload MUST describe an ordered list of paragraph texts.
- **FR-005**: Creation MUST never overwrite an existing file; the refusal MUST be `destination-exists` and the existing bytes MUST remain unchanged.
- **FR-006**: Creation MUST confine the target to the Session workspace and MUST refuse paths outside it with `out-of-scope`.
- **FR-007**: Creation MUST refuse unsupported target formats with `unsupported-format` and invalid payloads with `invalid-request`, writing nothing in either case.
- **FR-008**: A successful creation MUST return the workspace-relative path, the detected format, and the byte size, and MUST leave a session record of the creation — the calling tool event and the turn's workspace change record — attributed to the calling agent and its turn.
- **FR-009**: The created file MUST be a valid Office file that the editor opens and that the existing document read/edit tools can use once it is open, without any special-casing for created files.
- **FR-010**: Creation MUST NOT open an editor tab by itself; the user opens the created file as they would any workspace file.
- **FR-011**: The agent MUST be able to export a saved Office file in the workspace to PDF at a default destination beside the source or at an explicit workspace-relative destination.
- **FR-012**: PDF export MUST support the Office formats the local converter accepts, including legacy `.doc`, `.xls`, and `.ppt` sources, and MUST refuse other formats with `unsupported-format` before conversion.
- **FR-013**: PDF export MUST never modify the source file and MUST refuse a missing source with `document-missing`.
- **FR-014**: PDF export MUST refuse an existing destination unless the request explicitly asks to overwrite, with `destination-exists`, and MUST never leave a partial PDF at the destination on failure.
- **FR-015**: PDF export MUST report the source path, destination path, PDF byte size, and any font families the converter could not provide.
- **FR-016**: PDF export MUST convert only the last saved bytes of the source; unsaved editor state MUST NOT be included, and the tool's description MUST say so.
- **FR-017**: Both capabilities MUST be local-first: they MUST NOT require a network service, cloud account, or upload of document content.
- **FR-018**: Both capabilities MUST return structured, stable refusal codes with actionable messages for every failure path, and MUST leave the workspace byte-unchanged on every refusal.
- **FR-019**: The four existing document tools and their behaviour MUST remain unchanged; the new capabilities are additive.
- **FR-020**: Every successful creation and export MUST be reconstructable from the session log (model-visible implies logged), and neither capability MUST alter the open-document set except as an ordinary file on disk.

### Key Entities

- **Creation request**: the target workspace-relative path and the content payload (named sheets with cells, or ordered paragraphs), plus the calling Session and agent turn.
- **Created document**: the new file on disk, its format, its size, and the session record (tool event and workspace change) naming who created it and when.
- **Export request**: the source workspace-relative path, an optional destination path, and an explicit overwrite flag.
- **Export result**: the source identity, the destination path, the PDF size, and the missing font families reported by the converter.

## Success Criteria *(mandatory)*

### Measurable Outcomes

- **SC-001**: In automated acceptance, an agent creates a two-sheet workbook with 1,000 populated cells and a 50-paragraph document from a clean workspace, and both files open in the editor with exactly the requested content on the first attempt.
- **SC-002**: In 100% of automated refusal tests, neither capability overwrites an existing file without an explicit overwrite request, and every refusal leaves all files byte-unchanged.
- **SC-003**: Exporting a one-page document of each supported format yields a non-empty PDF within the configured conversion deadline, and the source hash is unchanged in 100% of cases.
- **SC-004**: Every successful creation and export is present in the session log after a restart, attributed to the agent and its turn.
- **SC-005**: The complete automated suite for both capabilities runs with no network access and no cloud account.
- **SC-006**: 100% of conversion failures surface a stable refusal code and leave no partial destination file, verified by fault-injection tests.
- **SC-007**: Missing-font information reported by the converter reaches the model in 100% of OOXML exports where the converter reports it.

## Assumptions

- Version one of creation supports `.xlsx` and `.docx` only. PowerPoint creation, templates, and document creation from an imported file are out of scope.
- The creation payload covers literal values, formulas, and plain paragraph text. Styling, merged cells, charts, images, headers, and footnotes are out of scope for this version; the created document uses each format's defaults.
- Created files are not auto-opened; the user opens them in the editor, after which the existing document lifecycle applies.
- PDF export converts the file as saved on disk. Live unsaved editor state and the editor's in-memory preview are out of scope for this version.
- PDF export depends on the local conversion engine already shipped for previews. When the engine is unavailable, the export fails loudly rather than falling back to a different format.
- Format support for export matches the converter's current accepted set; LibreOffice-native formats and `.xlsb` and similar are out of scope.
- Deployment-configured bounds (payload size, output size, conversion deadline) apply; this specification does not introduce new tunables beyond those bounds.
- Both capabilities are agent-facing tools within the existing document tool family; no new user interface is required in this version.
- Spec 001 recorded blank-document creation as out of scope for v1. This feature deliberately supersedes that exclusion.
- Creation and export are recorded through the existing Session tool events and per-turn workspace change records; neither capability introduces a new Session event type.

## Out of Scope

- Creating or editing PowerPoint presentations; creating legacy `.doc` or `.xls` files.
- Rich formatting, styles, themes, charts, images, tables, or merged cells in created documents.
- Automatically opening a tab for a created file.
- Exporting unsaved live editor state, or adding an editor-toolbar export action.
- Batch creation or batch export, directory-level conversion, and watchers.
- Cloud or server-side conversion, sharing, or upload.