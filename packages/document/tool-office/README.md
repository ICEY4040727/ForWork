---
description: "Model-facing document tools for reading, editing, creating, exporting, and inspecting saved Office files through the live editor command bridge, the Host file services, and the Office Exchange reader."
kind: "package-reference"
---

# @forwork/tool-office

English | [中文](README.zh.md)

## Summary

Host plugin package for the agent's Office document tools. It registers `document_read`, `document_edit_cells`, `document_edit_paragraph`, `document_convert`, `document_create`, `document_export_pdf`, and `document_read_saved`. Reads and edits go through the correlated `document/command` bridge to the live editor; the Host performs the single version-guarded save for every accepted edit and records `document/edit` with its inverse. Creation and PDF export are Host-side file operations: they write through `ctx.fs`, never open an editor tab, and are logged by the tool event and the turn's workspace change record. A saved-file read parses the bytes through `ctx.officeExchange.read` without opening a tab or appending a `document/*` fact.

## Table of Contents

- [Use this package](#use-this-package)
- [Understand the implementation](#understand-the-implementation)
- [Further Exploration](#further-exploration)
- [Model Experience](#model-experience)
- [Known Limitations and Deferred Work](#known-limitations-and-deferred-work)
- [Dev Note](#dev-note)

-----

<a id="use-this-package"></a>
## Use this package

Mount the plugin in a Host composition that also provides `ctx.tools`, `ctx.officeDocument`, `ctx.fs`, and `ctx.officeExchange`. PDF export additionally uses `ctx.officeToPdf` when it is mounted and refuses `unavailable` otherwise:

```ts
import * as ToolOffice from '@forwork/tool-office'

declare const ctx: import('@forwork/cordis').Context

await ctx.plugin(ToolOffice, {
  summaryCells: 200,
  maxEditSteps: 2_000,
  maxCreateBytes: 26_214_400,
  maxReadCells: 200,
  maxReadParagraphs: 200,
  maxReadBytes: 26_214_400,
})
```

`ctx.officeDocument` must be mounted with its provider, because the read, edit, and convert tools dispatch commands through the provider's `officeCommandBroker`. A composition that mounts the Remote without the broker still reads files, but every command refuses as `conversion-failed` instead of editing a detached copy. Creation and PDF export do not use the broker; creation and saved-file reads use the Exchange writer and reader.

The model-visible tools are:

- `document_read({ documentId })` — reads the live unit's structure (sheets, cells, formulas, paragraphs, tables) and never saves.
- `document_edit_cells({ documentId, fromVersion, operations })` — replaces cell values or formulas, inserts or deletes rows or columns, or styles a range, then saves once.
- `document_edit_paragraph({ documentId, fromVersion, operations })` — replaces paragraphs, then saves once.
- `document_convert({ path })` — converts a legacy `.doc` or `.xls` file to an editable copy inside the workspace.
- `document_create({ path, sheets?, paragraphs? })` — writes a new `.xlsx` workbook (named sheets whose cells hold literal values or formulas) or `.docx` document (ordered paragraphs). The path extension selects the format. It never overwrites an existing file, is confined to the workspace, and does not open a tab.
- `document_export_pdf({ source, destination?, overwrite? })` — converts a saved workspace Office file, including legacy `.doc`, `.xls`, and `.ppt`, to PDF beside the source or at an explicit destination. It converts only the bytes saved on disk, never modifies the source, and reports any missing font families.
- `document_read_saved({ path, maxCells?, maxParagraphs? })` — reads a saved `.xlsx`, `.xlsm`, `.docx`, or `.docm` file by workspace path without opening it. Returns the detected format, the source byte size, a bounded summary (sheet names, the total non-empty cell count, and cells with their row, column, and literal value or formula; or paragraph text in order with the total paragraph count), the construct classes an edit could not preserve or carries through unchanged, and a `truncated` flag. It never modifies the file, opens a tab, or appends a document fact.

A document id is Session-scoped: `<sessionId>:<path>`, the identity the Office editor already uses for drafts. The path is resolved against the Session's workspace root and confined with `assertWithinRoots` before a command is sent.

`fromVersion` is the document's numeric content version: `0` when the document opens, plus one for every accepted save. `document_read` returns the live value; an edit whose caller version differs is refused as `conflict` with `currentVersion`.

Every refusal is a structured result with a stable `code`: `conflict`, `unsupported-feature`, `out-of-scope`, `document-missing`, `document-not-open`, `pending-edits`, `bound-exceeded`, `timeout`, `invalid-request`, or `conversion-failed`.

`document_create` adds `out-of-scope` (the resolved target escapes the Session workspace or the sandbox denies the write), `destination-exists` (the target exists, or a concurrent creation won the write guard), `unsupported-format` (the path is neither `.xlsx` nor `.docx`), `invalid-request` (payload and extension disagree, no sheets, a duplicate sheet name or cell coordinate, an invalid sheet name or A1 coordinate, a cell with neither or both of value and formula, or a paragraph containing a line break or `\x1A`), `bound-exceeded` (generated bytes exceed `maxCreateBytes`), `conversion-failed` (the serialization writer failed), and `write-failed` (an fs I/O failure at the destination). `document_export_pdf` adds `document-missing`, `unsupported-format`, `destination-exists` (without an explicit overwrite), `conflict` (an explicit overwrite lost the version guard), `source-changed`, `bound-exceeded` (input cap), `output-too-large`, `conversion-failed` (including the engine reason), `timeout`, `unavailable` (the conversion service is not mounted), and `write-failed`. `document_read_saved` adds `document-missing`, `out-of-scope`, `unsupported-format` (the path is not `.xlsx`, `.xlsm`, `.docx`, or `.docm`; a legacy `.doc` or `.xls` file must first go through `document_convert`), `malformed-document` (the package cannot be parsed or its content does not match the extension), `bound-exceeded` (the file reports more than `maxReadBytes`), `unsupported-feature` (a construct the Exchange reader cannot represent), and `unavailable` (the Exchange reader cannot serve the format in this deployment). A per-call `maxCells` or `maxParagraphs` that is not a positive integer or exceeds the deployment cap is `invalid-request`, as is a path that names a directory rather than a regular file. Every refusal leaves the workspace byte-unchanged.

-----

<a id="understand-the-implementation"></a>
## Understand the implementation

<details>
<summary>Implementation internals — click to expand</summary>

`src/index.ts` registers the seven tool definitions and builds the Host runtime from `ctx.officeDocument`, `ctx.officeExchange`, and `ctx.fs`; the deployment caps come from the validated plugin `Config` (`summaryCells`, `maxEditSteps`, `maxCreateBytes`, `maxReadCells`, `maxReadParagraphs`, `maxReadBytes`). `src/read.ts` dispatches a `{ kind: 'read' }` command and summarizes the returned snapshot through `src/summary.ts`. `src/edit.ts` owns the shared edit path: read the file at the identity's workspace-relative path so the editor tab and the open fact keep one document id, compute the inverse from the pre-edit snapshot, dispatch `{ kind: 'edit', steps }`, then save the returned snapshot with the filesystem version observed before the command and the agent's open turn, and append one `document/edit` fact with `actor: 'agent'`. `src/edit-cells.ts` validates cell, formula, row, column, and style steps and restores deleted cells and prior styles in the inverse; `src/edit-paragraph.ts` validates paragraph replacements; `src/convert.ts` is Host-side. `src/create.ts` builds a workbook or document snapshot from the payload, performs the confined existence check, and writes once with `createIfAbsent`; `src/export.ts` resolves and confines the source and destination, validates the converter extension set, obtains the saved bytes through `ctx.officeToPdf.render`, and writes the PDF with `createIfAbsent` or a version-guarded replace. `src/read-saved.ts` selects the expected format from the extension, confines the path, bounds the source size from the filesystem metadata before parsing, reads through `ctx.officeExchange.read`, and shapes the workbook or document snapshot into the bounded summary. `src/errors.ts` maps Remote, Exchange, converter, and fs failures onto the model-facing codes.

The command event carries no snapshot. A refused, unanswered, or timed-out command writes nothing and appends no edit fact, so only an accepted save can change durable document content. Creation and export fire the `fs/write-intent` waterfall with the tool's execution actor, so the turn's workspace change record captures each written file; neither opens a tab or appends a `document/*` fact. A saved-file read only observes the file: it opens no tab, appends no document fact, and fires no write intent.

</details>

-----

<a id="further-exploration"></a>
## Further Exploration

- [Office Exchange](../office-exchange/README.md) — the conversion capability, Remote surface, reader, and command broker these tools consume.
- [Document group](../README.md) — the Office conversion packages in this group.
- [Tool catalog](../../../docs/tool-catalog.md) — generated model-facing tool reference.

-----

<a id="model-experience"></a>
## Model Experience

### Document tools

#### What the model sees

Seven tool schemas. `document_read` returns a bounded structure summary with sheet and cell counts, a row-major cell preview, formulas, paragraphs, and table dimensions. `document_edit_cells` accepts cell values, formulas, row and column insert or delete steps, and range styles, and returns the new `contentVersion` and the operations the editor applied. `document_edit_paragraph` returns the new `contentVersion` and the paragraphs it replaced. `document_convert` returns the converted path and editable format. `document_create` accepts the target path and either a `sheets` payload or an ordered `paragraphs` payload, and returns the workspace-relative path, the format, and the byte size. `document_export_pdf` accepts the source path with an optional destination and overwrite flag, and returns the source and destination paths, the PDF byte size, and the missing font families. `document_read_saved` accepts a workspace path with optional per-call cell and paragraph caps, and returns the format, byte size, the bounded workbook or document summary, the unsupported and preserved construct classes, and the truncation marker. Refusals return `status: "error"`, a stable `code`, and an actionable message.

#### Token effect

The live read summary and the saved-file read summary are the only variable-size model inputs this package produces. `summaryCells`, `maxReadCells` (both default 200), and `maxReadParagraphs` (default 200) bound the previews while counts and totals describe the complete unit, so a large workbook or document never floods a request; a truncated summary is marked `truncated`.

#### KV Cache effect

None; the package neither assembles nor sends a provider request.

## Known Limitations and Deferred Work

<a id="known-limitations-and-deferred-work"></a>

- The stable document id currently equals `<sessionId>:<path>`. The `document` projection (US3) owns the stable-id mapping and the model-facing open-document set; until it lands, a model must obtain the id from the editor or a prior read.
- The tools expose cell, formula, row, column, and range-style spreadsheet edits plus paragraph edits. A row or column deletion restores the deleted cells in its recorded inverse, but not structural data the step union cannot express, such as merged ranges or row heights; runtime undo still restores the live unit through the editor's native history.
- `document_convert` returns a converted copy under the workspace; nothing prunes `.dsh/office-tmp/` conversion directories automatically.
- `document_create` creates only `.xlsx` and `.docx` files from plain cell values, formulas, and paragraph text. PowerPoint creation, legacy `.doc` or `.xls` targets, styling, charts, images, merged cells, headers, and footnotes are out of scope, and the generated file is bounded by `maxCreateBytes` (default 26,214,400 bytes). A created file is not opened automatically; the user opens it as any other workspace file.
- `document_export_pdf` converts only the bytes saved on disk. Unsaved editor state and the live unit's in-memory preview are not included, and the PDF provider bounds the output size.
- `document_read_saved` reports cell literals and formula text but not computed results, formatting, merged ranges, images, comments, or footnotes; paragraph text is plain text without styling. A workbook read lists only cells carrying a value or formula, and constructs the Exchange reader can only pass through are named in `unsupported` or `preserved` instead of failing the read. The source is bounded by `maxReadBytes` (default 26,214,400 bytes).
- Editing requires a live editor instance. Headless sessions refuse with `document-not-open` rather than editing and saving a detached file.

<a id="dev-note"></a>
### Dev Note

<details>
<summary>Working context for maintainers — click to expand</summary>

Tests mount the real Host composition (`LocalFileSystem`, `LocalOfficeExchange`, `ToolRuntime`, `AgentLoop`) and spy only `officeDocument.dispatchCommand`, so the save path, event append, and file confinement run for real. `tests/harness.ts` owns that composition. The creation and export suites mount a local fs service and a controllable render port, so confined writes, refusal mapping, and missing-font reporting run for real. The saved-read suite mounts the real Exchange reader with the local fs service, so confinement, format detection, caps, and refusal mapping run for real.

</details>