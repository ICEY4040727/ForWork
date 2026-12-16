# Data Model: Document Production

**Feature**: 004-document-production | **Date**: 2026-11-29 | **Plan**: [plan.md](./plan.md)

This feature persists no new state. The entities below are tool inputs/outputs
and the invariants they enforce; the only durable effects are a new or replaced
file on disk and the Session records produced by the existing logging seams.

## Entities

### CreationRequest (the `document_create` input)

| Field | Type | Rules |
|---|---|---|
| `path` | string | Required, non-empty. Workspace-relative (or workspace-contained absolute) path. The extension (case-insensitive) selects the format: `.xlsx` → workbook, `.docx` → document; anything else → `unsupported-format`. Outside the workspace → `out-of-scope`. |
| `sheets` | SheetPayload[] | Workbook payload. Required for `.xlsx`, rejected (`invalid-request`) for `.docx`. At least one sheet (`invalid-request` otherwise); names unique and valid. |
| `paragraphs` | string[] | Document payload. Required for `.docx` (may be empty — valid empty document), rejected for `.xlsx`. Entries must not contain `\r`, `\n`, or `\x1A`. |

Exactly one payload kind is present, and it must match the extension
(`invalid-request` otherwise).

### SheetPayload

| Field | Type | Rules |
|---|---|---|
| `name` | string | Required. 1–31 characters; no `[ ] : * ? / \` (Excel sheet-name constraints enforced as `invalid-request`). Unique within the workbook. |
| `cells` | CellPayload[] | Optional (default empty). Duplicate coordinates within a sheet are `invalid-request`. |

### CellPayload

| Field | Type | Rules |
|---|---|---|
| `cell` | string | A1 coordinate, `^[A-Za-z]{1,3}[1-9][0-9]{0,6}$`; column ≤ 16,384, row ≤ 1,048,576 (beyond → `invalid-request`). Case-insensitive; normalized. |
| `value` | string \| number \| boolean | Literal cell value. XOR with `formula`. |
| `formula` | string | Formula text; a leading `=` is optional (the writer strips it). XOR with `value`. |

Exactly one of `value`/`formula`; neither or both → `invalid-request`.

Cell mapping to the snapshot: `cellData[row − 1][columnIndex] = {v}` for a
literal or `{f}` for a formula, with `columnIndex` zero-based (A = 0).

### WorkbookSnapshot (internal; built by `buildWorkbookSnapshot`)

```text
{ kind: 'workbook', data: {
    id, name: '', appVersion: '', locale: '', styles: {},
    sheetOrder: [sheetId, …],
    sheets: {
      [sheetId]: { id: sheetId, name, cellData: { [row]: { [col]: {v} | {f} } } }
    }
} }
```

Sheet ids are deterministic (`sheet-1`, `sheet-2`, … in payload order);
`sheetOrder` preserves payload order. The writer reads only `sheetOrder`,
`sheets[*].name`, and `sheets[*].cellData`.

### DocumentSnapshot (internal; built by `buildDocumentSnapshot`)

```text
{ kind: 'document', data: { id, documentStyle: {}, body: { dataStream } } }
```

`dataStream = paragraphs.map(p => p + '\r').join('') + '\n'`; an empty list
produces `'\n'` (a valid empty document). `\r` ends a paragraph; `\n` ends a
section.

### CreatedDocument (success result)

| Field | Type | Meaning |
|---|---|---|
| `status` | `'ok'` | Success envelope. |
| `path` | string | Workspace-relative path of the created file (POSIX separators). |
| `format` | `'xlsx' \| 'docx'` | Detected format. |
| `bytes` | number | Size of the written file. |

### ExportRequest (the `document_export_pdf` input)

| Field | Type | Rules |
|---|---|---|
| `source` | string | Required. Must exist (`document-missing`) and carry a converter-supported extension: doc, docx, docm, xls, xlsx, xlsm, ppt, pptx (case-insensitive; otherwise `unsupported-format` before conversion). Confined to the workspace (`out-of-scope`). |
| `destination` | string? | Optional. Default: same directory and base name as `source`, with `.pdf`. An explicit value must end in `.pdf` (case-insensitive; else `invalid-request`), be workspace-confined, and have an existing parent directory (`invalid-request`; never created implicitly). |
| `overwrite` | boolean? | Default `false`. `true` permits replacing an existing destination under a version guard. |

### ExportResult (success result)

| Field | Type | Meaning |
|---|---|---|
| `status` | `'ok'` | Success envelope. |
| `source` | string | Workspace-relative source path. |
| `path` | string | Workspace-relative destination path. |
| `bytes` | number | PDF size. |
| `missingFonts` | string[] | Font families the converter could not provide (empty when none). |

### Refusal (error result)

`{ status: 'error', code, message, currentVersion?, features? }` — reuse of
`OfficeToolFailure`.

Codes used by this feature:

| Code | Condition | Workspace effect |
|---|---|---|
| `destination-exists` | Create/export target exists and no overwrite was requested (including a creation race lost at write time). | None; existing bytes unchanged. |
| `out-of-scope` | Path outside the workspace root, or sandbox/permission denial at write time. | None. |
| `unsupported-format` | Creation extension not xlsx/docx; export extension not converter-supported. | None. |
| `invalid-request` | Payload shape/limits/duplicates, missing destination parent, non-`.pdf` destination, destination path unusable. | None. |
| `bound-exceeded` | Generated file exceeds `maxCreateBytes`; converter input exceeds its cap. | None. |
| `document-missing` | Export source absent (including disappearing between check and render). | None. |
| `source-changed` | Converter detected the source changed during rendering. | None; no PDF written. |
| `output-too-large` | Converter produced a PDF above its output cap. | None. |
| `conversion-failed` | Writer or converter failed, including invalid document/output. | None; no partial destination. |
| `timeout` | Conversion deadline exceeded. | None. |
| `unavailable` | PDF conversion service not mounted in this composition. | None. |
| `conflict` | Overwrite race lost the version guard (`FS_STALE_VERSION`). | None; destination unchanged. |
| `write-failed` | fs I/O failure at the destination. | Destination bytes unchanged; the atomic write leaves no partial file. |

## Invariants

1. Creation and export never modify an existing file unless the export request
   sets `overwrite: true`.
2. Every refusal leaves the entire workspace byte-unchanged (SC-002).
3. Export never opens, locks, or writes the source; the source hash is unchanged
   (SC-003).
4. A created file is a plain workspace file: no editor tab, no `document`
   projection change; the existing four tools treat it like any other file.
5. Both tools require an agent Session with a workspace root; a call without one
   is `out-of-scope` (existing executor contract).
6. All success results carry workspace-relative paths, so the session log is
   portable across machines.

## State transitions

- **Creation**: destination absent → file created. The write guard makes a
  concurrent second writer fail rather than overwrite (US1 scenario 8).
- **Export**: destination absent → PDF created; destination present +
  `overwrite: true` → PDF replaced atomically under a version guard; on any
  failure, no transition.
- No state machine is added; the `document` projection and its seven facts are
  untouched.