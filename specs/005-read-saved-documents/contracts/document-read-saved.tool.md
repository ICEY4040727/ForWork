# Contract: `document_read_saved` tool

**Type**: Model-facing tool (Cordis tool definition in `@forwork/tool-office`)
**Version**: 1 (new; additive)

## Description (model-visible)

Read a saved Office file in the workspace by path without opening it. Supports
`.xlsx`/`.xlsm` workbooks and `.docx`/`.docm` documents. Returns the detected
format, the source byte size, and a bounded summary: sheet names, the total
non-empty cell count, and cells with their row, column, and literal value or
formula; or paragraph text in document order with the total paragraph count.
The summary stops at the cell or paragraph cap and sets `truncated` when it
does, while totals stay accurate. The result also lists the construct classes
an edit-and-save could not preserve (`unsupported`) and those carried through
unchanged (`preserved`), so warn the user before editing. The file is never
modified and no editor tab opens; use `document_read` only for a document that
is already open.

## Parameters (JSON Schema)

```json
{
  "type": "object",
  "properties": {
    "path": {
      "type": "string",
      "description": "Workspace-relative path ending in .xlsx, .xlsm, .docx, or .docm; the extension selects the expected format"
    },
    "maxCells": {
      "type": "integer",
      "description": "Optional cell cap for this call, no greater than the deployment cap; defaults to the deployment cap"
    },
    "maxParagraphs": {
      "type": "integer",
      "description": "Optional paragraph cap for this call, no greater than the deployment cap; defaults to the deployment cap"
    }
  },
  "required": ["path"]
}
```

This record is exactly what the tool registers. The parameter DSL declares
the two caps as `integer` only — it cannot attach a `minimum` — and the
request object is open, so an unknown extra property is ignored rather than
refused. The remaining cap rules are enforced at execution: a cap that is not
a safe integer of at least 1, or that exceeds the deployment cap, is refused
as `invalid-request`; a non-integer JSON value is rejected by the shared
argument validator before the handler runs.

## Success result

Workbook:

```json
{
  "status": "ok",
  "path": "reports/q3-revenue.xlsx",
  "format": "xlsx",
  "bytes": 15320,
  "workbook": {
    "sheets": ["Revenue", "Costs"],
    "totalCells": 1000,
    "cells": [
      { "sheet": "Revenue", "row": 1, "column": 1, "value": "Quarter" },
      { "sheet": "Revenue", "row": 2, "column": 2, "formula": "SUM(B3:B6)" }
    ]
  },
  "unsupported": [],
  "preserved": [],
  "truncated": false
}
```

Document:

```json
{
  "status": "ok",
  "path": "memos/weekly.docx",
  "format": "docx",
  "bytes": 8104,
  "document": {
    "paragraphs": ["Weekly update", "Revenue grew 12%."],
    "totalParagraphs": 2
  },
  "unsupported": [],
  "preserved": [],
  "truncated": false
}
```

Exactly one of `workbook`/`document` is present. `cells` are ordered by sheet
order, then row, then column. `truncated` is `true` exactly when a cap stopped
the returned list short of the total; `totalCells`/`totalParagraphs` remain the
true totals. `value` and `formula` are mutually exclusive: when a cell carries
both, the formula is reported and the literal omitted. `unsupported` and
`preserved` list unique construct-kind names in ascending order. `bytes` is the
size observed before reading; it is `0` only when the backend cannot report a
size. The source is byte-identical afterwards.

## Refusals

| Code | Trigger |
|---|---|
| `document-missing` | No file exists at the resolved path. |
| `out-of-scope` | The path resolves outside the Session workspace (including symlink and relative escapes), or the sandbox denies the read. |
| `unsupported-format` | Extension is legacy `.doc`/`.xls`, presentation `.ppt`/`.pptx`, unknown, or absent. A legacy refusal names `document_convert` as the next step; the message lists the supported formats. |
| `invalid-request` | Path is empty, or names a directory or non-regular file; a cap override is not a safe integer of at least 1 or exceeds the deployment cap (a non-integer value fails the shared argument validator first). |
| `malformed-document` | The file cannot be parsed into a workbook or document snapshot, including a package whose content does not match its extension. |
| `bound-exceeded` | The source size exceeds the configured read byte cap; refused before content parsing, and the message names the cap. |

All refusals use the shared envelope
`{ "status": "error", "code": "...", "message": "..." }` and leave the source
file byte-identical.

## Behavior guarantees

- FR-001/FR-002: reads the four editable formats by path through the existing
  OfficeExchange read seam; the same workspace confinement as `document_create`
  and `document_convert` applies.
- FR-003: no source write, no editor tab, no open-document-set change; the
  Remote read whose open-fact recording is bypassed; no Session document event
  is created.
- FR-004/FR-005: workbook and document summaries as above.
- FR-006: caps come from the plugin Config with per-call overrides; truncation
  is deterministic and always flagged with true totals.
- FR-007: `unsupported`/`preserved` carry the classes the exchange read
  reports for the source.
- FR-008: one stable code per refusal condition, with the legacy message
  pointing at `document_convert`.
- FR-009: the invocation and its outcome, including totals and truncation, are
  recorded by the existing tool-execution log entry.
- FR-010: the six existing tools and their schemas are unchanged.
- FR-011: defaults are documented Config fields, not call-site constants.
- FR-012: repeated reads of an unchanged file return identical content.