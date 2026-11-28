# Contract: `document_create` tool

**Type**: Model-facing tool (Cordis tool definition in `@forwork/tool-office`)
**Version**: 1 (new; additive)

## Description (model-visible)

Create a new Office file in the workspace. Supports `.xlsx` workbooks (named
sheets whose cells hold literal values or formulas) and `.docx` documents
(ordered paragraphs). Never overwrites an existing file. Returns the
workspace-relative path, the format, and the byte size. The file is written to
disk only; it is not opened in the editor.

## Parameters (JSON Schema)

```json
{
  "type": "object",
  "properties": {
    "path": {
      "type": "string",
      "description": "Workspace-relative target path ending in .xlsx or .docx; the extension selects the format"
    },
    "sheets": {
      "type": "array",
      "description": "Workbook content; required for .xlsx, rejected for .docx",
      "items": {
        "type": "object",
        "properties": {
          "name": { "type": "string", "description": "Sheet name (1-31 chars, unique)" },
          "cells": {
            "type": "array",
            "items": {
              "type": "object",
              "properties": {
                "cell": { "type": "string", "description": "A1 coordinate, e.g. B2" },
                "value": { "type": ["string", "number", "boolean"] },
                "formula": { "type": "string", "description": "Formula text; a leading = is optional" }
              },
              "required": ["cell"],
              "additionalProperties": false
            }
          }
        },
        "required": ["name"],
        "additionalProperties": false
      }
    },
    "paragraphs": {
      "type": "array",
      "description": "Document content in order; required for .docx, rejected for .xlsx",
      "items": { "type": "string" }
    }
  },
  "required": ["path"],
  "additionalProperties": false
}
```

## Success result

```json
{ "status": "ok", "path": "reports/q3-revenue.xlsx", "format": "xlsx", "bytes": 15320 }
```

## Refusals

| Code | Trigger |
|---|---|
| `destination-exists` | The target exists, or a concurrent creation won the write guard. Existing bytes unchanged. |
| `out-of-scope` | Target resolves outside the Session workspace, or the write is denied by the sandbox. |
| `unsupported-format` | Extension (case-insensitive) is neither `.xlsx` nor `.docx`; message names the supported formats. |
| `invalid-request` | Payload and extension disagree; no sheets; duplicate sheet name or cell coordinate; invalid sheet name; invalid/out-of-range A1 coordinate; cell with neither or both of value/formula; paragraph containing `\r`, `\n`, or `\x1A`; destination path unusable. |
| `bound-exceeded` | The generated file exceeds the deployment `maxCreateBytes` cap. |
| `conversion-failed` | The serialization writer failed. |
| `write-failed` | fs I/O failure at the destination. |

All refusals use the shared envelope
`{ "status": "error", "code": "...", "message": "..." }` and leave the workspace
byte-unchanged.

## Behavior guarantees

- FR-001/002/003/004: exactly the documented payload shapes; format comes from
  the path extension.
- FR-005: never overwrites; the write intent is always `createIfAbsent`.
- FR-006: workspace confinement on the resolved target, with the sandbox policy
  passed to `fs.writeBytes`.
- FR-007/FR-018: stable codes per the table above.
- FR-008: returns workspace-relative path, format, and byte size; the call and
  its result are recorded by the tool event, and the write is captured into the
  turn's workspace change list.
- FR-009/FR-010: the file is a normal OOXML file; no editor tab is opened.
- FR-019: does not alter the four existing tools.
- FR-020: creates no Session event and does not touch the `document` projection.