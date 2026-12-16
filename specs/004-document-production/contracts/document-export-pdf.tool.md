# Contract: `document_export_pdf` tool

**Type**: Model-facing tool (Cordis tool definition in `@forwork/tool-office`)
**Version**: 1 (new; additive)

## Description (model-visible)

Export a saved Office file from the workspace to PDF. Supports the same formats
the local converter opens, including legacy `.doc`, `.xls`, and `.ppt`. By
default the PDF is written beside the source with the same base name; an
explicit destination may be given. Refuses an existing destination unless
overwrite is requested. Converts the file as saved on disk — unsaved editor
changes are not included. The source file is never modified. Reports the
destination path, the PDF byte size, and any font families the converter could
not provide.

## Parameters (JSON Schema)

```json
{
  "type": "object",
  "properties": {
    "source": {
      "type": "string",
      "description": "Workspace-relative path of the saved Office file (doc, docx, docm, xls, xlsx, xlsm, ppt, pptx)"
    },
    "destination": {
      "type": "string",
      "description": "Optional workspace-relative .pdf path; defaults to the source name with .pdf beside the source"
    },
    "overwrite": {
      "type": "boolean",
      "description": "Replace an existing destination file; default false"
    }
  },
  "required": ["source"],
  "additionalProperties": false
}
```

## Success result

```json
{
  "status": "ok",
  "source": "budget.xlsx",
  "path": "budget.pdf",
  "bytes": 48211,
  "missingFonts": ["Calibri"]
}
```

## Refusals

| Code | Trigger |
|---|---|
| `document-missing` | The source does not exist (including between the check and render start). |
| `unsupported-format` | The source extension is not in the converter's accepted set; refused before conversion starts. |
| `out-of-scope` | Source or destination resolves outside the Session workspace, or the write is sandbox-denied. |
| `invalid-request` | Explicit destination does not end in `.pdf`; its parent directory does not exist; destination path unusable. |
| `destination-exists` | Destination exists and `overwrite` is not true. Existing bytes unchanged. |
| `conflict` | An explicit overwrite lost the version guard (`FS_STALE_VERSION`) to a concurrent writer. |
| `source-changed` | The converter detected the source changed while rendering. No PDF written. |
| `bound-exceeded` | The converter's input cap was exceeded (input-too-large). |
| `output-too-large` | The produced PDF exceeds the converter's output cap. |
| `conversion-failed` | Conversion failed, including invalid document or invalid output; message carries the engine reason. |
| `timeout` | The conversion deadline was exceeded. |
| `unavailable` | The PDF conversion service is not mounted in this deployment. |
| `write-failed` | fs I/O failure at the destination; no partial file is left. |

All refusals use the shared envelope
`{ "status": "error", "code": "...", "message": "..." }` and leave the workspace
byte-unchanged.

## Behavior guarantees

- FR-011: default destination beside the source; explicit destination honored.
- FR-012: accepts every converter format, including legacy; refuses others
  before conversion.
- FR-013: never writes the source; missing source is `document-missing`.
- FR-014: `destination-exists` without explicit overwrite; explicit overwrite is
  version-guarded; conversion returns bytes before any write, and the write is
  atomic, so no partial PDF can exist at the destination.
- FR-015: reports source, destination, PDF byte size, and missing fonts.
- FR-016: renders the saved bytes only; the description states this.
- FR-017: local engine only.
- FR-018: stable codes per the table above.
- FR-019: does not alter the four existing tools.
- FR-020: the call, its result, and the destination write are logged via the
  tool event and the turn's workspace change record; the `document` projection
  is untouched.