# Data Model: Saved Document Reading

**Feature**: 005-read-saved-documents | **Date**: 2026-11-29

**Sources**: [spec.md](./spec.md) entities and FR-001..FR-012;
[research.md](./research.md) resolves the seam names and refusal mappings.

## SavedDocumentReadRequest — the `document_read_saved` input

| Field | Type | Required | Rules |
|---|---|---|---|
| `path` | string | yes | Non-empty. Workspace-relative or workspace-resolved path ending in `.xlsx`, `.xlsm`, `.docx`, or `.docm` (case-insensitive). Resolved through the Session workspace confinement; a path that resolves outside it is refused (`out-of-scope`), a path naming a directory or non-regular file is refused (`invalid-request`). |
| `maxCells` | integer | no | Positive safe integer. Overrides the deployment cell cap for this call; must not exceed the deployment cap (a larger value is `invalid-request`). Default: deployment cap (200). |
| `maxParagraphs` | integer | no | Positive safe integer. Same override rule for the paragraph cap. Default: deployment cap (200). |

The extension selects the expected format; legacy, presentation, and unknown
extensions are refused before any read (FR-008, research D2).

## SavedDocumentContent — the success result

| Field | Type | Required | Rules |
|---|---|---|---|
| `status` | `"ok"` | yes | Discriminator shared with the existing tool results. |
| `path` | string | yes | The `/`-separated workspace-relative path. |
| `format` | `"xlsx" \| "xlsm" \| "docx" \| "docm"` | yes | Taken from the path extension; the exchange selects its reader by extension. |
| `bytes` | integer | yes | Size the filesystem reported before the read; `0` only when the backend reports no size (the exchange's own byte cap still applies). |
| `workbook` | WorkbookSummary | exactly one of `workbook`/`document` | Present for `.xlsx`/`.xlsm`. |
| `document` | DocumentSummary | exactly one of `workbook`/`document` | Present for `.docx`/`.docm`. |
| `unsupported` | string[] | yes | Unique construct-kind names an edit-and-save could not preserve, ascending. Empty when none. |
| `preserved` | string[] | yes | Unique construct-kind names carried through unchanged by the exchange, ascending; includes `macro` for macro-enabled files that carry one. Empty when none. |
| `truncated` | boolean | yes | `true` exactly when the returned cell or paragraph list is shorter than the reported total. |

Validation rules: the result carries exactly one summary kind; totals are
always true totals; `cells.length`/`paragraphs.length` never exceed the
effective cap.

## WorkbookSummary

| Field | Type | Required | Rules |
|---|---|---|---|
| `sheets` | string[] | yes | Sheet names in workbook order, including empty sheets. |
| `totalCells` | integer | yes | Count of all non-empty cells across all sheets, independent of truncation. Non-empty = carries a value or a formula (a style-only cell does not count). |
| `cells` | CellEntry[] | yes | Deterministic order: sheet order, then row ascending, then column ascending. At most the effective cell cap. |

## CellEntry

| Field | Type | Required | Rules |
|---|---|---|---|
| `sheet` | string | yes | Sheet name the cell belongs to. |
| `row` | integer | yes | 1-based row index. |
| `column` | integer | yes | 1-based column index (`A` = 1). |
| `value` | string \| number \| boolean | at most one of `value`/`formula` | The stored literal; omitted when the cell has a formula. |
| `formula` | string | at most one of `value`/`formula` | The formula text; reported whenever the cell carries one, and the literal is then omitted. |

## DocumentSummary

| Field | Type | Required | Rules |
|---|---|---|---|
| `paragraphs` | string[] | yes | Paragraph text in document order; may be empty. At most the effective paragraph cap. |
| `totalParagraphs` | integer | yes | Count of all paragraphs in the document, independent of truncation. |

## Refusal — the error result

Shared envelope `{ status: "error", code, message }`, matching the existing
tool-office refusals. Codes and triggers are fixed by
[contracts/document-read-saved.tool.md](./contracts/document-read-saved.tool.md):
`document-missing`, `out-of-scope`, `unsupported-format`, `invalid-request`,
`malformed-document` (includes content that does not match its extension), and
`bound-exceeded` for the source byte cap. Every refusal leaves the source file
byte-identical and the open-document set unchanged.

## Relationships

- A `SavedDocumentReadRequest` produces exactly one `SavedDocumentContent` or
  one `Refusal`; never both.
- `SavedDocumentContent.workbook.totalCells` counts all `CellEntry`-equivalent
  cells, including those beyond the cap; `cells.length <= effective cell cap`.
- `SavedDocumentContent.document.totalParagraphs` counts all paragraphs;
  `paragraphs.length <= effective paragraph cap`.
- The extension decides the format and the reader; there is no content
  sniffing, so a mismatched package surfaces as `malformed-document`.

## State transitions

None. The read is stateless and non-destructive: no document is opened, no
session document fact is created, and the only recorded outcome is the existing
tool-execution log entry for the call.