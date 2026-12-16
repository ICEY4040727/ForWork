# Research: Saved Document Reading

**Feature**: 005-read-saved-documents | **Date**: 2026-11-29

The specification leaves no `NEEDS CLARIFICATION` marker; this phase resolves the
implementation choices the plan needs. Evidence is cited as `path:line` on this
branch so each decision can be re-checked before implementation.

## D1. Placement: a seventh Host tool reading through a widened runtime port

**Decision**: Implement `document_read_saved` as a Host-side tool in
`@forwork/tool-office`, beside the existing six tools. It reads the file with
the OfficeExchange service's path-based read,
`ctx.officeExchange.read(path, signal)` → `ExchangeReadResult`
(`packages/document/office-exchange/src/service.ts:38`,
`src/provider/index.ts:93-119`). The tool reaches it through the runtime seam:
`DocumentToolRuntime.exchange` (`packages/document/tool-office/src/runtime.ts:136-145`)
is widened with a `read` member, and the port type is renamed
`OfficeExchangePort` (its only definition and use are in `runtime.ts`;
`runtimeOf` binds it at `src/index.ts:476-478`).

**Rationale**:

- The tool runtime deliberately separates raw services into small ports; the
  creation path already receives `exchange.write` this way, so `exchange.read`
  is the same seam in the opposite direction.
- The tool must not read through `runtime.documents`: that port's `read` is
  `OfficeDocumentRemote.read`, which calls `recordOpen` when the path is not
  already open (`packages/document/office-exchange/src/remote.ts:132-158`,
  `recordOpen` at 146 and 628-638). That open fact is exactly what FR-003
  forbids, so the raw exchange read is the only correct seam.
- `runtimeOf` already fetches `officeExchange` and throws when it is absent
  (`src/index.ts:458-461`), so the binding needs no new dependency injection.

**Alternatives considered**: (a) `runtime.documents.read` — rejected; it
records a document-open fact for unopened paths. (b) A Remote-level method —
rejected; same open-fact path plus client descriptor churn. (c) A separate
package — rejected; it would split the document tool family for no gain.
(d) Reading bytes through the filesystem port — rejected; the port exposes
`resolve`/`stat`/`writeBytes`/`processPath` but no byte read
(`src/runtime.ts:93-133`).

## D2. Formats and the read result envelope

**Decision**: Accept `.xlsx`, `.xlsm`, `.docx`, `.docm` (case-insensitive).
The tool classifies the extension itself before any read: legacy `.doc`/`.xls`
are refused with `unsupported-format` and a message naming `document_convert`;
`.ppt`/`.pptx`, unknown, and extension-less paths are refused as unsupported.
Only the four editable formats reach `exchange.read`.

The exchange result is consumed field by field (`src/snapshots.ts:33-48`):
`format`, `snapshot` (`{kind:'workbook'|'document'}`), `unsupported`
(`UnsupportedFeature {kind, detail?}`, `src/types.ts:31-48`), and optional
`preserved` (`PreservedConstructKind`, `src/types.ts:55-74`). The tool reports
the construct **class names** only — unique `kind` strings in ascending order —
because the spec asks for classes, not per-occurrence detail. The exchange
already sorts `preserved` (`src/provider/index.ts:104`); the tool normalizes
both lists so repeated reads stay identical.

**Rationale**: The editable set is exactly these four formats (constitution,
Technology Constraints). `UnitSnapshot` has only workbook and document kinds
(`src/snapshots.ts:18-30`), so presentation formats cannot be represented, and
legacy files must be converted first by the existing `document_convert` tool
(FR-008). The exchange selects its reader by extension and does not sniff
content (`src/format.ts:13-30`), which sets the refusal semantics in D6.

**Alternatives considered**: letting the exchange classify and translate its
messages — rejected; the tool's message must name `document_convert` and list
supported formats, which is model-facing policy. Adding a presentation read
path — rejected; no snapshot kind exists.

## D3. Path confinement, stat checks, and the byte cap

**Decision**: Resolve the path with the same helper the creation and export
tools use (`confineToolPath`, `src/documents.ts:71-73`, backed by
`confinePath`/`assertWithinRoots` at 60-62). Then observe it through the
filesystem port before reading (`DocumentFileSystemPort.stat` →
`FsInfo | undefined`, `src/runtime.ts:102-108`; `FsInfo` is
`{version, type: 'file'|'directory'|'other', size?}`,
`packages/fs/fs/src/types.ts:76-83`):

1. confinement failure (`OfficeExchangeError('out-of-scope')`) → `out-of-scope`;
2. `stat` returns `undefined` → `document-missing`;
3. `type !== 'file'` → `invalid-request` (directory or special file);
4. `size > maxReadBytes` → `bound-exceeded`, before `exchange.read` runs.

The result's `bytes` is the observed `size`; when the backend reports none it is
`0` and the exchange's own cap still bounds parsing. A small exported helper
(`reportedSize(info)`) keeps that fallback branch directly testable.

**Rationale**: Stat-before-read matches `document_create`'s existence check
(`src/create.ts:121`) and `document_export_pdf`'s source check
(`src/export.ts:89-91`), gives stable refusals, and refuses an oversized file
before parsing (FR-008, SC-004). The exchange itself reads the whole file and
only then asserts its byte cap (`src/provider/index.ts:274-283`,
`src/detect.ts:255-262`), throwing `too-large`; the tool's stat must precede it.

**Alternatives considered**: relying on the exchange's cap alone — rejected;
it fires after the read and names no tool-level setting. A separate byte
constant — rejected as a second tunable (D5).

## D4. Summary shaping stays in the tool

**Decision**: Add pure shaping helpers in
`packages/document/tool-office/src/read-saved.ts` over the native
`UnitSnapshot`:

- Workbook: sheet order from `sheetOrder`, names from `sheets[id].name`
  (`IWorkbookData`, `@univerjs/core` typedefs). Iterate `cellData` rows then
  columns in ascending order, mirroring the live summarizer's traversal
  (`src/summary.ts:114-156`, `159-182`). A cell is non-empty iff it carries
  `v !== undefined` or `f !== undefined`; count every non-empty cell for
  `totalCells`, collect up to the effective cap.
- Cell entries: `{sheet, row, column}` plus exactly one of `value` (when no
  formula) or `formula` (whenever `f` is a string). This differs deliberately
  from the live summary, which can emit `value` and `formula` together
  (`src/summary.ts:130,137`); the saved-read contract keeps the pair exclusive.
- Document: paragraphs from `body.paragraphs[].startIndex` slices when present,
  otherwise `dataStream` split on `\r`/`\n` with the trailing terminator
  dropped, following `src/summary.ts:185-197,200-237`. Empty paragraphs count.
- `truncated` is `true` exactly when the returned list is shorter than the
  reported total.

**Rationale**: The live summarizer cannot be reused directly: it accepts the
wire `OfficeDocumentSnapshot` (`{kind, data: JsonValue}`,
`packages/document/office-exchange/src/types.ts:147-159`), not the native
`UnitSnapshot`, and its output shape and caps differ. Keeping the shaping in
the tool avoids widening the exchange service surface and keeps the helpers
pure and testable.

**Alternatives considered**: adding `summarize(snapshot)` to
`office-exchange` — rejected; no other consumer, and it would encode
model-facing output policy there. Streaming summaries from the providers —
rejected; the read already returns a full snapshot, bounded by the byte cap.

## D5. Caps and per-call overrides

**Decision**: The plugin Config gains `maxReadCells`, `maxReadParagraphs`, and
`maxReadBytes`, defaulting to 200, 200, and 26,214,400. `maxReadCells` mirrors
the live read's `summaryCells` default (`src/index.ts:62`); the paragraph
default has no live precedent and is documented as the saved-read policy; the
byte default equals the exchange's `maxFileBytes` (25 MiB,
`packages/document/office-exchange/src/config.ts:24-26`) and the tool's
existing `maxCreateBytes` default. `resolveToolConfig` follows its existing
pattern: repeat the default, validate a positive safe integer, throw otherwise
(`src/index.ts:497-511`). `DocumentToolConfig` gains the three readonly fields
(`src/runtime.ts:195-202`).

A per-call `maxCells`/`maxParagraphs` must be a positive safe integer no greater
than its deployment cap; anything else is `invalid-request`. The byte cap has
no per-call override.

**Rationale**: FR-011 requires configuration with documented defaults, and the
spec's request entity allows per-call overrides. Bounding overrides by the
deployment value keeps the trust boundary with the deployment, not the model.

**Alternatives considered**: allowing overrides above the deployment cap —
rejected; a model-supplied number must not defeat the deployment's bound. No
overrides at all — rejected; the spec's request entity includes them.

## D6. Refusals use a dedicated mapping, not the shared one

**Decision**: Add `malformed-document` to `OfficeToolErrorCode`
(`src/errors.ts:17-33`, which also already carries `unsupported-format` from
feature 004). Map exchange failures with a small dedicated table keyed by
`OfficeExchangeErrorCode`, gated by `instanceof OfficeExchangeError`:

| Exchange code | Tool code |
|---|---|
| `conversion-failed` | `malformed-document` |
| `too-large` | `bound-exceeded` |
| `unsupported-format` | `unsupported-format` |
| `unsupported-feature` | `unsupported-feature` |
| `not-implemented` | `unavailable` |
| `out-of-scope` | `out-of-scope` |

Non-`OfficeExchangeError` rejections are rethrown so cancellation semantics
(caller abort reason) pass through unchanged; a pre-aborted-signal test covers
that path. Filesystem stat failures use the existing `mapFsFailure`
(`src/errors.ts:151-169`): sandbox/permission denials become `out-of-scope`.

**Rationale**: The shared `mapFailure` (`src/errors.ts:100-139`) maps
exchange `conversion-failed` to `conversion-failed` and exchange
`unsupported-format` to `unsupported-feature`; both are wrong for a saved read
whose contract reserves `malformed-document` for unparseable content
(including a package whose content does not match its extension — the exchange
detects that only by failing to parse:
`src/provider/xlsx.ts:682-687`, `src/provider/docx.ts:851-854`, malformed
archives at `src/detect.ts:394-424`). A static table has no uncovered branches.

**Alternatives considered**: reusing `mapFailure` and rewriting its output —
rejected; it would either change the six existing tools or add a second
mapping layer with dead branches. One code per format — rejected as noise.

## D7. Logging and non-destructiveness

**Decision**: No new Session event. The executor layer records `tool/call` and
`tool/result` when the agent loop supplies its log coordinate
(`packages/core/tools/src/executor.ts:44-47`,
`packages/core/tools/src/batch.ts:243-272`,
`packages/core/agent-loop/src/agent.ts:589-594`); the tool registration loop is
plain (`src/index.ts:448`), so the seventh tool is logged by the same entry.
The tool never calls a write seam, never dispatches a live command, and never
touches the `document` projection; by bypassing the Remote read (D1) it cannot
record an open fact. Tests assert the command log and the Session's document
events stay empty and the source bytes hash identically before and after.

**Rationale**: Constitution III defines document lifecycle facts as
open/edit/close; a saved read creates none. The raw exchange read performs no
writes (`src/provider/index.ts:93-119`).

**Alternatives considered**: a `document/read-saved` Session fact — rejected;
no projection consumer and vocabulary churn.

## D8. Tests and fixtures

**Decision**: Add `packages/document/tool-office/tests/read-saved.spec.ts` on
the existing package harness (`tests/harness.ts:167-232`: real temp workspace,
`LocalFileSystem`, `LocalOfficeExchange`, `ToolOffice` with config, test agent).
It builds small fixtures through the creation builders plus `exchange.write`,
copies the exchange's committed fixtures for the macro and legacy cases
(`copy()` pulls from `packages/document/office-exchange/tests/fixtures/`,
which contains `roundtrip.xlsx`, `roundtrip.docx`, `macro.xlsm`, `macro.docm`,
`legacy.xls`, `preserve-*`, `unsupported-*`), and writes garbage bytes for the
malformed case.

Coverage list: two-sheet 1,000-cell workbook with values and formulas; a
truncating lowered cap that keeps true totals; 50-paragraph document; empty
sheet; empty document; macro formats reading like their plain siblings with the
macro class in `preserved`; every refusal (missing, out-of-scope, legacy,
pptx, unknown, directory, malformed, oversized, bad cap override); pre-aborted
signal rethrow; repeat-read identity; command log and document events empty;
byte hash unchanged; the six existing tool definitions byte-identical; the
`reportedSize` fallback helper both ways.

**Rationale**: Building fixtures through the product's own writer proves the
read against the file shape the product produces; committed fixtures cover
macro containers the writer does not emit.

**Alternatives considered**: hand-authored OOXML packages — rejected as brittle;
copying the creation harness — rejected; the package harness exists.

## D9. Documentation

**Decision**: Update `docs/subsystems/office-editing.md` (+`.zh.md`) and the
`packages/document/tool-office/README.md` trio for seven tools; update the
tool-office catalog notes in `scripts/gen-tool-catalog.ts:478-480` (its
`requires` currently mentions creation only) and regenerate
`docs/tool-catalog.md` through `corepack pnpm run doc-sync`
(`verify-tool-catalog` in `package.json:184` checks drift).

**Rationale**: The catalog is generated from live definitions and the
manifest supplies its prose; subsystem and README pages are the human-facing
contract.

**Alternatives considered**: hand-editing the catalog — rejected; the check
detects drift.

## D10. Surface changes this feature makes

- `src/runtime.ts`: `OfficeWritePort` → `OfficeExchangePort` with `read`;
  `DocumentToolConfig` and any port stubs gain nothing else.
- `src/index.ts`: Config schema and `resolveToolConfig` gain the three read
  caps; the registration list gains the seventh definition.
- `tests/document-tools.spec.ts`: the registration test (line 1197, name list
  1214-1219) moves to seven tools; the resolved-defaults test (line 1264)
  expects the three new fields.
- No change to `packages/document/office-exchange`.

## Resolved open questions

- Byte cap placement: tool-side stat before `exchange.read` (D3).
- Per-call cap semantics: lowering only, bounded by deployment values (D5).
- Presentation and legacy formats: refused by the tool before reading (D2).
- Content/extension mismatch: parse failure → `malformed-document` (D2, D6).
- Directory or special file: `invalid-request` (D3).
- Empty workbook/document: valid with zero totals (D4).
- Repeated reads: deterministic and identical while the file is unchanged
  (D2, D4).