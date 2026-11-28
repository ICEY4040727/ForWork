# Research: Document Production

**Feature**: 004-document-production | **Date**: 2026-11-29

All NEEDS CLARIFICATION items from the specification are resolved below. Evidence
is cited as `path:line` inside the repository; the two investigation reports this
phase relied on were produced against this branch.

## D1. Placement: Host tools in `@forwork/tool-office`, no new Remote surface

**Decision**: Implement both capabilities as Host-side operations inside
`@forwork/tool-office`. `document_create` reads the snapshot builders and the
`ctx.officeExchange.write` seam; `document_export_pdf` calls
`ctx.officeToPdf.render` and writes through `ctx.fs`. No new `@Remote` method is
added to `OfficeDocumentRemote`.

**Rationale**:

- `OfficeExchange.write(snapshot, format, source?, signal?)` is the existing
  source-less regeneration path and returns bytes; the service never writes files
  (`packages/document/office-exchange/src/service.ts:53-58`,
  `packages/document/office-exchange/src/provider/index.ts:146-194`). The tool is
  the correct caller that persists those bytes.
- The model-facing write precedent is `@forwork/tool-fs`: resolve the path with
  `ctx.fs.resolve`, pass the sandbox policy, and write via `ctx.fs`. The tool
  layer owns authorization and persistence for tool-requested writes
  (`packages/fs/tool-fs/src/write.ts:112-132`).
- The Remote `save` path requires an `expectedVersion` obtained from a prior
  `read` (`packages/document/office-exchange/src/remote.ts:181-198`), so creation
  cannot reuse it. Adding a Remote `create`/`export` surface would regenerate the
  client descriptor for a capability no UI consumes, and would force
  `office-exchange` to import the PDF service for export.
- `office-to-pdf` is deliberately callable in-process without a Remote client
  (`packages/document/office-to-pdf/tests/remote.spec.ts` calls
  `ctx.officeToPdf.render` directly), so a Host tool is a supported consumer.

**Alternatives considered**:

- (a) New `create`/`exportPdf` methods on `OfficeDocumentRemote`: rejected for
  descriptor churn, an inverted `office-exchange → office-to-pdf` dependency, and
  because creation must not mint a document/open fact.
- (b) A dedicated `@forwork/tool-office-pdf` package: rejected; it would split the
  document tool family and complicate per-agent preset wiring for no gain.

## D2. Snapshot shapes and the builder module

**Decision**: Add `packages/document/office-exchange/src/create.ts` with pure
validation/builders exported from the package root:

- `buildWorkbookSnapshot(payload): UnitSnapshot` producing
  `{kind:'workbook', data:{id, name:'', appVersion:'', locale:'', styles:{},
  sheetOrder:[…], sheets:{[id]:{id, name, cellData}}}}`.
- `buildDocumentSnapshot(payload): UnitSnapshot` producing
  `{kind:'document', data:{id, documentStyle:{}, body:{dataStream:'…'}}}`.

Validation failures throw `SnapshotBuildError` (new, exported) with a stable
message; the tool maps it to `invalid-request`. The service-level writers read
only `sheetOrder`, `sheets[*].name`, `sheets[*].cellData` and, for documents,
`data.body?.dataStream`/`documentStyle`; a missing sheet throws
`conversion-failed`, `name ?? id` supplies a sheet name, and `cellData ?? {}`
(`packages/document/office-exchange/src/provider/xlsx.ts:1068-1108`,
`.../provider/docx.ts:933-956`). The minimal document is `{id, documentStyle:{}}`;
`documentStyle.textStyle` is dereferenced when styles are emitted
(`.../provider/docx.ts:6260-6274`). `paragraphs[].startIndex` must equal the
offset of that paragraph's `\r` (`.../provider/docx.ts:4827-4875`); plain text
needs no paragraph records.

**Payload mapping rules**:

- Workbook: one or more named sheets, unique names; cells addressed by A1
  coordinates; `cellData[row][column] = {v}` for a literal or `{f}` (writer
  strips a leading `=`, `packages/document/office-exchange/src/provider/xlsx.ts:2520-2526`)
  for a formula; exactly one of value/formula per cell; duplicate coordinates per
  sheet rejected.
- Coordinates: `^[A-Za-z]{1,3}[1-9][0-9]{0,6}$`, column ≤ 16,384, row ≤
  1,048,576. The provider does not validate coordinates and raw ExcelJS column
  errors escape outside the conversion-failed mapping
  (`packages/document/office-exchange/src/provider/xlsx.ts:1102-1123`), so the
  builder must refuse out-of-range coordinates as `invalid-request`.
- Document: ordered paragraph strings; each becomes `${text}\r`; the stream ends
  with `\n` (section terminator). A paragraph containing `\r`, `\n`, or `\x1A`
  is refused as `invalid-request` so the stream mapping stays unambiguous
  (`.../provider/docx.ts:25-32,179,4869-4872`).
- Empty paragraph list produces `dataStream:'\n'` — a valid empty document.
- At least one sheet is required; a zero-sheet workbook is refused (spec edge
  case). Cell-count bounds stay with the provider's `maxCells`, whose
  `too-large` error maps to `bound-exceeded` via the existing mapper
  (`packages/document/tool-office/src/errors.ts:121-122`).

**Rationale**: Snapshot shape knowledge belongs with the writers it must track;
both writers and `UnitSnapshot` live in `office-exchange`
(`packages/document/office-exchange/src/snapshots.ts:18-30`). A tool-local builder
would duplicate provider detail and drift when the parallel 003 branch extends
rich-text/formula preservation.

**Alternatives considered**: building the snapshot in `tool-office` (rejected:
duplication/drift); validating coordinates by letting ExcelJS throw (rejected:
raw `Error`, not a stable refusal, and outside the provider's try/catch).

## D3. Refusal taxonomy

**Decision**: Extend `OfficeToolErrorCode` with the codes the specification
names plus the deployment-level gap: `destination-exists`, `unsupported-format`,
`source-changed`, `output-too-large`, `unavailable`, `write-failed`. Existing
codes are reused: `out-of-scope`, `document-missing`, `invalid-request`,
`bound-exceeded`, `conversion-failed`, `timeout`, `conflict`.

Mapping table (write side):

- `createIfAbsent` on an existing target (`FS_NOT_OBSERVED`,
  `packages/fs/fs-local/src/index.ts:371-385`) → `destination-exists`.
- `replaceIfVersion` mismatch (`FS_STALE_VERSION`) → `conflict`.
- `FS_SANDBOX_DENIED`/`FS_PERMISSION_DENIED` → `out-of-scope`.
- `FS_NOT_FOUND`/`FS_NOT_DIRECTORY` → `invalid-request` (destination path became
  unusable).
- `FS_IO_ERROR` → `write-failed`.
- Generated output over the creation byte cap → `bound-exceeded`.

Export side (`packages/document/office-to-pdf/src/index.ts:177-231`):

- `RemoteError('workspace-file/not-found')` → `document-missing`.
- `RemoteError('document-render/failed', {reason})`: `unavailable` →
  `unavailable`; `unsupported-format` → `unsupported-format`;
  `source-changed` → `source-changed`; `input-too-large` → `bound-exceeded`;
  `output-too-large` → `output-too-large`; `invalid-document`/`invalid-output` →
  `conversion-failed`; `timeout` → `timeout`.
- `gateway/cancelled` is rethrown (the executor owns cancellation).
- Absent `ctx.officeToPdf` → `unavailable` with an actionable message.

## D4. Write semantics and the observation waterfall

**Decision**: Every write fires `ctx.waterfall('fs/write-intent', target, exec,
() => undefined)` with the real tool `exec` as actor, so
`workspace-changes` captures the target into the turn's change list
(`packages/deliverables/workspace-changes/src/index.ts:164-188`). The returned
intent is **not** used for the two capabilities; it needs stronger,
capability-specific semantics:

- Creation: always `{kind:'createIfAbsent'}`. A pre-write `ctx.fs.stat` gives the
  clear `destination-exists` refusal; `createIfAbsent` remains the race-safe
  authority (scenario 8: exactly one winner).
- Export without overwrite: `{kind:'createIfAbsent'}` after the same pre-check.
- Export with `overwrite:true`: `ctx.fs.stat` the destination; present →
  `{kind:'replaceIfVersion', version}` (constitution IV: version-guarded
  attributable write), absent → `{kind:'createIfAbsent'}`.

**Rationale**: `fs-observation-policy` occupies the single intent slot and
returns `createIfAbsent` for unseen/absent targets and `replaceIfVersion` for
observed ones (`packages/fs/fs-observation-policy/src/index.ts:61-71`). For
creation that policy answer can never be trusted to overwrite; for explicit
overwrite it can wrongly refuse an unobserved existing destination. The
waterfall therefore serves observation/capture only here, which is exactly what
`workspace-changes` consumes — it calls `next()`, captures the target, and
returns the intent unchanged.

**Alternatives considered**: using the waterfall result for both writes
(rejected: wrong semantics in the two edge cases above); skipping the waterfall
(rejected: creations/exports would be invisible to per-turn deliverables).

## D5. Logging: no new Session event type

**Decision**: Creation and export are recorded by the existing `tool/call`/
`tool/result` events plus the turn's workspace change record produced by the
`fs/write-intent` capture. No `document/create` fact is added; the specification
wording is amended accordingly (FR-008, US1 scenario 9, Key Entities).

**Rationale**:

- The `document` projection models the open-editor set (`order` + `documents`);
  FR-020 forbids altering it for a created but unopened file, so a
  `document/create` fact would have no projection consumer.
- Adding a Session event type regenerates `KNOWN_SESSION_EVENT_TYPES`, the
  persistence catalog, and the TypeScript/Python SDK expected outputs
  (`AGENTS.md:163-164`), and requires the persistence-change record — cost
  without behavior.
- `workspace-changes` already persists per-turn created/deleted/modified files
  (`packages/deliverables/workspace-changes/src/index.ts:145-168`), so the
  creation survives restart and is model-visible (SC-004), attributed to the
  turn through its recorder.

**Alternatives considered**: a full `document/create` lifecycle fact — rejected
for vocabulary cost and projection mismatch; spec 001's creation exclusion is
superseded by this feature regardless.

## D6. Export wiring

**Decision**: Resolve the source with `confineToolPath` (realpath confinement +
workspace root, `packages/document/tool-office/src/documents.ts:60-73`), verify
the extension against the converter's accepted set (case-insensitive;
`packages/document/office-to-pdf/src/index.ts:182-186`), then call
`ctx.officeToPdf.render(scope, sourcePath, 'foreground', signal)`. The returned
`data` is the complete PDF; write it through `ctx.fs` to the destination.
Destination defaults to the source's directory, same base name, `.pdf`.
`overwrite` defaults to false.

**Rationale**: `render` performs Session file authorization, source-version
guarding, and the conversion itself, returning `missingFonts` and `generation`
(`packages/document/office-to-pdf/src/index.ts:159-231`). Exporting the saved
bytes is inherent: `render` reads the file from disk (FR-016). The source is
never opened for writing.

**Destination rules**: explicit destination must end in `.pdf`
(case-insensitive) else `invalid-request`; its parent directory must already
exist (the tool stats it; fs-local would otherwise auto-create parents,
`packages/fs/fs-local/src/fsio.ts:660-711`) else `invalid-request`; both paths
are confined. No partial destination exists on any failure because conversion
returns bytes before any write begins, and the write itself is atomic
(`writeAtomic`).

## D7. Creation byte cap

**Decision**: Add `maxCreateBytes` to the tool-office `Config`
(default 26,214,400 bytes — the existing `maxFileBytes` deployment default of
office-exchange, `packages/document/office-exchange/src/config.ts:24-31`).
After the regeneration writer returns bytes, compare `bytes.byteLength`; over
the cap → `bound-exceeded` refusal before any write. Export output is already
bounded by the PDF provider (`maxOutputBytes`, default 100 MiB), whose
`output-too-large` maps to the same-named refusal.

**Rationale**: Neither writer enforces an output bound (only `maxCells`), and the
Remote's `maxBytes` guard applies only to `save`. The tool is the deployment
boundary for these new writes; the value is configuration, not a hardcoded
tunable.

## D8. Dependencies

**Decision**: `@forwork/tool-office` gains `@forwork/fs` and
`@forwork/office-to-pdf` as peer + dev workspace dependencies (type-only use;
like its existing `api-workspace-files` and `office-exchange` peers). No new
dependency is added to `office-exchange`.

**Rationale**: `FsTarget`/`FsError` types and the `Context['officeToPdf']`
interface merge require the packages at typecheck time; both are already mounted
by the shipping web-app composition (`packages/bundle/web-app/cordis.patch.yml:291`),
while the base bundle mounts only fs, so export refuses `unavailable` there by
design (registered in every composition for a deterministic tool catalog).

## D9. Testing strategy

- `office-exchange/tests/create.spec.ts`: builder validation matrix (duplicate
  names/coordinates, coordinate bounds, paragraph control characters, exclusivity
  of payloads) and a serialization round-trip: build → `write` → `read` →
  assert sheets/cells/formulas/paragraph order.
- `tool-office/tests/create.spec.ts`: real LocalFileSystem harness; success
  returns path/format/bytes and the file re-reads; `destination-exists`
  byte-unchanged (including the simulated race: target created after the stat);
  `out-of-scope`; `unsupported-format`; `invalid-request` variants; oversized
  output refused before write.
- `tool-office/tests/export.spec.ts`: fake render port; default and explicit
  destinations; overwrite refusal and explicit overwrite; missing source;
  unsupported extension; `document-missing`; each render failure reason mapping;
  missing fonts reported; source hash unchanged; destination parent missing;
  unavailable service.
- Existing four tools' suites stay green and unchanged.
- Per-file 100% coverage gates apply to every new/changed file
  (`vitest.config.ts:429-436`).

## D10. Documentation deliverables

- `docs/subsystems/office-editing.md` (+`.zh.md`): tool list grows to six; no
  change to the seven document facts.
- `docs/subsystems/office-to-pdf.md`: the claim "creates no model-facing tool or
  Session event" is replaced by the `document_export_pdf` consumer description
  (line 5, line 42; `README.md:84` where it states the same).
- `packages/document/tool-office/README.md` (+`.zh.md` + `.i18n.yaml`): six tools,
  creation/export behavior and refusals.
- `docs/tool-catalog.md` via `corepack pnpm run doc-sync` (generated; do not hand
  edit).
- `AGENTS.md` tool inventory, if it enumerates the four tools (implementation
  step verifies).
- Spec 001's deferred creation is superseded; this spec records it in
  Assumptions (no edit to spec 001 needed).

## Resolved open questions

- Zero-sheet workbook: refused as `invalid-request` (spec edge case; provider
  would otherwise accept and produce an unusable file).
- Row/column bounds: validated by the builder (Excel limits), not left to
  ExcelJS/provider.
- Output-size guard for source-less regeneration: owned by the tool via
  `maxCreateBytes` (D7), not added to the provider.
- Sidecar source state: builders emit sidecar-free snapshots only; creation never
  splices a source (`packages/document/office-exchange/src/provider/index.ts:161-181`).