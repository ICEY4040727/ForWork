# Implementation Plan: Document Production

**Branch**: `claude/busy-payne-034581` | **Date**: 2026-11-29 | **Spec**: [spec.md](./spec.md)

**Input**: Feature specification from `specs/004-document-production/spec.md`

**Note**: This template is filled in by the `/speckit.plan` command; its definition describes the execution workflow.

## Summary

Add two model-facing tools to the existing document tool family in
`@forwork/tool-office`. `document_create` validates a compact content payload,
builds a minimal Univer snapshot in a new `office-exchange` builder module,
regenerates OOXML bytes through the source-less
`ctx.officeExchange.write(snapshot, format)` seam, and persists them via `ctx.fs`
with an unconditional `createIfAbsent` write guard, so it can never overwrite.
`document_export_pdf` renders a workspace Office file (OOXML plus legacy
`.doc`/`.xls`/`.ppt`) with
`ctx.officeToPdf.render(scope, path, 'foreground', signal)` and saves the
returned PDF beside the source or at an explicit destination, version-guarding
an explicitly requested overwrite. Both tools confine paths to the Session
workspace, leave every refusal byte-neutral, and are logged by the existing tool
events plus the turn's workspace change record — no new Session event type and
no new Remote surface. The four existing document tools and their schemas remain
unchanged.

## Technical Context

**Language/Version**: TypeScript (strict, ESM) on Node ≥24.9; workspace package
manager pnpm 11.28.5 via `corepack pnpm`.

**Primary Dependencies**: `@forwork/cordis` (DI, effects, waterfall events),
`schemastery` (tool config), `@forwork/office-exchange` (`UnitSnapshot`,
`OfficeExchange.write`), `@forwork/fs` (`FsTarget`, `writeBytes`, write intents),
`@forwork/office-to-pdf` (`ctx.officeToPdf.render`), `@forwork/session-document`
(session/workspace scope and the existing document ports).

**Storage**: Workspace files on disk written through the fs seam. No new
persistent store; the Session log records `tool/call`/`tool/result` events and
the per-turn workspace change list produced by the `fs/write-intent` capture.
The `document` projection is untouched.

**Testing**: vitest with the LocalFileSystem and document harnesses and
tool-testkit; per-file 100% statements/branches/functions/lines
(`vitest.config.ts:429-436`); repository typecheck gates, oxlint, doc-sync.

**Target Platform**: Local-first ForWork desktop (the web-app composition, which
mounts `office-to-pdf`) and the headless base bundle (no PDF service; export
refuses `unavailable` there).

**Project Type**: pnpm monorepo of TypeScript ESM library packages and Cordis
Host plugins.

**Performance Goals**: Creating a two-sheet, 1,000-cell workbook or a
50-paragraph document fits in one tool call with no perceptible delay; export is
bounded by the PDF provider's conversion deadline (default 60 s) and output cap
(default 100 MiB).

**Constraints**: Offline only; every path confined to the Session workspace;
creation never overwrites; export never modifies the source and leaves no
partial destination; the existing four tools keep byte-identical behavior and
schemas; all bounds are deployment-configurable (no hardcoded tunables).

**Scale/Scope**: Two new tools, one new builder module in `office-exchange`,
four touched/added source files in `tool-office`, three new/updated test suites,
and documentation updates (subsystem pages, package README trio, generated tool
catalog).

## Constitution Check

*GATE: Must pass before Phase 0 research. Re-check after Phase 1 design.*

| # | Principle | Gate | Verdict |
|---|-----------|------|---------|
| I | Identity and forwork scope | Work stays inside the forwork product and its existing packages. | **PASS** — changes live in `packages/document/*` and docs; no new product surface. |
| II | Offline, local-first | No network, no cloud account, no upload. | **PASS** — serialization is in-process; PDF rendering uses the local engine (research D6). |
| III | Documents first-class; model-visible ⟺ logged; open set survives restart | Every model-visible action leaves a durable, attributable record; the open-document set is unchanged. | **PASS** — `tool/call`/`tool/result` plus the turn's workspace change record (research D5); no `document/*` fact is minted; FR-020 holds because no tab opens. |
| IV | Lossless, non-destructive, version-guarded, attributable writes | No silent overwrite; guard every replacing write. | **PASS** — creation is `createIfAbsent` only; export never writes the source; explicit overwrite is `replaceIfVersion` (research D4). |
| V | Additive before destructive | Prefer new capability over changing existing behavior. | **PASS** — two additive tools; the existing four definitions and schemas are untouched (FR-019). |
| VI | Evidence over claims | Acceptance proven by tests, not assertions. | **PASS** — byte-unchanged and fault-injection assertions are specified in research D9 and gate the tasks. |
| VII | License hygiene | No unlicensed or upstream-copied code. | **PASS** — only workspace packages already shipped are used; no upstream code is imported. |
| VIII | Selective upstream follow | No gratuitous divergence from upstream seams. | **PASS** — reuses the existing snapshot, writer, and render seams exactly as designed. |

*Post-design re-check (Phase 1 complete): all gates still pass; Complexity
Tracking has no entries.*

## Project Structure

### Documentation (this feature)

```text
specs/004-document-production/
├── plan.md              # This file (/speckit.plan command output)
├── research.md          # Phase 0 output (/speckit.plan command)
├── data-model.md        # Phase 1 output (/speckit.plan command)
├── quickstart.md        # Phase 1 output (/speckit.plan command)
├── contracts/
│   ├── document-create.tool.md
│   └── document-export-pdf.tool.md
├── checklists/
│   └── requirements.md
└── tasks.md             # Phase 2 output (/speckit.tasks command - NOT created by /speckit.plan)
```

### Source Code (repository root)

```text
packages/document/office-exchange/
├── src/create.ts                  # NEW: payload validation, snapshot builders, SnapshotBuildError
├── src/index.ts                   # export the new builders and error
└── tests/create.spec.ts           # NEW: validation matrix + build→write→read round-trip

packages/document/tool-office/
├── src/create.ts                  # NEW: document_create capability
├── src/export.ts                  # NEW: document_export_pdf capability
├── src/runtime.ts                 # extended: fs port, exchange write, renderPdf, exec actor
├── src/errors.ts                  # extended: destination-exists, unsupported-format,
│                                  #   source-changed, output-too-large, unavailable,
│                                  #   write-failed + mappings
├── src/index.ts                   # extended: inject fs, Config.maxCreateBytes,
│                                  #   two tool registrations, six-tool documentation
├── src/documents.ts               # reused: confineToolPath and shared helpers
├── package.json                   # extended: peer+dev @forwork/fs, @forwork/office-to-pdf
└── tests/
    ├── create.spec.ts             # NEW
    ├── export.spec.ts             # NEW
    └── harness.ts                 # extended: fake render port, fs wiring

docs/subsystems/office-editing.md (+ .zh.md)   # tool list 4 → 6
docs/subsystems/office-to-pdf.md               # first model-facing consumer documented
packages/document/tool-office/README.md (+ .zh.md, .i18n.yaml)  # six tools
docs/tool-catalog.md                            # regenerated via doc-sync
```

**Structure Decision**: Extend the two existing document packages; no new
package and no new Remote method. Snapshot-shape knowledge lives beside the
writers it must track (`office-exchange`), while authorization, persistence, and
tool registration stay in the existing `tool-office` Host plugin. Tests stay
colocated with each package per repository convention.

## Complexity Tracking

> No Constitution Check violations; no entries.

Nothing raises architectural complexity: the feature adds two tool definitions,
one pure builder module, and reuses the existing exchange, fs, and PDF seams.