# Implementation Plan: Saved Document Reading

**Branch**: `005-read-saved-documents` | **Date**: 2026-11-29 | **Spec**: [spec.md](./spec.md)

**Input**: Feature specification from `specs/005-read-saved-documents/spec.md`

## Summary

Add a seventh model-facing tool, `document_read_saved`, to `@forwork/tool-office`.
It reads a saved `.xlsx`, `.xlsm`, `.docx`, or `.docm` file by workspace path
through the existing OfficeExchange path-based read, shapes the resulting unit
snapshot into a bounded summary (sheet names and cells with value or formula;
paragraph text in order), reports the source's unsupported and preserved
construct classes, and refuses missing, out-of-scope, unsupported, malformed,
and oversized inputs with stable codes. The read never opens an editor tab,
never changes the open-document set, and never writes the source file. The six
existing tool definitions and their input schemas stay unchanged.

## Technical Context

**Language/Version**: TypeScript strict, ESM only; Node >= 24.9; pnpm via
`corepack pnpm`.

**Primary Dependencies**: Cordis DI (`@forwork/cordis`), `@forwork/tool-office`,
`@forwork/office-exchange`, `@forwork/fs-local`, `@forwork/session`. No new
third-party dependency. The saved read calls the exchange's path-based read
through the tool runtime's exchange port, which this feature widens with a
`read` member; the exchange's Remote read is not used because it records a
document-open fact for an unopened path, which FR-003 forbids.

**Storage**: Local filesystem only; the Session workspace is the confinement
root. No database, no network service.

**Testing**: Vitest v8, per-file 100% statements/branches/functions/lines;
tool-testkit harness for plugin compositions; real fixtures for the four
editable formats, generated through the product's own writer plus the
exchange's committed macro and legacy files.

**Target Platform**: Windows and macOS Electron desktop; tests run on win32 in
this worktree.

**Project Type**: pnpm monorepo of Cordis plugin packages; this feature extends
one existing plugin package.

**Performance Goals**: One call returns a 1,000-cell workbook summary and a
50-paragraph document summary (SC-001); every read is bounded by the configured
cell, paragraph, and byte caps, and an oversized file is refused before parsing.

**Constraints**: Local-first and offline; model-visible implies logged; caps are
configuration with documented defaults, never hardcoded at the call site; the
six existing tool schemas are byte-stable; the generated tool catalog moves from
six to seven tools.

**Scale/Scope**: One new tool definition, one implementation module, small edits
to the runtime port, plugin Config, and two test files, plus contract
documentation, catalog and subsystem doc updates. No new package.

## Constitution Check

*GATE: Must pass before Phase 0 research. Re-check after Phase 1 design.*

| Principle | Gate | Assessment |
|---|---|---|
| I. Independent Identity | No new package scope or brand surface; generated catalog and docs stay `@forwork`/`forwork`. | Pass — no new packages, no identity surfaces. |
| II. Offline, Local-First | The tool reads local files only; no network or cloud dependency. | Pass — reads go through the local filesystem and exchange seams. |
| III. Documents First-Class | The read must not create document state, open a tab, or mutate the open-document set; the invocation is logged. | Pass — the raw exchange read is used instead of the Remote read, which would record an open fact; the executor logs the call. |
| IV. Lossless, Non-Destructive | Source bytes are untouched; unsupported and preserved classes are reported so the agent can warn before a later edit. | Pass — no write path is invoked; byte-identity is asserted in tests. |
| V. Incremental, Reversible | Additive tool beside the existing six; no destructive step. | Pass — additive only; the port gains a member and keeps its existing one. |
| VI. Evidence Over Claims | Behavior tests, refusal tests, and the per-file coverage gate accompany the tool; the ladder is recorded. | Pass — tasks include tests as required work. |
| VII. License and Dependency Hygiene | No dependency additions. | Pass — reuse of existing packages only. |
| VIII. Selective Upstream Follow | No upstream synchronization in this feature. | Pass — no vendored or upstream files touched. |
| Development Workflow | Constitution → spec → plan → tasks → implementation; tests accompany behavior. | Pass — the specification precedes this plan in the feature branch history. |

No violations. Complexity Tracking stays empty.

## Project Structure

### Documentation (this feature)

```text
specs/005-read-saved-documents/
├── plan.md              # This file
├── research.md          # Phase 0 output: seam decisions
├── data-model.md        # Phase 1 output: request/result entities
├── quickstart.md        # Phase 1 output: validation guide
├── contracts/
│   └── document-read-saved.tool.md   # Tool input/result/refusal contract
└── tasks.md             # Phase 2 output (/speckit.tasks)
```

### Source Code (repository root)

```text
packages/document/tool-office/
├── src/
│   ├── index.ts         # Config schema, defaults, tool registration (edited)
│   ├── runtime.ts       # Exchange port gains read; read caps on the config (edited)
│   ├── read-saved.ts    # New tool definition and summary shaping
│   └── ...              # Existing tool modules, unchanged
├── tests/
│   ├── read-saved.spec.ts      # New behavior, refusal, non-destructive tests
│   └── document-tools.spec.ts  # Registration and defaults move six → seven (edited)
docs/
├── tool-catalog.md      # Regenerated from definitions
└── subsystems/office-editing.md (+ .zh.md)   # Seven tools described
scripts/
└── gen-tool-catalog.ts  # Tool-office catalog notes mention saved reads (edited)
```

**Structure Decision**: Extend the existing `@forwork/tool-office` plugin with a
new tool module beside the existing create/export/read modules. The runtime
exchange port gains a `read` member bound to `ctx.officeExchange.read` (the
Remote read is bypassed because it records an open fact), and the deployment
config gains the three read caps. Tests live in the package's `tests/`
directory beside the existing suites so the per-file coverage gate sees them in
the same package run.

## Complexity Tracking

> No Constitution Check violations. This section is intentionally empty.