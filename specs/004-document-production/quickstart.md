# Quickstart: Document Production

**Feature**: 004-document-production | **Plan**: [plan.md](./plan.md) |
**Contracts**: [document-create](contracts/document-create.tool.md),
[document-export-pdf](contracts/document-export-pdf.tool.md)

## Prerequisites

- Node ≥24.9 and pnpm through `corepack pnpm`, run from the repository root of
  this worktree.
- Dependencies installed (`corepack pnpm install` only if the worktree is
  fresh). No network access is required; PDF tests use a fake render port, and
  real rendering remains covered by the `office-to-pdf` package suite.

## Focused verification

1. Snapshot builders:
   `corepack pnpm exec vitest run packages/document/office-exchange/tests/create.spec.ts`
   Expected: validation matrix passes (duplicate names/coordinates, coordinate
   bounds, control characters, payload/extension mismatch); a build → `write` →
   `read` round-trip returns the requested sheets, cells, formulas, and
   paragraph order.
2. Creation tool:
   `corepack pnpm exec vitest run packages/document/tool-office/tests/create.spec.ts`
   Expected: success path reports path/format/bytes and the file re-reads;
   `destination-exists` leaves bytes unchanged (including the simulated race);
   `out-of-scope`, `unsupported-format`, and `invalid-request` write nothing;
   the byte cap refuses oversized output before writing.
3. Export tool:
   `corepack pnpm exec vitest run packages/document/tool-office/tests/export.spec.ts`
   Expected: default and explicit destinations; overwrite refusal and explicit
   overwrite; every render-failure reason maps to its contract code; missing
   fonts surface; the source bytes hash is unchanged in every case.
4. Regression of the existing document tools:
   `corepack pnpm exec vitest run packages/document/tool-office/tests`
   Expected: the full package suite stays green; the four existing tool schemas
   are unchanged.
5. Static gates:
   `corepack pnpm run typecheck`
   `corepack pnpm run lint`
   Expected: no errors, no new warnings.
6. Documentation sync:
   `corepack pnpm run doc-sync`
   Expected: regenerates `docs/tool-catalog.md` with the two new tools; no other
   unexplained diff (subsystem pages and the package README trio are edited by
   hand as part of the feature).

## Manual end-to-end (desktop)

1. Start the app per the repository run guide (the web-app composition mounts
   `office-to-pdf`).
2. Ask the agent to create `reports/q3-revenue.xlsx` with sheets `Revenue` and
   `Costs`, a few values, and a formula — then verify the file exists in the
   Session workspace, opens in the editor, and shows exactly that content
   (US1 scenarios 1 and 7).
3. Ask for a short memo as `.docx` with three paragraphs; verify order and
   content (US1 scenario 2).
4. Ask to export `reports/q3-revenue.xlsx` to PDF; verify `reports/q3-revenue.pdf`
   appears and opens. Export again without overwrite → `destination-exists`;
   export with overwrite → replaced (US2 scenarios 1–4).
5. Restart the app and confirm the session record still shows the tool calls and
   the turn's workspace change list (SC-004).

## Acceptance mapping

| Spec area | Automated coverage |
|---|---|
| US1 scenarios 1–2 | builders round-trip + creation tool success tests |
| US1 scenarios 3–6, 8 | creation refusal tests (byte-unchanged assertions, race test) |
| US1 scenarios 7, 9 | creation result/logging assertions; manual editor check step 2 |
| US2 scenarios 1–5, 10 | export success/refusal tests (source hash assertions) |
| US2 scenarios 6–9 | export failure-mapping tests (fault injection on the render port) |
| SC-001 | creation performance scenario in the tool test (2 sheets, 1,000 cells; 50 paragraphs) |
| SC-002/003/006 | refusal and hash assertions across both suites |
| SC-004 | Session harness assertion on tool events + workspace change capture |
| SC-007 | export test with `missingFonts` populated |