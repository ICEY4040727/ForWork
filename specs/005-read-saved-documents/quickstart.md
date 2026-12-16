# Quickstart: Saved Document Reading

**Feature**: 005-read-saved-documents | **Plan**: [plan.md](./plan.md) |
**Contract**: [document-read-saved](contracts/document-read-saved.tool.md)

## Prerequisites

- Node ≥24.9 and pnpm through `corepack pnpm`, run from the repository root of
  this worktree.
- Dependencies already installed. No network access is required; fixtures are
  local OOXML files.

## Focused verification

1. Tool behavior:
   `corepack pnpm exec vitest run packages/document/tool-office/tests/read-saved.spec.ts`
   Expected: a two-sheet workbook reads back with sheet order, 1,000-cell
   totals, values and formulas, and bounded cells; a 50-paragraph document
   reads back in order; `.xlsm`/`.docm` read like their non-macro siblings with
   the macro class reported in `preserved`; a lowering cap sets `truncated`
   while totals stay true; every refusal code has its own test (including a
   malformed package and a directory) and leaves the source hash unchanged; the
   open-document set and editor tabs are unchanged.
2. Existing tools regression:
   `corepack pnpm exec vitest run packages/document/tool-office/tests`
   Expected: the full package suite stays green and the six existing tool
   definitions and input schemas are byte-identical.
3. Exchange seam regression:
   `corepack pnpm exec vitest run packages/document/office-exchange/tests`
   Expected: the read seam's existing behavior is unchanged.
4. Static gates:
   `corepack pnpm run typecheck`
   `corepack pnpm run lint`
   Expected: no errors or new warnings.
5. Documentation sync:
   `corepack pnpm run doc-sync`
   Expected: `docs/tool-catalog.md` lists seven document tools and the
   subsystem/README trios describe the saved read; no unexplained diff.
6. Coverage gate:
   `corepack pnpm run check:ci:coverage`
   Expected: every touched file at 100% per-file coverage; no partition fails.

## Manual end-to-end (desktop)

1. Start the app per the repository run guide.
2. Ask the agent to create `reports/q3-revenue.xlsx` (two sheets, a few values
   and a formula), then read it by path in the same turn — without opening it.
   Verify the summary matches the requested payload and no editor tab opened.
3. Open a `.docx` in the editor, then read a different saved `.docx` by path.
   Verify the read reports the saved file's paragraphs and the editor keeps the
   previously open document.
4. Read a legacy `.doc` path. Verify the refusal names `document_convert` and
   no file changed.

## Acceptance mapping

| Spec area | Automated coverage |
|---|---|
| US1 scenarios 1–2 | workbook/document success tests with real fixtures |
| US1 scenarios 3 | `.xlsm`/`.docm` macro-preserved tests |
| US1 scenarios 4–5 | truncation tests with true-total assertions |
| US1 scenarios 6–9 | refusal matrix (out-of-scope, missing, unsupported, legacy, oversized) |
| US1 scenarios 10–11 | byte-hash, open-set, and unsupported/preserved assertions |
| SC-001 | 1,000-cell and 50-paragraph success cases |
| SC-002/003 | byte-identical and refusal-code assertions |
| SC-004 | oversized refusal before parsing, message names the cap |
| SC-005 | open-document set and tab assertions |
| SC-006 | truncated marker and totals |
| SC-007 | existing-definition byte-identity check |