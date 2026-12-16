---
name: forwork-trim-cot-leakage
description: Use when auditing or fixing prose that reads like a leaked reasoning transcript — dead design-session citations such as (decision N) or §N of uncommitted drafts; change narration such as "used to", "no longer", "this cut"; stack or review vantage ("a later PR", "rejected in review"); reviewer-addressed justifications; control-flow narration; or hedged planning residue in comments, JSDoc, or docs.
---

# Trimming chain-of-thought leakage

Chain-of-thought leakage is prose written from the authoring session's vantage instead of the repository's: it cites artifacts only that session saw, narrates the diff instead of current state, or argues with a reviewer. Never delete a passage without keeping its factual clauses—restate surviving facts from `HEAD`, then drop the surrounding transcript. Delete pure residue (audit codes, control-flow narration) outright. See [forwork-prose-standard](../forwork-prose-standard/SKILL.md) for the complete-proposition rule. It is guidance, not a script.

## The one test

For every suspect passage ask: **could a reader at `HEAD`, with no access to any session transcript, PR thread, or uncommitted draft, resolve every reference and verify every claim?** If no, restate the surviving facts from the repository's vantage and delete the rest. If yes, also check whether a current-state doc (README, guide, JSDoc) is carrying change narration that belongs in git history instead.

## Taxonomy

1. **Dead design-session citations** — `(decision 7)`, `(audit C2)`, `design §4.7`, phase labels (`T4`, `W3`, `P-I`), "the design ledger". If a committed owner exists, link it by path; otherwise drop the citation and keep the standalone fact.
2. **PR and stack vantage** — "a later PR", "this PR adds", "the previous commit". State the shipped behavior or extension point; move deferred work to a `TODO` marker or an issue reference.
3. **Change narration and version stamps** — "used to", "no longer", "the old X", "v1", "this cut", "today", "now" contrasting with a past state. State current behavior; phrase a fixed regression as a present-tense counterfactual ("without X, Y happens").
4. **Review narration** — "Rejected in review:", "the reviewer confirmed", draft ordinals ("v5"), round attributions. Keep the surviving decision and rationale as plain fact.
5. **Reviewer-addressed justification** — "the cast is safe — it simply…", "this is correct because…". State the invariant that makes the code safe, or delete the comment if code already shows it.
6. **Restatement and derivation transcripts** — control-flow narration ("first we X, then we Y"), test walkthroughs, proofs of obvious branches. Keep only non-obvious invariants.
7. **Hedges and planning residue** — "probably fine for now", "should be enough", unmarked deferrals. Convert to `TODO`/`FIXME` or state the actual bound; delete the hedge.
8. **Authoring-language slips** — untranslated working-language fragments mixed into prose of another language. Translate or delete.

## What is not leakage

Keep these intact (see [references/examples.md](references/examples.md) for calibration):

- **Issue references** (`#1470`, `TODO(name):`) and references to committed specs under `specs/`.
- **Suppression justifications** (`oxlint-disable … -- reason`, coverage-ignore reasons, empty-catch explanations).
- **Counterfactual-present regression pins** ("without X, Y happens").
- **Measured bounds** ("(measured: 512 nests ≈ 0.15s)").
- **Runtime old/new states** ("the old connection drains before the new one accepts").
- **External or committed section references** (RFC 9110 §10.1.5, committed docs that own their section numbering).

## Workflow

1. Follow [forwork-prose-standard](../forwork-prose-standard/SKILL.md) exclusions: require an explicit scope and never touch `vendor/`. Treat snapshots and fixtures as derivatives—edit the owning source first.
2. Audit read-only first using [references/recall-batteries.md](references/recall-batteries.md) (with `--hidden` when scanning `.agents/`), calibrate hits semantically, and read dense prose blocks without relying solely on regexes.
3. Fix owner-first: update source JSDoc/templates before generated outputs; for model- or user-visible strings, change wording only alongside owning behavior evidence. Check [overcorrection traps](references/examples.md#overcorrection-traps) before deleting text.
4. Verify: confirm every remaining citation resolves at `HEAD`, re-run the recall probes, and run the relevant checks (`pnpm run test:docs` / `pnpm run doc-sync` for docs, `git diff --check`, and owning tests for edited code).
