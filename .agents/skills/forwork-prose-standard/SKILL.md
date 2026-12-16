---
name: forwork-prose-standard
description: Use when writing, reviewing, restoring, or trimming prose in ForWork, including deciding where documentation or comments are required across Markdown, JSDoc, code and test comments, prompts, diagnostics, and CLI or UI strings.
---

# ForWork prose standard

Write concise, concrete prose that states what a caller or maintainer needs, and omit repetition, decoration, and code restatement. This skill covers editorial judgment and required coverage; use [forwork-doc](../forwork-doc/SKILL.md) for documentation placement and verification, and [forwork-trim-cot-leakage](../forwork-trim-cot-leakage/SKILL.md) for removing reasoning-transcript leakage. It is guidance, not a script.

Prefer exact technical nouns (rule, API, field set, type, validation, timing point, failure) over vague labels. Keep comments focused on non-obvious behavior or rationale that code and types cannot express.

## Scope and exclusions

- Require an explicit scope before auditing or bulk-editing; do not infer a repository-wide pass.
- Default to `automatic` mode (apply clear edits when asked to write/fix/trim; report findings without editing when asked to review). Enter `interactive` mode only when asked.
- Always exclude `vendor/` from review and edits (`--glob '!vendor/**'` for ripgrep, `:(exclude)vendor/**` for git), and do not follow symlinks into it.
- Treat generated catalogs, snapshots, and fixtures as derivatives: edit the owning source or scenario first, then regenerate derivatives.

## Preserve every factual clause

Before trimming a passage, identify its actor, action, condition, timing, ordering, modality (`must`, `may`, `never`), exceptions, ownership, side effects, and failure modes. Shorten prose only when every factual clause survives and clarity improves. Keep essential caller-visible facts local, and link to the owning document for extended rationale or architecture.

## Required coverage by location

Add or restore prose when code and types do not convey these facts; omit comments when code already makes them obvious:

- **Public JSDoc:** return distinctions, throws or rejections, side effects, ownership, timing, cancellation, and durability.
- **Internal comments:** invariants, race ordering, ownership, security checks, and surprising failure paths. Delete control-flow narration and restatement.
- **Module comments:** module role, key responsibilities, and non-obvious design choices.
- **Tests:** non-obvious test design (why a fixture, platform skip, or indirect assertion is needed). Delete walkthroughs.
- **Cookbooks and READMEs:** prerequisites, configuration, usage path, failures, limitations, and model-visible effects. See [adding a package](../../../docs/cookbook/adding-a-package.md) for package README conventions.
- **Skills and agent instructions:** guardrails, explicit scope limits, and links to source-of-truth docs.
- **Configuration comments:** access limits, load order, exceptions, and likely misuse.
- **Prompts and visible strings:** treat wording as behavior. Route client UI copy through typed locale dictionaries and pass localized props to Cordis-free primitives; check text, accessibility names, tooltips, placeholders, and format templates together, then run `pnpm run verify-client-ui-i18n`. English UI copy, including plugin `meta.title` and `meta.description`, uses sentence case: capitalize only the first word, proper nouns, and product names such as `Chrome DevTools`, `Git`, or `MCP` (`Git worktrees`, not `Git Worktrees`). Update the owning snapshot when model-visible text changes.
- **Diagnostics:** name the failing subject or path, violated rule, and next action when non-obvious.

## Workflow

1. Confirm scope, mode, and applicable `AGENTS.md` files (including [docs/AGENTS.md](../../../docs/AGENTS.md)).
2. Read the owning code or document before editing; consult [references/examples.md](references/examples.md) for calibration.
3. Classify candidates as keep, add, trim, restore, restructure, or defer. Apply only clear edits when authorized; do not manufacture edits to hit a deletion count.
4. Run the narrow relevant checks (`pnpm run test:docs`, `git diff --check`, and behavior tests or `verify-client-ui-i18n` for visible strings). Confirm the final diff touches no `vendor/` path.
5. Report inspected scope, changes, deliberate keeps, deferrals, and checks run.

## Borderline decisions

When two versions preserve every factual clause with a real trade-off, apply the clearer option in automatic mode and flag the trade-off without weakening any claim. In interactive mode, present two or three options with a recommendation and explain the difference.
