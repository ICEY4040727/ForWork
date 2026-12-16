---
name: forwork-doc
description: Create, update, or review ForWork Markdown documentation, package READMEs, and documentation website pages using one owner per fact, executed-operation fact-checking, clear user-to-developer detail, and repository validation (`test:docs`, `doc-sync`).
---

# ForWork documentation

Keep documentation accurate against the current checkout, easy to scan, and maintained at one owner per fact. Source code, tests, package READMEs, `docs/`, and Spec-Kit (`specs/`) each hold their own kind of truth. Apply repository `AGENTS.md` files and [docs/AGENTS.md](../../../docs/AGENTS.md) first.

## Workflow

1. Read the root `AGENTS.md`, [docs/AGENTS.md](../../../docs/AGENTS.md), and the target page alongside its owning code, tests, and `package.json`.
2. Place documentation at its nearest owner: keep package contracts in the package's `README.md`, cross-package guides and architecture under `docs/`, and product specs under `specs/`.
3. State the reader's starting state, observable outcome, common failure modes, and recovery path before deeper implementation notes.
4. Verify every operational claim against the current checkout (see below).
5. Run `pnpm run test:docs`, `pnpm run doc-sync`, and `git diff --check` after editing. Re-read the diff for accuracy and brevity.

## Fact-check against the checkout

Documentation describes how the repository behaves today. Verify commands and configuration instead of copying them from memory:

1. **Classify packages from `package.json` and entry points.** A package with `dsh.bundle.patch` is a bundle (installed with `forwork plugin --profile <name> add <package>`); a package exporting `apply` or a default service is a plugin mounted in `cordis.yml`; a plain module export is a library dependency with no profile install path.
2. **Run claimed operations.** Execute CLI commands, profile/patch snippets, and verification commands against the current checkout. Record observed output, warnings, and failure modes. If a step requires credentials or a network you do not have, state that explicitly instead of asserting the result.
3. **Remove unverified claims.** Do not invent flags, defaults, or outputs from neighboring READMEs. When revising older docs, compare against `origin/main` and reconcile stale statements against the code.

## Writing guidelines

- **Lead with what the subject does.** Open with reader-visible capability, when to use it, and main constraints rather than internal Cordis wiring.
- **Explain design, link details.** Developer sections explain architecture, ownership, and data flow at concept level and link source files instead of duplicating full API tables or JSDoc.
- **Current state only.** Describe how `HEAD` works today. Keep historical context or change records in git history, `specs/`, or [the retained Agent Notes](../../notes/README.md).
- **One owner per fact.** Link to the owning doc rather than copying rules across multiple files.

## Website publication

The documentation site is a projection of repository Markdown: [website/docs.ts](../../../website/docs.ts) lists published `docs/` entries, [scripts/project-doc-site.ts](../../../scripts/project-doc-site.ts) generates `website/.generated/`, and VitePress builds from it. Edit only canonical source files—never `website/.generated/`, `website/.cache/`, or `website/.dist/`. See [references/website-sync.md](references/website-sync.md) for manifest fields and preview steps.

## Related references

- [forwork-prose-standard](../forwork-prose-standard/SKILL.md) — sentence-level clarity, required coverage, and UI copy conventions.
- [forwork-trim-cot-leakage](../forwork-trim-cot-leakage/SKILL.md) — removing session-vantage or change-narration prose.
- [forwork-find-simplifications](../forwork-find-simplifications/SKILL.md) — simplifying behavior rather than only rewording it.
- [references/structure-hierarchy.md](references/structure-hierarchy.md) — page structure and progressive detail.
- [references/style.md](references/style.md) — controlled technical English and emphasis.
- [references/review.md](references/review.md) — newcomer and evidence review checks.
- [references/website-sync.md](references/website-sync.md) — website manifest and preview commands.

## Validation

Run `pnpm run test:docs` (Markdown links, Mermaid, Office limitations) and `pnpm run doc-sync`, plus `git diff --check`. Run `pnpm run lint` when documentation edits touch code snippets, scripts, or linked TS/JS files.
