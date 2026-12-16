# AGENTS.md — Documentation rules

These rules keep ForWork documentation accurate and lightweight without blocking routine edits on upstream pairing or word-budget rituals. Optional companion skills: [forwork-doc](../.agents/skills/forwork-doc/SKILL.md) and [forwork-prose-standard](../.agents/skills/forwork-prose-standard/SKILL.md).

## Core rules

- **Accurate against `HEAD`.** Verify commands, file paths, flags, and symbol names against the current checkout. Describe current behavior rather than stale implementation-status tags or reasoning transcripts; keep history in commits, PRs, and postmortems.
- **One owner per fact.** Put each detail in its owning location and link to it elsewhere instead of copying it:
  - Product identity, principles, and delivery workflow: [`.specify/memory/constitution.md`](../.specify/memory/constitution.md) and `specs/`.
  - Code, runtime, and architecture rules: root [AGENTS.md](../AGENTS.md) and subtree `AGENTS.md` files.
  - System architecture and subsystem semantics: [architecture.md](architecture.md) and [subsystems/README.md](subsystems/README.md).
  - Review-enforced bug-class rules: [defensive-patterns/README.md](defensive-patterns/README.md).
  - Contributor setup, testing policy, and how-tos: [development.md](development.md), [testing.md](testing.md), and `docs/cookbook/`.
  - User-facing guides: [user/index.md](user/index.md).
  - Per-package behavior and limitations: `<package>/README.md`.
  - Retained ForWork-era decision notes: [.agents/notes/README.md](../.agents/notes/README.md) (archived upstream notes live at git tag `archive/dsh-agent-notes-2026-12-16`).
- **Keep prose direct and concise.** Name the concrete command, type, file, or behavior. Avoid duplicated inventories or restating JSDoc verbatim.
- **Bilingual files are optional.** There is no mandatory `.md`/`.zh.md` pairing gate or `.i18n.yaml` hash sync; update an existing `.zh.md` counterpart when editing actively maintained user-facing docs if helpful.
- **No wordcount-budget or wrap-style gate.** Use normal readable Markdown; no forced one-physical-line-per-paragraph rule, no `ts type-equiv` manifest, and no commit-SHA ban in prose. Use relative Markdown links for repository files.

## Automated checks

Run `pnpm run test:docs` (or `pnpm run doc-sync`, both execute the same 3 checks):

- `pnpm run verify-md-links` — validates relative Markdown cross-links and fragments.
- `pnpm run verify-mermaid` — validates Mermaid diagram syntax.
- `pnpm run verify-office-limitations` — checks Office preservation limitation records against code/fixtures.
