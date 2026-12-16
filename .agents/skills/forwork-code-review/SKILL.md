---
name: forwork-code-review
description: Use when reviewing a pull request in ForWork — orients the reviewer to repository standards (AGENTS.md conventions, defensive patterns, quality gates) and semantic checks that automated gates cannot catch.
---

# Reviewing a ForWork PR

This skill is guidance, not an exhaustive checklist. Fetch the PR's base (typically `origin/main`) and exact head, then run `pnpm --silent run change-scope --base <verified-base-ref> --head <verified-head-ref>` before reading the diff and surrounding context. Prioritize correctness, lifecycle, security, and broken required behavior over style.

## Sources of truth

Open each page the diff touches before judging it:

- [Constitution](../../../.specify/memory/constitution.md): product identity, offline local-first rules, and non-negotiable principles.
- [AGENTS.md](../../../AGENTS.md) and [packages/AGENTS.md](../../../packages/AGENTS.md): repository and package conventions.
- [docs/defensive-patterns/](../../../docs/defensive-patterns/README.md):
  - [general.md](../../../docs/defensive-patterns/general.md) — timing, async state, ownership, refactors, disposal, callbacks, subprocesses.
  - [package-surface.md](../../../docs/defensive-patterns/package-surface.md) — exports, build faces, dependency declarations, resolve hooks.
  - [remote-and-api.md](../../../docs/defensive-patterns/remote-and-api.md) — remote services, `@Remote` methods, API dispatch.
  - [client-components.md](../../../docs/defensive-patterns/client-components.md) — client components, slots, stores, hooks, effects.
  - [conversation-and-session.md](../../../docs/defensive-patterns/conversation-and-session.md) — projection reads, Session retention, renderers.
- [docs/AGENTS.md](../../../docs/AGENTS.md) and [docs/testing.md](../../../docs/testing.md): documentation and testing rules.
- Sibling skills: [forwork-prose-standard](../forwork-prose-standard/SKILL.md), [forwork-ci-test-reliability](../forwork-ci-test-reliability/SKILL.md), [forwork-client-ui-ux](../forwork-client-ui-ux/SKILL.md), [forwork-error-handling](../forwork-error-handling/SKILL.md), [forwork-session-projection](../forwork-session-projection/SKILL.md), and [cordis-styling-nitpicking](../cordis-styling-nitpicking/SKILL.md).

## Blocking checks

1. **Cordis ownership and cleanup.** For Cordis plugin code and reachable helpers, apply [cordis-styling-nitpicking](../cordis-styling-nitpicking/SKILL.md): check for module singletons, unreversed effects, and cleanup dependencies released before consumers finish. Verify new registry contributions dispose cleanly.
2. **Client UI copy is locale-owned.** Reject hardcoded product text in JSX, templates, helper returns, accessibility attributes, or primitive defaults. Require typed locale keys, explicit localized props, and `pnpm run verify-client-ui-i18n` (preserving user/model/wire data verbatim).
3. **Docs match behavior.** Changes to config, defaults, errors, wire fields, events, or public behavior update the owning README and JSDoc in the same diff.
4. **Prose accuracy.** Review added or changed docs, JSDoc, comments, prompts, diagnostics, and visible strings for accuracy and required coverage per [forwork-prose-standard](../forwork-prose-standard/SKILL.md).
5. **Relevant evidence exists.** Confirm the author ran the relevant local checks for the diff (see [forwork-pre-push-checks](../forwork-pre-push-checks/SKILL.md)) and review semantic gaps automated checks cannot catch.

## Manual review checklist

- **UI changes:** apply [forwork-client-ui-ux](../forwork-client-ui-ux/SKILL.md#required-review-loop) and its [minimum checks](../forwork-client-ui-ux/SKILL.md#minimum-checks-for-affected-ui) to visible diffs; check light/dark themes, constrained widths, and affected interaction/focus/overlay states.
- **Error handling:** apply [forwork-error-handling](../forwork-error-handling/SKILL.md). Reject catch-and-continue unless the state owner proves subsequent preconditions still hold.
- **Lifecycle and concurrency:** check races before publication, cancellation during awaits, callback containment, detach cleanup, and quiescent disposal per [defensive-patterns/general.md](../../../docs/defensive-patterns/general.md).
- **Scope, ownership, and necessity:** verify each new field, option, adapter, or compatibility path serves a real caller. Challenge speculative generality and unnecessary public API expansion (prefer a private closure when only one internal consumer needs a helper).
- **Configuration precedence:** trace authoritative reads to ensure forwarded CLI or config values are not shadowed.
- **Model perspective:** inspect prompts, tool schemas, results, and diagnostics sent to the model; verify snapshots or tests cover changes.
- **Enforcement and bounds:** trace denial paths and size/byte limits to the final operation, including multibyte input and exact limits.
- **Real entry paths and test strength:** verify tests exercise real loaders, bins, workers, or subprocesses where relevant (not only hand-mounted stubs), assert external state/events/disposal, and include a negative control for new acceptance rules.
- **Test reliability:** apply [forwork-ci-test-reliability](../forwork-ci-test-reliability/SKILL.md) to async, resource-owning, or platform-sensitive tests.
- **Snapshot diffs:** review expected-output diffs as behavior changes, not formatting noise.

## Reporting findings

State the defect, file and line, impact, and evidence. Place localized defects inline on the tightest diff range; put cross-cutting synthesis in a PR-level comment. Separate blockers from suggestions and skip issues already enforced by a passing gate.
