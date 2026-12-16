---
name: forwork-pre-push-checks
description: Use before pushing, force-pushing, marking ready for review, or claiming checks pass on a ForWork branch to select the smallest tests and checks that cover the outgoing diff without reflexively running the full repository suite.
---

# ForWork pre-push checks

Select and run the narrowest relevant local checks once before pushing a ForWork branch. Git hooks in `lefthook.yml` are intentionally narrow: `pre-commit` fixes staged lint, checks staged whitespace, guards `pi-ai` provider metadata, and guards the vendor manifest; `pre-push` runs incremental `pnpm run typecheck`. CI (`.github/workflows/ci.yml`) owns the cross-platform check suite.

## Inspect the outgoing change

1. Confirm the checkout and branch:

```sh
git status --short --branch
git rev-parse --show-toplevel
```

2. Fetch the target base ref (typically `origin/main`) and inspect the full diff scope:

```sh
pnpm --silent run change-scope --base <verified-base-ref>
```

Supply the exact verified base ref (and `--head <ref>` when checking a commit other than `HEAD`). After merging or rebasing onto an updated base, rerun the scope check and rerun only checks invalidated by the update.

## Select relevant evidence

Run the narrowest test or gate that would fail for a regression in your change; add broader checks only for surfaces the diff touches.

When changing a resource-owning or asynchronous test, fixture, or helper, consult [forwork-ci-test-reliability](../forwork-ci-test-reliability/SKILL.md) for isolation and teardown checks.

- **Package or script behavior:** run the owning Vitest file or focused test name; add adjacent package tests when a shared interface changes.
- **Remote mock typing:** unbuilt `any` is an explicit local fallback, not strict evidence. Run `pnpm run typecheck` and rebuild stale generated declarations when changing Remote/mock definitions.
- **Documentation:** run `pnpm run test:docs` (and `pnpm run doc-sync` for broader doc/spec changes).
- **User-visible UI:** follow [forwork-client-ui-ux](../forwork-client-ui-ux/SKILL.md#required-review-loop) and its [minimum checks](../forwork-client-ui-ux/SKILL.md#minimum-checks-for-affected-ui). Inspect the rendered UI in addition to running tests (`pnpm run test:gui` and `pnpm run verify-client-ui-i18n` when UI copy changes).
- **Model-, editor-, CLI-, or terminal-visible output:** run the focused keyless snapshot or expected-output test owning that surface.
- **Expected-output and profile placement:** recorded Session replay fixtures live under top-level `snapshots/` (with `snapshot.yml` naming the shipped `forwork` profile). Non-session ARIA, geometry, generator, CLI, and unit expectations stay beside their owning test under `tests/expected/`. Cross-package `forwork` profile tests live under `apps/cli/tests/profiles/`; user-facing optional overlays live under `apps/cli/config/examples/`.
- **Package manifests, public exports, build config, or built runtime paths:** run `pnpm run build`, `pnpm run hygiene`, and the owning built-artifact smoke.
- **TypeScript artifacts vs. tests/scripts:** `pnpm run build:artifacts` compiles package projects only. Before claiming TypeScript changes are complete, run `pnpm run build:check` after the latest `build:artifacts`, or run `pnpm run build` (`build:check` reads existing `build:artifacts` output and does not rebuild it).
- **Real provider behavior:** run the relevant `pnpm run test:e2e` target when credentials are available; never print secrets.

Do not repeat a passing check solely because commit or push follows (for example, do not re-run `typecheck` right before pushing when the `pre-push` hook will run it).

Pass Vitest file and name filters directly after the `pnpm run` script name without a standalone `--`:

```sh
pnpm run test:snapshot snapshots/session/headless.snapshot.ts -t 'cordis-inspect-jsdoc'
```

### Optional focused coverage

When checking unit coverage for a change, scope `--coverage.include` to the affected source files alongside their owning test files:

```sh
pnpm exec vitest run packages/<group>/<package>/tests/<behavior>.spec.ts \
  --coverage \
  --coverage.include='packages/<group>/<package>/src/**/*.ts'
```

Or discover candidates with `vitest related`:

```sh
pnpm exec vitest related packages/<group>/<package>/src/<changed>.ts --run
```

`vitest related` misses dynamic loading, config wiring, subprocesses, and built artifacts; run those tests explicitly.

## Full local rehearsal

Run broader checks (`pnpm run lint`, `pnpm run hygiene`, `pnpm run test`) only when requested, when diagnosing a CI failure, or when a change spans the repository broadly.

## History-rewriting pushes

Before force-pushing a rebased branch, fetch the remote branch, record its OID, and push with `--force-with-lease=<branch>:<observed-oid>`. Never use raw `--force`.

## Handle failures

If a relevant check fails before pushing, stop and fix it or report the blocker. If a failure appears environment-specific, record the exact command, failing test, and platform mismatch. Bypass a local hook only when the user explicitly asks or agrees.

## Push procedure

1. Run the selected relevant checks once.
2. Commit and inspect any files modified by the pre-commit lint fixer.
3. Push (normal or `--force-with-lease`) so the incremental typecheck hook runs.
4. Confirm the remote ref matches local `HEAD`:

```sh
git rev-parse HEAD origin/$(git branch --show-current)
```

5. For GitHub PRs, inspect remote CI with `gh pr checks` and report pending checks as pending. If zero checks are reported, check `gh pr view <number> --json mergeable,mergeStateStatus` for merge conflicts before assuming CI infrastructure failed.
