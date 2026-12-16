# AGENTS.md

ForWork is a local-first office-document agent built on an all-plugin Cordis architecture.

## Governing authority

[`.specify/memory/constitution.md`](.specify/memory/constitution.md) (v3.3.0) and `specs/` (Spec-Kit) are the governing authority for product identity, scope, non-negotiable principles, and the delivery workflow (`constitution -> spec -> plan -> tasks -> implement`). This file owns code, runtime, and repository architecture constraints only. Read [docs/architecture.md](docs/architecture.md) before changing `packages/`; follow [docs/AGENTS.md](docs/AGENTS.md) for documentation.

## Pre-stable APIs and released Session data

Public APIs are pre-stable; update every consumer. Follow [version/status](docs/session-format-status.md) and [type acknowledgements](docs/cookbook/reviewing-persistence-type-changes.md). Adjacent migrations may add a version-named successor but must never move, overwrite, or delete committed generations; predecessors imply neither fallback nor downgrade support. SQLite uses monotonic `SCHEMA_VERSION`.

Upgrade guides apply only to breaking external or `SESSION_FORMAT_VERSION` / migration releases per the Constitution, not to routine internal edits.

**Application launch.** Only `forwork` profiles launch supported Node apps; package bins, demos, and public SDK argv escapes are forbidden ([rule](docs/architecture.md#application-launch)).

## Repository layout

```text
.specify/    ForWork Constitution and Spec-Kit templates
specs/       Feature specifications, plans, data models, contracts, and tasks
apps/        Application entrypoints (cli, desktop, desktop-host, plugin-market-generator, web)
vendor/      Vendored Cordis (vendor/README.md)
packages/    @forwork/<pkg> workspaces at packages/<group>/<pkg>/
  core/                 agent/session API
  api/                  remote BFF
  typert/               type graphs
  llm/                  model providers
  shell/                command execution
  subprocess/           child-process management
  ssh/                  SSH execution providers
  terminal/             persistent terminals
  ptc-runtime/          PTC execution
  sandbox/              process confinement
  deliverables/         turn deliverables
  document/             local Office documents (office-exchange, office-to-pdf, tool-office)
  fs/                   filesystem access
  lsp/                  language servers
  skill/                skill loading
  web/                  search/fetch tools
  computer-use/         computer interaction
  browser-use/          browser interaction
  compaction/           context compaction
  context/              request context
  subagent/             delegated agents
  team/                 shared task coordination
  telemetry/            OpenTelemetry integration (otel)
  jobs/                 background jobs
  bundle/               profile bundles
  workflow/             workflow execution
  todo/                 todo_write tool
  plan/                 logged planning
  goal/                 session goals
  schedule/             scheduled follow-ups
  preset/               agent composition
  guard/                loop/tool guards
  extensions/           runtime self-modification
  session/              durable sessions
  session-query/        browsing/search/export
  attachment/           binary attachments
  spill/                output spill
  storage/              non-session storage
  workspace/            workspace entities
  feedback/             human feedback
  identity/             anonymous identity
  settings/             user settings
  credentials/          credentials/authorization
  acp/                  automation-only ACP
  interaction/          human interaction
  boot/                 application boot
  sdk/                  JSON-RPC SDK
  host/                 GUI host
  client/               GUI client
  mcp/                  external tools
  experimental/         evaluated capabilities without a product-support commitment
  test-support/         test infrastructure
  util/                 zero-dependency utilities
python/      Python SDK/runtime (python/README.md)
native/      @forwork/node-addon-system source (native/README.md)
benchmarks/  Performance benchmarks
.agents/     Agent skills and retained ForWork-era notes
docs/        Documentation (docs/AGENTS.md)
scripts/     Checks and generators
website/     VitePress documentation adapter
```

Package groups: [packages/README.md](packages/README.md). [Experimental status](packages/experimental/README.md#status) is independent of optional delivery; see [scripts/product-package-policy.ts](scripts/product-package-policy.ts) for package classification.

## Commands

Toolchain: Node `>=24.9` and pinned `pnpm@11.28.5` (via `packageManager` in `package.json`; use the workspace-pinned `pnpm` rather than an older global version).

```sh
pnpm install                       # pnpm workspaces (pinned pnpm@11.28.5)
pnpm run clean                     # remove build outputs and safe residue from deleted packages
pnpm run test                      # unit tests (Vitest)
pnpm run test:gui                  # client + host GUI package suites
pnpm run test:coverage             # coverage run (optional/on-demand; not a mandatory pre-push gate)
pnpm run test:e2e                  # real-API tests; self-skip without FORWORK_API_KEY
pnpm run test:expected             # owner-local process expectations
pnpm run test:snapshot             # keyless recorded-session replay; filter: -t <name>
pnpm run test:snapshot:record      # re-record expected outputs (needs FORWORK_API_KEY)
pnpm run typecheck                 # Host/Client Typert + tsc checks
pnpm run lint                      # Oxlint type-aware lint
pnpm run test:docs                 # lightweight doc checks (3: markdown-links, mermaid, office-limitations)
pnpm run doc-sync                  # doc-sync aggregate (3: markdown-links, mermaid, office-limitations)
pnpm run hygiene                   # 22 workspace, package, dependency, identity, and runtime checks
pnpm run verify-forwork-identity   # ForWork identity and brand-scope scan
pnpm run verify-md-links           # relative Markdown cross-link and fragment check
pnpm run verify-mermaid            # Mermaid syntax validation
pnpm run build                     # build:artifacts + build:check, concurrently
pnpm run build:artifacts           # tsc emits lib/types, tsdown bundles runtime, Web
pnpm run build:check               # typecheck aggregate tests/scripts against current build:artifacts output
pnpm run dev:web                   # build, serve, and rebuild client bundles on edits
pnpm run dev:desktop               # launch Electron desktop app in dev mode
pnpm forwork --profile headless "task"  # run one task from source (needs FORWORK_API_KEY)
```

### Host sandbox failures

If a required `pnpm`, build, test, or `gh` command fails because the host sandbox blocks credentials, network, IPC, watching, or nested sandboxing, retry unchanged with the narrowest host escalation. Require sandbox evidence; never bypass test failures or the product sandbox.

### Run relevant checks locally

Before pushing, follow [forwork-pre-push-checks](.agents/skills/forwork-pre-push-checks/SKILL.md) to pick the smallest checks covering the outgoing diff, and report only commands actually run.

- Match evidence to the surface: focused tests (`test` / `test:gui`), snapshots for model- or user-visible changes, `test:docs` for docs, `hygiene` for workspace/package/config/identity changes, and `typecheck` / `lint` for TypeScript edits.
- Never default to the full suite or repeat an already-passing check for commit or push; `lefthook` runs fast staged checks on `pre-commit` and `pnpm run typecheck` on `pre-push`.
- `pnpm run test:coverage` is available when verifying critical coverage, not a mandatory per-file 100% gate in daily workflow.
- Develop with `build:artifacts`; before claiming completion, run `build:check` after the latest `build:artifacts`, or run `build` ([layout](docs/development.md#typescript-project-layout)).
- For Web browser automation, launch with `pnpm forwork web --patch apps/web/tests/pin-browse-picker.overlay.yml` to use the [in-page directory picker](apps/web/tests/pin-browse-picker.overlay.yml); omit this override only when testing native picker behavior explicitly. Optional demo capture uses [record-browser-gif](.agents/skills/record-browser-gif/SKILL.md).

## Secrets / .env

Windows packaging/signing: [required reading](apps/desktop/windows-signing/README.md).

Real-API tests and demos read `FORWORK_API_KEY`, optional `FORWORK_BASE_URL`, and root `.env`. `cordis.yml` allows `!!js` (never `!js`) under plugin `config` and entry `disabled`; other metadata stays literal, so conditional composition also uses overlays ([primer](docs/cordis-primer.md#loader-configuration)). Never commit credentials; [docs/testing.md](docs/testing.md) owns key policy.

## Conventions

- **Package naming and workspace links:** Packages use `@forwork/<name>`; vendor is [rescoped](docs/rescope.md) and `private: true`. Harness packages declare `@forwork/cordis` in `peerDependencies`/`devDependencies`. Use `workspace:*` for ForWork workspace packages and `workspace:~` for `vendor/` and `native/` packages.
- **ESM everywhere (`"type": "module"`):** Use package names across packages and `.ts` in local relative imports. Config subprocesses run built `lib/` under plain Node; source regressions use their declared launcher ([testing policy](docs/testing.md#test-subprocess-launch-modes)). The `forwork` CLI source launch runs through `node --import tsx/esm`, so modules it reaches must stay ESM (no CJS-only exports). Raw/Web `cordis.yml` bare plugins must appear in their resolver manifest's `dependencies`; `verify-cordis-config` enforces it.
- **Registrations are effects:** Every contribution goes through `ctx.effect()` / `ctx.on()`; a registry's `register()` returns the disposer directly or through its documented registration handle. Do not introduce module-level singletons; hang shared state on a service or instance.
- **Typed events and `SessionEventMap`:** Typed events use declaration merging and merge-extensible maps. `SessionEventMap` members are required-on-read unless the envelope carries `ignorable: true`. Bump `SESSION_FORMAT_VERSION` only when existing discriminators cannot prevent unsafe interpretation; same-version changes require safe reader behavior.
- **Switch on discriminant tags:** Closed unions end in `assertNever`; merge-extensible unions fall through a documented default.
- **Waterfall listeners MUST call `next()`** to delegate; returning without it short-circuits the chain ([semantics](docs/cordis-primer.md#cordis-waterfall-semantics)).
- **Model-visible ⟺ logged:** Anything reaching a model request must be reconstructable from the session log; a new model-visible input requires a session event.
- **Session projections:** Follow [forwork-session-projection](.agents/skills/forwork-session-projection/SKILL.md) when creating, extending, or reviewing one, or migrating a fold helper to one.
- **Plugins, not loop changes:** Put new behavior on documented extension points; changing `agent-loop` requires updating [docs/architecture.md](docs/architecture.md).
- **Capability seams:** A capability seam comprises Service Definition, Service Provider, and Consumer roles; keep it complete and split only when roles evolve independently ([glossary](docs/glossary.md#capability-seam)).
- **Prefer maintained dependencies over hand-rolling** when they genuinely delete owned code and tests and comply with Constitution Principle VII.
- **Explicit over implicit at package boundaries:** Defaulting is an explicit `resolve(request): Spec` step in the owning implementation, never a hidden `?? default` inside `run()` (for example, `@forwork/shell`'s request/spec split).
- **No hardcoded tunables in plugins:** Deployment-varying choices are validated `Config` fields changeable from `cordis.yml`; a `DEFAULT_*` constant or test hook is not configurability. Protocol constants, external specs, and security invariants stay fixed.
- **Misconfiguration fails loud** at load when self-contained, otherwise at the earliest resolvable point; never silently skip a missing referent.
- **Opaque cross-boundary IDs are branded** (`Branded<B>` from `@forwork/brand`), never bare `string`.
- **Trust TypeScript at typed same-process boundaries:** Do not add runtime validation, fallback behavior, or hostile-input tests solely for values the static interface requires; validate at parser/config, queued, model/tool JSON, durable/file, worker, process, and wire edges.
- **No new assertions to `unknown`** (`as unknown` or `<unknown>`): preserve or reduce the legacy baseline; use typed values or validation for replacements (`verify-no-unknown-casts`).
- **Source plane vs artifact plane, never mixed:** Static checks and tests resolve workspace imports through tsconfig `paths` to `src` and pass on a clean tree; checks consuming built `lib/` declare that dependency ([layout](docs/development.md#typescript-project-layout)).
- **Keep compiler faces explicit:** A package with both Host and Client programs exposes face-specific leaf configs and a solution-only root; repo-wide programs seed a face config, never the root solution ([layout](docs/development.md#typescript-project-layout)).
- **Error handling:** Use typed, structured failures and localized, actionable reports. Define handling ownership, containment, and failure guarantees; stop dependent work and visibly report untrusted state or unknown outcomes. Follow [forwork-error-handling](.agents/skills/forwork-error-handling/SKILL.md).
- **Empty `catch`:** Name the error and why; keep its `try` to one statement.
- **Keep comments local:** Do not restate code or expand unrelated comments ([forwork-prose-standard](.agents/skills/forwork-prose-standard/SKILL.md)).
- **Prefer symmetry for parallel values;** unexplained asymmetry usually signals a missed extraction.
- **Tests describe behavior, not correctness:** Change obsolete behavior with its tests and explain why in the PR.
- **Client UI copy is locale-owned:** Route product text through typed dictionaries and `t` or localized primitive props; `verify-client-ui-i18n` rejects hardcoded copy. English copy, including plugin titles, uses sentence case.
- **UI changes:** Use [forwork-client-ui-ux](.agents/skills/forwork-client-ui-ux/SKILL.md) as the design and review entry point; load its references only as needed.
- **Testing policy** ([docs/testing.md](docs/testing.md)): Every non-trivial model- or user-visible change updates a keyless recorded-session snapshot; [snapshot ownership](snapshots/AGENTS.md) reserves top-level `snapshots/` for session-driven cases and keeps other expected output owner-local. Primary targets are Windows and macOS (with Linux CI also supported); fix fixtures, not normalizers.
- **Design each tool's UI presentation up front:** Host presenters stay pure; Web cards derive from raw events and persisted result metadata ([cookbook](docs/cookbook/adding-a-tool.md)).
- **Plan unit, e2e, and snapshot coverage** for capability seams, lifecycle paths, and transcript output; include missing snapshot-harness support in the same change.
- **Both SDKs project the loop:** Agent-loop, session-lifecycle, and `SessionEventMap` changes update the TypeScript and Python SDK expected outputs in the same PR; `pnpm run test` covers neither ([surfaces](docs/testing.md#when-a-snapshot-test-is-required)).
- **Branch history:** Keep changes focused. If rewriting a branch is explicitly needed, use `--force-with-lease` and never raw `--force`.
- **Agent Notes:** Durable product and architecture work lives in `.specify/` and `specs/`. `.agents/notes/` is not mandatory and retains only ForWork-era decision notes ([.agents/notes/README.md](.agents/notes/README.md)); archived upstream notes are preserved in git history under tag `archive/dsh-agent-notes-2026-12-16`.
- **TODO markers:** `FIXME`/`TODO`/`XXX` by urgency ([docs/development.md](docs/development.md)).
- **Line endings:** Files use LF and end with exactly one trailing newline; `git diff --cached --check` (pre-commit) gates it.

## Defensive patterns

Read [docs/defensive-patterns/README.md](docs/defensive-patterns/README.md) before changing a package surface, remote service, client component or state, conversation or Session behavior, or lifecycle, concurrency, subprocess, and teardown code. Its [review principles](docs/defensive-patterns/README.md#why-these-rules) apply per artifact.

## Type safety and documentation

Everything compiles under `strict: true` with `noImplicitAny`; every remaining `any` explains why narrowing is infeasible. Document non-obvious behavior, failure, timing, ownership, and safe-use rules in concise JSDoc and the owning README alongside code changes. Follow [forwork-prose-standard](.agents/skills/forwork-prose-standard/SKILL.md) for clear, direct, current-state prose and [docs/AGENTS.md](docs/AGENTS.md) for repository documentation rules.

## Editing these instructions

`CLAUDE.md` is a git symlink (`120000`) to `AGENTS.md` at the repository root, `packages/`, and `vendor/`. Always edit the real `AGENTS.md` files; never overwrite a `CLAUDE.md` symlink (on Windows with `core.symlinks = false`, it is checked out as a plain-text file containing `AGENTS.md`). Keep each rule concise and self-contained, linking detailed references to their owning docs.

## Vendoring policy

`vendor/` packages are pinned source copies (manifest with upstream SHAs in [vendor/README.md](vendor/README.md)). Update via the sync procedure there; re-apply or retire the logged local modifications; rerun `pnpm run test && pnpm run build`.
