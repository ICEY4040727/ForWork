<!--
Sync Impact Report
==================
Version change: 3.2.0 -> 3.3.0 (MINOR)
Rationale: consolidates two independently recorded 3.2.0 amendments into one document. The first is the in-place OOXML
save feature (specs/002-in-place-ooxml-save), which requires two recorded expansions of the Technology Constraints.
Macro-enabled `.docm`/`.xlsm` join the editable v1 format set (FR-022, SC-011), and the save path gains a Host-only
package writer over `node:zlib` that copies untouched ZIP records and splices only edited parts, while ExcelJS stays the
`.xlsx` read mapper and the legacy regeneration writer stays for source-less snapshots (FR-001..FR-006, FR-013). The
second is new Principle IX, Replaceable Desktop Frame, which records the frame-replacement goal decided for this
worktree: the desktop client's UI frame (layout, information architecture, navigation, panel organization) is
replaceable as one unit; a replacement frame breaks the old layout and IA deliberately; the old frame is deleted
completely after the new frame is verified, as one scheduled, revertible step per Principle V. Development Workflow
item 4 names desktop frame deletion as a gated destructive step alongside the identity-landing phase. The OOXML
amendment landed on protective-talk and the Replaceable Desktop Frame amendment was recorded on frame-2; this document
keeps both.

Affected requirements: FR-022 and SC-011 of `specs/002-in-place-ooxml-save/spec.md`; the OOXML amendment also
supersedes the format set of FR-001 and the file-level refusal behaviour of FR-008 in
`specs/001-office-agent-framework/spec.md` where the construct lies outside the edited range.

Affected principles:
- Technology Constraints (format set and conversion stack) from the OOXML in-place save amendment.
- IX. Replaceable Desktop Frame — added.

Affected sections:
- Development Workflow item 4 — extended to cover desktop frame deletion.

Migration note: no data, configuration, schema, package, or session-format migration is required. `.docx`/`.xlsx`
files remain readable and editable; `.docm`/`.xlsm` become editable under the same preservation rules and keep their
macro-enabled content type. Widening the persisted `DocumentFormat` union is acknowledged separately as a
persistence-type change.

Added sections: none
Removed sections: none
Follow-up TODOs: none
-->

# ForWork Constitution

## Core Principles

### I. Independent Identity (ForWork fork)
The product is **ForWork**, a fork of the DeepSeek Harness used as a base framework, not a plugin authored for DeepSeek. Every package scope, brand mark, CLI name, model default, telemetry path, and distribution signature belongs to ForWork. Concretely: packages publish under the `@forwork/*` npm scope, artifacts and binaries carry the `forwork-` prefix, the CLI is `forwork`, and the canonical repository is the ForWork fork (its creation belongs to the identity-landing phase). A package id is `@forwork/<name>`; the `forwork-` prefix names artifacts, so a scope-internal `forwork` segment MUST NOT be duplicated (`@forwork/office-exchange`, never `@forwork/forwork-office-exchange`). Vendored packages are re-scoped with the rest of the repository, and their `vendor/README.md` manifests and upstream SHAs are updated in the same step. An upstream scope left in a shipped manifest is the same defect as an upstream brand mark, with one recorded exception: the external LibreOffice conversion engine (`@deepseek-ai/libreoffice-kit` plus its `-darwin-*`/`-win32-*`/`-wasm` engine packages) keeps its upstream scope as a third-party runtime dependency; the identity scan allowlists exactly that scope and `THIRD_PARTY_NOTICES.md` records its corresponding sources. A `deepseek` reference that remains reachable in a shipped surface is a defect, detected by an executed scan rather than by inspection, except for that same LibreOffice dependency and legally required notices. Third-party notices for the MIT base and Apache-2.0 editor remain, per Principle VII.

### II. Offline, Local-First Desktop
Targets are Windows and macOS Electron desktop, independently signed. Document editing and saving MUST run locally with no required Linux server, cloud account, container runtime, or network round-trip. The model call is the only expected network dependency. User documents remain local unless the user explicitly exports or shares them; telemetry is off by default. AGPL engines, cloud-account document services, and paid editor SDK modules are excluded from v1 unless an amendment records the trade-off and its license.

### III. Documents Are First-Class Session Entities
An opened document is durable session state, not an ad-hoc tool argument. Its open/edit/close facts are logged so the model request is reconstructable from the log (model-visible ⟺ logged), and the agent can reference a document across turns. The session log is the source of truth; the UI is a projection of it, and the open-document set MUST survive restart.

### IV. Lossless, Non-Destructive Editing
An edit preserves every untouched byte, style, and feature it does not explicitly change. Where the engine cannot represent an operation, the operation fails loudly and names the unsupported feature; it never rewrites a file in a lossy way without saying so. Every write is attributable to its actor (user or agent), version-guarded, and rejected on a stale version with a visible conflict; no path silently overwrites another actor's change. Agent-initiated edits that alter user content MUST be observable and reversible at the document level.

### V. Incremental, Reversible Delivery
New capability lands as additive packages and new session events before any destructive operation. A destructive step (repository-wide rename, scope change, telemetry removal, signing-identity change) MUST wait until the additive capability is working and verified, so it can be reviewed, reverted, and landed in pieces.

The repository-wide identity change — package scope, artifact and CLI names, brand marks, vendored re-scope — is one scheduled, reviewed, scripted identity-landing phase. It starts on a green additive baseline (build, typecheck, and package tests pass) and completes when the brand/telemetry scan reports zero, the rename is complete across every surface, and the signed installers launch on both platforms. Its fixed step order is: package scope and names; then artifacts, CLI, and brand; then vendored re-scope; then telemetry and the default model adapter; then the scan and signing. Each step lands as one revertible commit. "Additive first, destructive last" is the durable rule; this phase is its current instance, not its permanent limit.

### VI. Evidence Over Claims
A change is complete only after the narrowest relevant check passes: typecheck, lint, unit or behavior tests, coverage, session snapshot, or a real packaged smoke. A passing build of one path does not prove another. Report only checks actually run, and never present an unverified path as working.

### VII. License and Dependency Hygiene
The harness base is MIT; the Univer core is Apache-2.0. Forking and commercial distribution retain both notices. Third-party conversion libraries are used under compatible licenses. A dependency that imposes copyleft on the product, or that requires a cloud account for core editing, MUST NOT be a hard dependency without an explicit amendment. Dependency additions are checked for license compatibility before adoption, and the shipped package retains the required notices.

### VIII. Selective Upstream Follow
The fork follows its upstream base selectively. Routine synchronization is not a wholesale merge: take the changes that keep security and framework correctness current, and deliberately drop changes that do not serve this product. Every sync records what was taken, what was dropped, and why in a dated Agent Note; `docs/development.md#upstream-sync` owns the operational procedure. This policy does not depend on the rename: divergence is expected, and the fork never claims merge-forward compatibility with upstream.

Decision order: a security fix is taken; a change to a file this fork has diverged on is skipped, or taken and re-applied on top of the local change; DeepSeek product, brand, account, telemetry, API adapter, and default search are dropped; an AGPL, cloud-account, or paid-SDK dependency is dropped; a breaking `SESSION_FORMAT_VERSION` change or one requiring migration is deferred and evaluated with an upgrade guide.

| Change | Action | Reason |
| --- | --- | --- |
| Security fix | Take | Risk otherwise accumulates |
| Core framework bug fix (Cordis, agent loop, session, fs/sandbox, shell, terminal, client rendering, Typert, dockkit, remotes) that does not touch a diverged file | Take | Direct benefit |
| Dependency or lockfile security/compatibility upgrade | Take, then rerun the full relevant checks | Prevent breakage |
| Fix on a file this fork has diverged on | Skip by default; if critical, take and re-apply the local change | Conflict cost |
| DeepSeek product, brand, account, telemetry, `web-deepseek-api`, default search | Drop | Unrelated and conflicts with Principle I |
| Experimental or optional package this product does not ship (liveshare, computer-use, ...) | Drop unless adopted | No product value |
| Dependency imposing AGPL, a cloud account, or a paid SDK | Drop | Principles II and VII |
| Breaking `SESSION_FORMAT_VERSION` change or required migration | Defer; evaluate each with an upgrade guide | Highest migration risk |

Product changes still extend shared seams or add packages rather than rewriting upstream modules in place when an additive option exists. A cherry-pick that touches a diverged file uses a preserved-work recovery copy, a clean tree, and no shared stash, and records the conflict resolution.

### IX. Replaceable Desktop Frame
The desktop client's UI frame — the renderer shell that owns layout, information architecture, navigation, and panel organization (the ui-layout and ui-dockkit family) — is replaceable as one unit, not an accretion onto the existing layout. A replacement frame is expected to break the old layout and IA deliberately. Replacement is additive-first per Principle V: the new frame lands and is verified as an independent working surface before any destructive step; the old frame is then deleted completely in one scheduled, reviewable, revertible step. Complete deletion is a hard gate: after the swap, no shipped surface may reach the old frame — no fallback path, compatibility shim, or residual layout code survives, and the deletion is verified by executed checks rather than inspection. Durable state stays in the session log per Principle III; the swap reorganizes the UI and MUST NOT make any durable state frame-owned.

## Technology Constraints

- Node >= 24.9, TypeScript strict, ESM everywhere, pnpm workspaces.
- Package scope, artifact prefix, and CLI follow Principle I; vendored Cordis packages re-scope with the repository.
- Editor core: Univer open-source (Apache-2.0) Sheets/Docs presets, embedded in React; no iframe and no server.
- Conversion: a self-owned Exchange layer mapping OOXML to and from Univer unit snapshots — ExcelJS for `.xlsx` reads, hand-written OOXML over `fast-xml-parser` for `.docx` reads, a Host-only package writer over `node:zlib` that copies untouched ZIP records and splices edited parts for both formats, and `@deepseek-ai/libreoffice-kit` for legacy conversion; `fflate` remains for preview and test ZIP handling, and SheetJS CE is used only for legacy `.xls` preview.
- v1 edits `.docx`, `.docm`, `.xlsx`, and `.xlsm`; `.pptx` is read-only. Legacy `.doc/.xls/.ppt` are converted on open.
- Persistence writes through the filesystem seam with version guards so observers converge.

## Development Workflow

1. Constitution -> specification -> plan -> tasks -> implementation.
2. Each phase is independently verifiable and independently deliverable.
3. Tests and snapshots accompany behavior; a model-visible or user-visible change without coverage is incomplete.
4. Destructive repository operations (rename, scope, vendored re-scope, signature) form the identity-landing phase, and desktop frame deletion is a gated destructive step per Principle IX: last, scripted, reviewed, and gated on a green additive baseline.
5. Upstream synchronization cherry-picks per Principle VIII; a cherry-pick that touches a diverged file uses a verified recovery copy and a clean tree (no shared stash) and re-applies the local change.

## Governance

This constitution supersedes ad-hoc preference. Amendments require a recorded rationale, the affected requirement, and a migration note. Every change review verifies the principles above; a violation MUST be justified in the review or removed. Versioning follows semantic versioning: MAJOR for principle removal or incompatible redefinition, MINOR for a new principle or material expansion, PATCH for clarification. Ratified and amended dates use ISO `YYYY-MM-DD`.

**Version**: 3.3.0 | **Ratified**: 2026-11-13 | **Last Amended**: 2026-11-21
