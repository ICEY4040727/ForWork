# Implementation Plan: Replace Desktop UI Frame

**Branch**: `002-replace-desktop-frame` | **Date**: 2026-11-18 (IA revised 2026-12-03) | **Spec**: [spec.md](./spec.md)

**Input**: Feature specification from `/specs/002-replace-desktop-frame/spec.md`

## Summary

Replace the desktop client's UI frame — the renderer frame (shell) that owns layout, information architecture (IA), navigation, and panel organization — with a Stage-Adaptive Office Workbench (`@forwork/client-ui-frame`) that deliberately breaks the old layout and IA, then delete the old frame completely. Primary product acceptance targets Electron Desktop (Windows and macOS), and because Electron Desktop invokes the shared `packages/bundle/web-app` bundle, replacing and deleting the old frame inside `packages/bundle/web-app` replaces the Web client's frame as well (verified by `DSH_SNAPSHOT=replay pnpm run test:web`); no separate legacy Web frame is retained. The current frame is a slot composition (`ui-layout` three-column `AppFrame` + `ui-sidebar` navigation + `ui-sidebar-right` docking + `ui-dockkit` engine). Because the shell (the frame) alone renders the `root` slot, `@forwork/client-ui-frame` owns `root` and declares 12 root-scoped slot keys plus 3 keyed child seats (`frame.canvas.tab.body`, `frame.canvas.tab.title`, `frame.canvas.tab.header` — 15 declared slot keys total) supporting Explore Mode (no open artifact; `frame.chat` fills main area as a single visual container with a centered column `min(100% − 2 × 32px gutter, 1280px)`) and Document Stage Mode (`frame.canvas` takes flexible center stage while `frame.rail` auto-collapses and `frame.chat` docks right without remounting); project files open as the `files` canvas tab (`ctx.canvas.openPage('files', sessionId)`) and Settings remains a modal in `frame.overlay`. Preserved surface panels remount under Tiered Surface Governance (51 inventoried product surfaces: `25 P0 Core + 8 P1 Contextual + 15 P1 Advanced = 48 retained` + `3 Excluded` in `parity-checklist.md`, plus separately removed `ui-plugin-market` = 4 excluded surfaces in total; FR-009, Principles I & II). During the additive window (FR-004), because `ui-slots` forbids two active plugins registering `root`, `@forwork/client-ui-frame` is added to `packages/bundle/web-app/cordis.patch.yml` with `disabled: true` while `ui-layout` remains active, and a temporary `--patch` overlay (`packages/client/ui-frame/frame-preview.overlay.yml`) disables `ui-layout`/`ui-sidebar`/`ui-sidebar-right` and enables `@forwork/client-ui-frame` for independent verification. In the single revertible US3 removal commit after verification against `parity-checklist.md` and an automated reachability check wired into an executed `pnpm` gate that remains a standing invariant after removal (Principles V, VI, IX), `@forwork/client-ui-frame` becomes enabled by default and the old frame packages plus `frame-preview.overlay.yml` are deleted together. The frame owns no durable state: the session log remains the source of truth.

### Design tooling (dev-only)

The FR-010 design is produced with dev-only visual tooling: Paper as the primary cross-platform design canvas, OpenUI for pre-stage generative ideation (output discarded), and optionally Onlook (macOS only) on a throwaway worktree for live checks. None of them is a product or build dependency. The reviewed artifact is `ia-design.md` plus PNG/SVG exports under `design/`; the Paper file is linked, not the sole source. No design-token pipeline is introduced — `ui-theme` remains the sole `--dsw-*` authority. See `.agents/notes/proposed/process/2026-11-18-visual-design-tooling-for-frame-replacement.md`.

## Technical Context

**Language/Version**: TypeScript 6.x (`strict: true`, `noImplicitAny`), ESM everywhere (`"type": "module"`), Node >= 24.9, pnpm workspaces.

**Primary Dependencies**: Cordis (plugin framework), React, the existing `@forwork/client-*` stack (`ui-slots`, `ui-renderer`, `ui-theme`, `locale`, `store`), Univer (document editor, embedded), Electron (desktop shell).

**Storage**: None new. The frame owns no durable state; the session log (session packages) and the filesystem seam remain the only persistence.

**Testing**: Vitest — `pnpm run test:gui` (inner loop), `pnpm run test:coverage` (per-file 100% gate), keyless recorded-session snapshots `DSH_SNAPSHOT=replay pnpm run test:web`, `pnpm run typecheck`, `pnpm run lint`, `pnpm run verify-client-ui-i18n`.

**Target Platform**: Primary product acceptance targets Windows and macOS Electron desktop (independently signed). Because Electron desktop invokes the shared `packages/bundle/web-app` bundle, replacing and deleting the old frame inside `packages/bundle/web-app` replaces the Web client's frame (`apps/web`) as well (verified by `DSH_SNAPSHOT=replay pnpm run test:web`); no separate legacy Web frame is retained.

**Project Type**: Desktop app (Electron) + web GUI, plugin/slot composition.

**Performance Goals**: Across ≥5 cold desktop launches on both Windows and macOS, startup-to-first-render median (`p50`) with the new frame MUST NOT regress by more than `10%` or `100ms` (whichever is smaller) relative to the recorded pre-swap old-frame baseline; Stage-mode drag/resize maintains `≤16.6ms` frame pacing and honors `prefers-reduced-motion: reduce` (SC-006).

**Constraints**: Additive-first then single revertible deletion (Principles V, IX); locale-owned copy; slot/export discipline (`packages/client/AGENTS.md`); no literal colors or Tailwind; per-file 100% coverage; ESM-only.

**Scale/Scope**: 51 inventoried product surfaces (`25 P0 Core + 8 P1 Contextual + 15 P1 Advanced = 48 retained` + `3 excluded` in `parity-checklist.md`), plus separately removed `ui-plugin-market` (`4 excluded surfaces in total`); two desktop platforms plus shared Web bundle.

## Constitution Check

*GATE: Must pass before Phase 0 research. Re-check after Phase 1 design.*

| Principle | Gate | Status |
|-----------|------|--------|
| I. Independent Identity | New frame package(s) publish as `@forwork/client-*`, `forwork` branding, no reachable DeepSeek reference | PASS |
| II. Offline, Local-First | Frame adds no network dependency, cloud account, or server round-trip | PASS |
| III. Documents First-Class | Frame is a projection of the session log; no durable state becomes frame-owned (FR-007) | PASS |
| IV. Lossless Editing | Editing behavior preserved through existing seams; frame changes organization, not capability (FR-008) | PASS |
| V. Incremental, Reversible | New frame lands additively and is verified before the old frame is deleted in one revertible step (FR-004/005) | PASS |
| VI. Evidence Over Claims | Deletion verified by an executed reachability check wired into a `pnpm` gate, not inspection (FR-006, SC-002) | PASS |
| VII. License/Dependency Hygiene | No new dependency imposing copyleft or a cloud account | PASS |
| VIII. Selective Upstream Follow | Frame replacement is fork-local divergence; no upstream merge expected | NOTE |
| IX. Replaceable Desktop Frame | This feature instantiates the principle | PASS |

No violations require justification.

## Project Structure

### Documentation (this feature)

```text
specs/002-replace-desktop-frame/
├── plan.md              # This file
├── spec.md              # Feature specification
├── research.md          # Phase 0 output
├── data-model.md        # Phase 1 output
├── quickstart.md        # Phase 1 output
├── surface-inventory.md # Authoritative shipped-surface enumeration (FR-003/SC-001)
├── ia-design.md         # Reviewed IA/layout design (FR-010)
├── parity-checklist.md  # Surface -> seat -> verification command acceptance list
├── design/              # Exported Paper boards (PNG/SVG) and annotations
├── contracts/
│   ├── frame-slots.md   # Frame <-> panel composition contract
│   └── frame-services.md # Injected behavior contract replacing old frame services
├── checklists/
│   └── requirements.md  # Spec quality checklist
└── tasks.md             # Phase 2 output (/speckit.tasks)
```

### Source Code (repository root)

```text
packages/client/
├── ui-frame/                      # NEW: replacement frame — owns the root slot and the new IA
│   ├── frame-preview.overlay.yml  # TEMPORARY: additive-window --patch overlay (deleted in US3)
│   ├── src/client/               # root registration, navigation, panel organization
│   └── tests/
├── ui-conversation/              # preserved — remounted into the new frame's slots
├── ui-office-editor/             # preserved
├── ui-workspace/                 # preserved
├── ui-settings*/                 # preserved
├── ui-<domain>/                  # preserved surface packages remounted via slots
├── ui-layout/                    # DELETED in the removal step (old frame)
├── ui-sidebar/                   # DELETED in the removal step (old frame)
├── ui-sidebar-right/             # DELETED in the removal step (old frame)
├── ui-dockkit/                   # DELETED in the removal step (dropped per ia-design.md §11)
├── ui-plugin-market/             # DELETED in the removal step (FR-009)
└── ui-entry-customization/       # DELETED in the removal step (retired old-frame slots)
```

**Structure Decision**: The new frame lands additively as `@forwork/client-ui-frame`. Because `ui-slots` forbids two active plugins registering `root`, during the additive window (before US3 removal) `@forwork/client-ui-frame` is added to `packages/bundle/web-app/cordis.patch.yml` with `disabled: true` while `ui-layout` remains active, and a temporary `--patch` overlay (`packages/client/ui-frame/frame-preview.overlay.yml`) disables `ui-layout`, `ui-sidebar`, and `ui-sidebar-right` while enabling `@forwork/client-ui-frame` for independent verification. In the single revertible US3 removal commit after verification, `@forwork/client-ui-frame` becomes enabled by default and the old frame packages (`ui-layout`, `ui-sidebar`, `ui-sidebar-right`, `ui-dockkit`), `ui-plugin-market`, `ui-entry-customization`, and `packages/client/ui-frame/frame-preview.overlay.yml` are deleted together (`ia-design.md` §11, `contracts/frame-slots.md`). Retained panel packages are preserved and remounted through slots according to Tiered Surface Governance (`parity-checklist.md`); `ui-settings-account` and `ui-settings-session-log` are unwired from the ForWork desktop shell (Constitution Principles I & II).

## Complexity Tracking

No Constitution Check violations; no entries.
