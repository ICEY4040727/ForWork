# Implementation Plan: Replace Desktop UI Frame

**Branch**: `002-replace-desktop-frame` | **Date**: 2026-11-18 (IA revised 2026-12-03) | **Spec**: [spec.md](./spec.md)

**Input**: Feature specification from `/specs/002-replace-desktop-frame/spec.md`

## Summary

Replace the desktop client's UI frame — the renderer frame (shell) that owns layout, information architecture (IA), navigation, and panel organization — with a Stage-Adaptive Office Workbench (`@forwork/client-ui-frame`) that deliberately breaks the old layout and IA, then delete the old frame completely. The current frame is a slot composition (`ui-layout` three-column `AppFrame` + `ui-sidebar` navigation + `ui-sidebar-right` docking + `ui-dockkit` engine). Because the shell (the frame) alone renders the `root` slot, `@forwork/client-ui-frame` owns `root` and declares 13 root-scoped slot keys supporting Explore Mode (no open artifact; `frame.chat` fills main area) and Document Stage Mode (`frame.canvas` takes flexible center stage while `frame.rail` auto-collapses and `frame.chat` docks right without remounting); project files unify into `frame.rail.files` and Settings remains a modal in `frame.overlay`. Preserved surface panels remount under Tiered Surface Governance (`25 P0 Core + 8 P1 Contextual + 15 P1 Advanced` in `parity-checklist.md`), while `ui-plugin-market`, `ui-entry-customization`, `ui-settings-account`, and `ui-settings-session-log` are excluded (FR-009, Principles I & II). The old frame packages are deleted in a single revertible step only after verification against `parity-checklist.md` and an automated reachability check wired into an executed `pnpm` gate that remains a standing invariant after removal (Principles V, VI, IX). The frame owns no durable state: the session log remains the source of truth.

### Design tooling (dev-only)

The FR-010 design is produced with dev-only visual tooling: Paper as the primary cross-platform design canvas, OpenUI for pre-stage generative ideation (output discarded), and optionally Onlook (macOS only) on a throwaway worktree for live checks. None of them is a product or build dependency. The reviewed artifact is `ia-design.md` plus PNG/SVG exports under `design/`; the Paper file is linked, not the sole source. No design-token pipeline is introduced — `ui-theme` remains the sole `--dsw-*` authority. See `.agents/notes/proposed/process/2026-11-18-visual-design-tooling-for-frame-replacement.md`.

## Technical Context

**Language/Version**: TypeScript 5.x (`strict: true`, `noImplicitAny`), ESM everywhere (`"type": "module"`), Node >= 24.9, pnpm workspaces.

**Primary Dependencies**: Cordis (plugin framework), React, the existing `@forwork/client-*` stack (`ui-slots`, `ui-renderer`, `ui-theme`, `locale`, `store`), Univer (document editor, embedded), Electron (desktop shell).

**Storage**: None new. The frame owns no durable state; the session log (session packages) and the filesystem seam remain the only persistence.

**Testing**: Vitest — `pnpm run test:gui` (inner loop), `pnpm run test:coverage` (per-file 100% gate), keyless recorded-session snapshots `DSH_SNAPSHOT=replay pnpm run test:web`, `pnpm run typecheck`, `pnpm run lint`, `pnpm run verify-client-ui-i18n`.

**Target Platform**: Windows and macOS Electron desktop (independently signed); the client stack also builds for Web (`apps/web`).

**Project Type**: Desktop app (Electron) + web GUI, plugin/slot composition.

**Performance Goals**: No measurable regression versus the current frame on startup and first render, measured as a recorded baseline before the swap and a comparison after it on both desktop platforms (Windows and macOS); keep interaction (drag, panel resize) responsive with reduced-motion support.

**Constraints**: Additive-first then single revertible deletion (Principles V, IX); locale-owned copy; slot/export discipline (`packages/client/AGENTS.md`); no literal colors or Tailwind; per-file 100% coverage; ESM-only.

**Scale/Scope**: ~50 existing `@forwork/client-*` packages; 48 retained surfaces under Tiered Surface Governance (25 P0 Core + 8 P1 Contextual + 15 P1 Advanced) and 4 excluded (`ui-plugin-market`, `ui-entry-customization`, `ui-settings-account`, `ui-settings-session-log`); two desktop platforms.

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

**Structure Decision**: The new frame lands as a new `@forwork/client-ui-frame` package (additive). The old frame packages (`ui-layout`, `ui-sidebar`, `ui-sidebar-right`, `ui-dockkit`) along with `ui-plugin-market` and `ui-entry-customization` are deleted in the single revertible removal step after verification (`ia-design.md` §11, `contracts/frame-slots.md`). Retained panel packages are preserved and remounted through slots according to Tiered Surface Governance (`parity-checklist.md`); `ui-settings-account` and `ui-settings-session-log` are unwired from the ForWork desktop shell (Constitution Principles I & II).

## Complexity Tracking

No Constitution Check violations; no entries.
