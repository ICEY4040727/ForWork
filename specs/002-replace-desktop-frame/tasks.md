---
description: "Task list for feature implementation"
---

# Tasks: Replace Desktop UI Frame

**Input**: Design documents from `/specs/002-replace-desktop-frame/` (updated 2026-12-03 for the Stage-Adaptive Office Workbench IA)

**Prerequisites**: plan.md (required), spec.md (required for user stories), research.md, data-model.md, contracts/, quickstart.md

**Tests**: Not authored as separate TDD tasks (not requested in the spec). Each phase closes with verification tasks that run the repository's existing quality gates (`test:gui`, coverage, typecheck, snapshot), which the repo mandates for any GUI change.

**Organization**: Tasks are grouped by user story to enable independent implementation and testing of each story.

## Format: `[ID] [P?] [Story] Description`

- **[P]**: Can run in parallel (different files, no dependencies)
- **[Story]**: Which user story this task belongs to (e.g., US1, US2, US3)
- Include exact file paths in descriptions

## Path Conventions

- New frame package: `packages/client/ui-frame/` (per plan.md)
- Feature design artifacts: `specs/002-replace-desktop-frame/`
- Verification script: `scripts/verify-frame-removal.ts`

---

## Phase 1: Setup (Shared Infrastructure)

**Purpose**: Package skeleton and registration surfaces for the new frame package.

- [x] T001 Verify and update the `@forwork/client-ui-frame` package skeleton (verify the existing initial package scaffold in `packages/client/ui-frame/` against the Stage-Adaptive spec) — `packages/client/ui-frame/package.json` (scope `@forwork/client-ui-frame`, exports `.`/`./client`/`./src/*`/`./package.json`, `dsh.client` manifest with `platform: 'web'` and `immediately: false`, `files` list), `tsconfig.json` (extends `tsconfig.base.client.json`, workspace `references`), `tsdown.config.ts` (`clientBundle(import.meta.dirname, ['lib/types/index.js'])`), `src/index.ts` (empty node-half apply), `src/css-modules.d.ts`, `README.md` with the Model Experience section.
- [x] T002 Register `@forwork/client-ui-frame` in the three required surfaces (updating the existing scaffold wiring): a `references` entry in `tsconfig.client.json`, a `dsh.client` row in `packages/bundle/web-app/cordis.patch.yml` with `disabled: true` during the additive window (avoiding a `root` slot collision with `ui-layout`), and a dependency in `packages/bundle/web-app/package.json`.
- [x] T003 Create the additive coexistence overlay `packages/client/ui-frame/frame-preview.overlay.yml` that sets `disabled: true` on `ui-layout`, `ui-sidebar`, and `ui-sidebar-right` and `disabled: false` on `ui-frame` (`@forwork/client-ui-frame`), enabling independent US1/US2 verification via `--patch` while the old frame remains active by default (depends on T002).

---

## Phase 2: Foundational (Blocking Prerequisites)

**Purpose**: The design artifacts FR-010 requires before any frame implementation, plus the review gate that blocks implementation.

**⚠️ CRITICAL**: No user story work can begin until this phase is complete.

- [x] T004 Confirm the shipped-surface inventory (FR-010a) seeded in `specs/002-replace-desktop-frame/surface-inventory.md` and maintain the tiered `specs/002-replace-desktop-frame/parity-checklist.md` (51 inventoried product surfaces = 48 retained [25 P0 Core Office + 8 P1 Contextual + 15 P1 Advanced] + 3 Excluded [`ui-entry-customization`, `ui-settings-account`, `ui-settings-session-log`], plus separately removed `ui-plugin-market` = 4 excluded total) — one row per surface with tier, new-frame seat, and the verification command that proves reachability or exclusion. — Done 2026-12-19: `surface-inventory.md` and `parity-checklist.md` confirmed at 51 inventoried surfaces (48 retained: 25 P0 Core + 8 P1 Contextual + 15 P1 Advanced; 4 excluded including `ui-plugin-market`).
- [x] T005 Produce and record the reviewed Stage-Adaptive Office Workbench IA/layout design (FR-010b) in `specs/002-replace-desktop-frame/ia-design.md` — Explore Mode (`activeCanvasKey === null`) and Document Stage Mode (`activeCanvasKey !== null`), 12 root-scoped slots plus 3 keyed child seats (`frame.canvas.tab.body`, `frame.canvas.tab.title`, `frame.canvas.tab.header` — 15 declared slot keys total), project → session rail, `files` canvas tab, modal Settings in `frame.overlay`, no inspector, `ui-dockkit` dropped; keep `specs/002-replace-desktop-frame/design-system.md` and the Paper visual design artifact synced to the dual-mode layout and 25 P0 Core surfaces; the HTML file is a read-only export snapshot, not a second visual source. — Done 2026-12-19: `ia-design.md` (Stage-Adaptive, 15 slot keys, modal Settings in `frame.overlay`, no inspector), `design-system.md`, and `design/new-frame-final.html` (synced dual-mode HTML reference; owner visual sign-off remains T007). — Updated 2026-12-20 (owner annotations D1–D5): project → session tree rail, `frame.rail.files` removed and `ui-sidebar-files` becomes the `files` canvas tab, Explore chat column `min(100% − 2 × 32px gutter, 1280px)` in a single visual container; `ia-design.md`, `design-system.md`, and Paper synced, owner visual sign-off remains T007; per v1.2 (2026-12-22) `design/new-frame-final.html` is regenerated from 4 Paper `export_jsx` artboards as a read-only preview snapshot.
- [x] T006 Keep the design-tooling decision record current in `.agents/notes/proposed/process/2026-11-18-visual-design-tooling-for-frame-replacement.md` and record the removal set (`ui-layout`, `ui-sidebar`, `ui-sidebar-right`, `ui-dockkit`, `ui-plugin-market`, `ui-entry-customization`). — Done 2026-12-19: note updated (EN + ZH) with the 6-package removal set, the synced dual-mode HTML artifact form, and the 10 `†` token path through `ui-theme`.
- [ ] T007 Review gate: the design owner and engineering sign off `specs/002-replace-desktop-frame/ia-design.md`, `specs/002-replace-desktop-frame/parity-checklist.md`, `specs/002-replace-desktop-frame/data-model.md`, `specs/002-replace-desktop-frame/contracts/frame-slots.md`, `specs/002-replace-desktop-frame/contracts/frame-services.md`, and the Paper boards as the sole visual layer (4 D1–D5 main artboards covering Explore Mode, Stage Mode, files tab and modal Settings; the committed HTML file is only their read-only export preview), recording the sign-off in `ia-design.md`; this gate blocks all frame implementation tasks. T007 signs off on contract completeness — verifying replacements for `ctx.layout`, `ctx.sidebarRightTabs`, and `ctx.sidebarRight` (`ctx.frameNavigation`, `ctx.canvasTabs`, `ctx.canvas`), `ArtifactTab` and `CanvasTabActions`, and the committed `ActiveDocumentSelection` + `ctx.canvasSelection` selection-pill contract in `spec.md` FR-008a/US2/SC-005 — rather than reopening scope.

**Checkpoint**: Design artifacts reviewed and signed off — frame implementation can begin.

---

## Phase 3: User Story 1 - New Frame Becomes the Desktop Shell (Priority: P1) 🎯 MVP

**Goal**: The desktop client renders the new Stage-Adaptive Office Workbench frame as its sole shell, breaking the old layout and IA, with all 48 retained surfaces out of 51 inventoried product surfaces reachable in their designated tier (25 P0 Core Office in primary chrome, 8 P1 Contextual on demand, 15 P1 Advanced via `/` commands or Settings → Advanced), while excluding all 4 out-of-scope surfaces (3 inventoried excluded surfaces — `ui-entry-customization`, `ui-settings-account`, `ui-settings-session-log` — plus separately removed `ui-plugin-market`).

**Independent Test**: Launch the app with the new frame active; confirm Explore Mode and Stage Mode transitions (zero `ui-conversation` remount), project files in the `files` canvas tab (`ctx.canvas.openPage('files', sessionId)`), modal Settings in `frame.overlay`, and reachability of all retained surfaces without relying on the old frame.

### Implementation for User Story 1

- [ ] T008 [US1] Register the `root` slot and declare the frame's 12 root-scoped slots plus the 3 keyed child seats under `frame.canvas` (`frame.canvas.tab.body`, `frame.canvas.tab.title`, `frame.canvas.tab.header` — 15 declared slot keys total, with `frame.canvas.tab` declared as a `list` root slot for optional strip chrome while tab chips render from `ctx.canvas.openTabs`) per `ia-design.md` §6, `contracts/frame-slots.md`, and `contracts/frame-services.md` in `packages/client/ui-frame/src/client/apply.ts`.
- [x] T008a [P] [US1] Add the 10 `†` tokens from `specs/002-replace-desktop-frame/design-system.md` (`--dsw-alias-bubble-user`, `--dsw-alias-bubble-assistant`, `--dsw-alias-accent`, `--dsw-alias-doc-surface`, `--dsw-glass-window`, `--dsw-glass-panel`, `--dsw-glass-canvas`, `--dsw-glass-line`, `--dsw-glass-shadow`, `--dsh-radius-control`) to `packages/client/ui-theme` (`packages/client/ui-theme/src/styles/design-platform.css` static entries plus semantic aliases in one change; v1 typography uses shipped Montserrat `300/400/500`).
- [ ] T009 [P] [US1] Implement the Stage-Adaptive layout container (the `AppFrame` replacement) in `packages/client/ui-frame/src/client/frame.tsx`, keeping fixed `[frame.rail] [frame.canvas] [frame.chat]` DOM order so `frame.chat` never remounts across Explore (`frame.canvas` `0px`, `frame.chat` `flex: 1` as a single visual container with a centered column `min(100% − 2 × --dsh-frame-chat-gutter, --dsh-frame-chat-measure-max)` = `min(100% − 64px, 1280px)` and no chat header) and Stage (`frame.canvas` `flex: 1` `≥640px`, `frame.chat` `400px` resizable `340–520px` / collapsible with only a compact `≤40px` title line) transitions, with active-only `frame.status` and `frame.overlay` (depends on T008, T008a).
- [ ] T010 [P] [US1] Implement the unified project rail in `packages/client/ui-frame/src/client/navigation.tsx`, mounting `frame.rail` (top brand/rail list), `frame.rail.workspaces` (Claude Code–style project → session tree: brand header, New Session, Add Project, expandable projects with nested sessions sorted by recency, project-row hover actions and `⋯` menu, no workspace switcher, no Ungrouped group — its removal and multi-folder projects are reserved for spec 007), and the bottom `frame.rail.settings` modal trigger, with auto-collapse on initial Explore → Stage entry unless `navigationPinned` is `true` and zero top-level `Schedules`/`Plugins` rows (depends on T008, T008a).
- [ ] T011 [P] [US1] Implement the `FramePresentationState` declared store in `packages/client/ui-frame/src/client/store.ts` per `specs/002-replace-desktop-frame/data-model.md`: `FramePresentationState.activeCanvasKey` is a derived getter from `ctx.canvas.activeTab.definitionId` (never stored); `FramePresentationState.activeTabIdBySession`, `FramePresentationState.navigationCollapsed`, `FramePresentationState.navigationCollapsedReason`, `FramePresentationState.navigationPinned`, `FramePresentationState.chatPanelOpen`, and `FramePresentationState.chatPanelWidth` are writable, non-durable fields; `canvasTabOrder` is omitted in favor of controller-owned tab order.
- [ ] T011a [US1] Provide the injected services in `packages/client/ui-frame/src/client/services.ts` and, where definitions live with their owner, `packages/client/ui-office-editor/src/client/definition.ts` per `contracts/frame-services.md` and `specs/002-replace-desktop-frame/data-model.md` (depends on T008, T011): `ctx.frameNavigation` (including `beginNavigation()` cancellation and `openSurface(surfaceId)`), `ctx.canvasTabs` (two-stage registration with `extension > builtin > fallback`, `scope`, keyed `frame.canvas.tab.{body,title,header}` seats), `ctx.canvas` (`openTabs`, `activeTab`, `openResourceIn`, `openPage`, `activateTab`, `closeTab` with handler veto/flush/durable close, `registerCloseHandler`) exposing `ArtifactTab` descriptors enforcing every constrained field in `specs/002-replace-desktop-frame/data-model.md` (`ArtifactTab.tabId`, `ArtifactTab.definitionId`, `ArtifactTab.kind`, `ArtifactTab.contentId`, `ArtifactTab.title`, `ArtifactTab.scope` (`'session' | 'global'`), `ArtifactTab.sessionId` (`string | null`), `ArtifactTab.keepMounted`, `ArtifactTab.replaceable`, `ArtifactTab.dirty`) and `CanvasTabActions` (`tab.actions.openResource(address, { replaceTab: true })` binding `tab.sessionId` and `tab.tabId` to `ctx.canvas.openResourceIn`), and `ctx.canvasSelection` enforcing every `ActiveDocumentSelection` field in `specs/002-replace-desktop-frame/data-model.md` (`ActiveDocumentSelection.sessionId`, `ActiveDocumentSelection.tabId`, `ActiveDocumentSelection.documentId`, `ActiveDocumentSelection.address`, `ActiveDocumentSelection.kind` (`'sheet-range' | 'doc-range' | 'pdf-page' | 'text-range'`), `ActiveDocumentSelection.locator`, `ActiveDocumentSelection.label`) with inactive-tab publish no-op, `clear(tabId)` on tab close and session switch, and zero session-log writes. Add the old service name patterns to `scripts/verify-frame-removal.ts` (T021) so old names become unreachable, not merely aliased.
- [ ] T012 [P] [US1] Implement the window-chrome seats and theme presentation in `packages/client/ui-frame/src/client/chrome.tsx`, publishing the `--dsh-frame-*` clearance and dual-mode geometry variables that panels read (depends on T008, T008a).
- [ ] T013 [US1] Remount retained surfaces through slots per `parity-checklist.md` (depends on T008, T008a, T011a) — wire `ui-conversation` into `frame.chat`, `ui-workspace` into `frame.rail.workspaces` (plus dialogs/toasts in `frame.overlay`), `ui-brand-official` into `frame.rail` (`list`, top of rail above `frame.rail.workspaces`, not `frame.rail.workspaces`), `ui-sidebar-files` as the builtin `files` canvas tab definition (`kind: 'files'`, `scope: 'session'`, priority `builtin`, opened via `ctx.canvas.openPage('files', sessionId)`, title `文件 · <project name>`, rows grouped by folder), `ui-office-editor` and `ui-sidebar-documentpreview` into `frame.canvas.tab` and keyed `frame.canvas.tab.{body,title,header}` seats, `ui-jobs` into active-only `frame.status`, `ui-schedule` `schedule.delete-toast` into `frame.overlay` (retaining `sidebar.session.row.leading`/`.hover` inside `ui-workspace`'s internal session-row slots under `frame.rail.workspaces`), `ui-settings-general` and Settings sections into `frame.overlay` modal (with `host-release-change` in `frame.overlay`, `sidebar.toggle.badge` in `frame.rail.settings`, `deepseek-official` onboarding stripped, and `ui-settings-account` / `ui-settings-session-log` unwired), disable/exclude `ui-chat` `chat.quota-notice` per FR-009, and wire P1 Contextual surfaces into their on-demand slots.
- [ ] T013a [US1] Migrate all `ctx.layout` callers across the ~40 client source files (including `ui-workspace`'s `beginNavigation()`, `rootInfo`, and `--dsh-sidebar-*` CSS geometry variables) onto `ctx.frameNavigation` and `--dsh-frame-*` per `contracts/frame-services.md` (depends on T011a, T012).
- [ ] T013b [US1] Migrate all remaining non-Office `ctx.sidebarRight` / `ctx.sidebarRightTabs` callers across the ~20 client source files (`ui-sidebar-files`, `ui-sidebar-documentpreview`, `ui-deliverables`, `ui-plan`, `ui-subagent`, `ui-schedule`, `ui-sidebar-browser`, `ui-sidebar-terminal`) onto `ctx.canvas` / `ctx.canvasTabs` and `frame.canvas.tab.{body,title,header}` per `contracts/frame-services.md` (depends on T008, T011a).
- [ ] T013c [P] [US1] Wire `ctx.frameNavigation.openSurface(surfaceId)` and `/` command routes in `ui-commands` for all demoted P1 Advanced surfaces (`/trajectory`, `/goal`, `/preset`, `/team`, `/schedule`, `/browser`, `/terminal`) plus Settings → Advanced paths per `parity-checklist.md` (depends on T011a).
- [ ] T014 [US1] Route all new frame copy through typed locale dictionaries (en + zh) in `packages/client/ui-frame/src/client/locale.ts`, so `verify-client-ui-i18n` passes.
- [ ] T015 [US1] Verify US1 during the additive window: launch the **desktop app on Windows and macOS** with `--patch packages/client/ui-frame/frame-preview.overlay.yml` and confirm Explore ↔ Stage transitions, all 48 retained surfaces out of 51 inventoried product surfaces in `parity-checklist.md` (25 P0 Core in primary chrome, 8 P1 Contextual on demand, 15 P1 Advanced via `/` or Settings → Advanced out of default headers/rail), and exclusion of all 4 out-of-scope surfaces (3 inventoried excluded surfaces — `ui-entry-customization`, `ui-settings-account`, `ui-settings-session-log` — plus separately removed `ui-plugin-market`); `pnpm forwork web --patch packages/client/ui-frame/frame-preview.overlay.yml` remains the dev inner loop; run `pnpm run test:gui`, `pnpm run typecheck`, and `DSH_SNAPSHOT=replay pnpm run test:web`.
- [ ] T016 [US1] Verify `SC-006` performance criteria: record ≥5 cold desktop launches on Windows and macOS against the default old frame before switching to `packages/client/ui-frame/frame-preview.overlay.yml` (and before T022 deletion), then re-measure ≥5 cold launches on the new frame after US1 (T015) and record the before/after measurements in the PR; verify `p50` startup-to-first-render regresses by `≤10%` or `≤100ms` (whichever is smaller) and Stage-mode drag/resize maintains `≤16.6ms` frame pacing with `prefers-reduced-motion: reduce`.

**Checkpoint**: User Story 1 is a functioning, independently demonstrable shell.

---

## Phase 4: User Story 2 - Core Capabilities Work Through the New Frame (Priority: P2)

**Goal**: Open, edit, and save documents and converse with the agent entirely within the new frame, with no regression to existing behavior and smooth office co-editing context between `frame.canvas` and `frame.chat`.

**Independent Test**: With the new frame active, open a `.docx`/`.xlsx` from the `files` canvas tab, select a range, edit, save, and run an agent conversation; verify lossless, version-guarded saves, active selection context pill in `frame.chat`, and unchanged session-log behavior.

### Implementation for User Story 2

- [ ] T017 [US2] Implement and verify the `ui-office-editor` migration per `contracts/frame-services.md` and `specs/002-replace-desktop-frame/data-model.md`: `.docx`/`.docm`/`.xlsx`/`.xlsm` open into `frame.canvas.tab` through `ctx.canvasTabs`/`ctx.canvas` (definition, keyed `frame.canvas.tab.{body,title,header}` seats, dirty-close veto with `flushDraft(tab.tabId)`/`warnClose(tab.tabId)`/`closeDocument`, legacy-format `tab.actions.openResource(address, { replaceTab: true })`) populating and respecting every `ArtifactTab` field in `specs/002-replace-desktop-frame/data-model.md` (`ArtifactTab.tabId`, `ArtifactTab.definitionId`, `ArtifactTab.kind`, `ArtifactTab.contentId`, `ArtifactTab.title`, `ArtifactTab.scope`, `ArtifactTab.sessionId`, `ArtifactTab.keepMounted`, `ArtifactTab.replaceable`, `ArtifactTab.dirty`), publish every `ActiveDocumentSelection` field from `specs/002-replace-desktop-frame/data-model.md` (`ActiveDocumentSelection.sessionId`, `ActiveDocumentSelection.tabId`, `ActiveDocumentSelection.documentId`, `ActiveDocumentSelection.address`, `ActiveDocumentSelection.kind`, `ActiveDocumentSelection.locator`, `ActiveDocumentSelection.label`) via injected `ctx.canvasSelection` from `ui-office-editor`, and confirm `ui-reference` consumes, attaches, and dismisses the pill locally in `frame.chat` without importing the editor or logging selection-only events; save losslessly with version guards.
- [ ] T018 [US2] Verify the agent conversation (`ui-conversation`) and its session log behave as before the swap through the new frame, and verify Explore ↔ Stage transitions never unmount `ui-conversation` or drop composer drafts/streaming state.
- [ ] T019 [US2] Verify the open-document set survives restart (session-log persistence) and restores into Document Stage Mode with no frame-owned durable state, per FR-007.
- [ ] T020 [US2] Run the core-journey validation from `quickstart.md` US2 on the desktop app on Windows and macOS with `--patch packages/client/ui-frame/frame-preview.overlay.yml` (lossless save, version guards, agent conversation, active selection context) and `pnpm run test:gui`.

**Checkpoint**: User Stories 1 and 2 both work; core jobs are preserved through the new frame.

---

## Phase 5: User Story 3 - Old Frame Is Completely Removed (Priority: P3)

**Goal**: Delete the old frame (and retired/out-of-scope packages) in a single revertible step; after removal, no shipped surface reaches the old frame, and the app still works end to end.

**Independent Test**: After the removal step, run the reachability check (zero old-frame references) and a full launch/edit/save/chat pass; revert the step and confirm no data loss.

### Implementation for User Story 3

- [ ] T021 [US3] Implement the removal reachability check `scripts/verify-frame-removal.ts` and wire it into a `package.json` script plus the aggregate verify gate: it MUST scan (a) direct imports of removed packages (`@forwork/client-ui-layout`, `@forwork/client-ui-sidebar`, `@forwork/client-ui-sidebar-right`, `@forwork/client-ui-dockkit`, `@forwork/client-ui-plugin-market`, `@forwork/client-ui-entry-customization`) in shipped client sources, (b) dependency rows in published manifests, (c) `cordis.patch.yml` bundle wiring rows for removed packages (not tests or docs), (d) old injected service names `ctx.layout`, `ctx.sidebarRight`, `ctx.sidebarRightTabs` per FR-006/FR-007a, (e) desktop `cordis.patch.yml` wiring confirming excluded `ui-settings-account` and `ui-settings-session-log` are absent, and (f) shipped client sources for residual `--dsh-sidebar-*` CSS variables; include negative tests that plant a reference for every scan category (a)–(f) and prove the check rejects each one; after removal this check remains a standing invariant that removed packages, excluded desktop wiring, old service names, and legacy sidebar CSS variables stay absent.
- [ ] T022 [US3] Delete the old frame packages `packages/client/ui-layout`, `packages/client/ui-sidebar`, `packages/client/ui-sidebar-right`, and `packages/client/ui-dockkit` (per `ia-design.md` §11) together with the temporary additive overlay `packages/client/ui-frame/frame-preview.overlay.yml` in one revertible commit, removing `disabled: true` from the `ui-frame` (`@forwork/client-ui-frame`) row and deleting the old-frame rows from `packages/bundle/web-app/cordis.patch.yml`, `packages/bundle/web-app/package.json`, `tsconfig.client.json`, and any remaining references.
- [ ] T023 [US3] Remove `packages/client/ui-plugin-market` and `packages/client/ui-entry-customization` and unwire `ui-settings-account` and `ui-settings-session-log` from desktop bundle configuration (FR-009, Constitution Principles I & II), in the same removal step.
- [ ] T024 [US3] Run `scripts/verify-frame-removal.ts` to zero, run the full launch/edit/save/chat pass on Windows and macOS, and verify reverting the removal commit restores a working product with no data loss.

**Checkpoint**: Old frame and excluded surfaces are gone; the product works end to end and the removal is revertible.

---

## Phase 6: Polish & Cross-Cutting Concerns

**Purpose**: Repository-wide gates and durable documentation after all stories.

- [ ] T025 [P] Run the full gates: `pnpm run test:coverage` (per-file 100% on new `ui-frame` sources), `pnpm run lint`, `pnpm run typecheck`, `pnpm run verify-client-ui-i18n`, `pnpm run verify-forwork-identity`.
- [ ] T026 [P] Update documentation: the surface table in `packages/client/README.md` (add `ui-frame`, remove deleted packages), the web-client subsystem docs, and `docs/upgrade-guide/` entry for the removed packages and IA break (per dsh-create-upgrade-guide); the upgrade guide MUST record the Stage-Adaptive IA break, the 12 root-scoped slots + 3 keyed child seats (15 declared slot keys) external-plugin key break (old `sidebar.*`, `rightbar`, `shell.*`, and old `main` panel keys lose support, including the removal of `frame.rail.files`, replaced by the `files` canvas tab opened through `ctx.canvas.openPage('files', sessionId)`, per FR-011), the injected service break (`ctx.layout`, `ctx.sidebarRight`, `ctx.sidebarRightTabs` → `ctx.frameNavigation`, `ctx.canvas`, `ctx.canvasTabs`, per `contracts/frame-services.md`), project files moving to the `files` canvas tab (`kind: 'files'`, `scope: 'session'`), and the demotion of coding-harness surfaces to `/` commands and Settings → Advanced.
- [ ] T027 Run the `quickstart.md` end-to-end validation and confirm SC-001 through SC-006 (including the `SC-006` cold-launch `p50` regression limit of `≤10%` or `≤100ms` and Stage-mode `≤16.6ms` drag/resize frame pacing with `prefers-reduced-motion: reduce`).
- [ ] T028 Update removed-package dependencies in `THIRD_PARTY_NOTICES.md` / package manifests if any dependency is dropped, and run `pnpm run hygiene`.

---

## Dependencies & Execution Order

### Phase Dependencies

- **Setup (Phase 1)**: No dependencies — can start immediately.
- **Foundational (Phase 2)**: Depends on Setup — BLOCKS all user stories (FR-010 design-first).
- **User Stories (Phase 3+)**: All depend on Foundational completion. US2 and US3 additionally depend on US1 (the shell must exist before capabilities are verified through it or the old frame is deleted).
- **Polish (Phase 6)**: Depends on all desired user stories being complete.

### User Story Dependencies

- **User Story 1 (P1)**: Starts after Foundational — no other story dependency.
- **User Story 2 (P2)**: Starts after US1 — verifies core capabilities through the new shell.
- **User Story 3 (P3)**: Starts after US1 and US2 — gated deletion (Principle V/IX).

### Within Each User Story

- Setup tasks are sequential: `T001` → `T002` (`disabled: true` wiring) → `T003` (`frame-preview.overlay.yml`).
- In US1, `T008` (`root`, 12 root-scoped slots, and 3 keyed child seats in `apply.ts`) and `T008a` (10 `†` theme tokens in `ui-theme`) start immediately after the T007 sign-off.
- `T009` (`frame.tsx`), `T010` (`navigation.tsx`), and `T012` (`chrome.tsx`) depend on `T008` and `T008a`; `T011` (`store.ts`) implements `FramePresentationState` independently of `T008a`.
- `T011a` (injected services `ctx.frameNavigation`, `ctx.canvasTabs`, `ctx.canvas`, `ctx.canvasSelection`) depends on `T008` and `T011`.
- Surface remount and caller migrations depend on the frame seams: `T013` depends on `T008`, `T008a`, `T011a`; `T013a` (`ctx.layout` and `--dsh-sidebar-*` caller migration) depends on `T011a`, `T012`; `T013b` (non-Office `ctx.sidebarRight` / `ctx.sidebarRightTabs` caller migration) depends on `T008`, `T011a`; `T013c` (`openSurface` + `/` commands in `ui-commands` and Settings → Advanced routes) depends on `T011a`.
- `T014` (`locale.ts`) finishes before `T015` (US1 verification with `frame-preview.overlay.yml`); `T016` captures the pre-swap `SC-006` baseline on the default old frame before switching to `frame-preview.overlay.yml` / before `T022`, and compares after `T015`.
- Verification closes each story before the next priority begins.

### Parallel Opportunities

- Setup tasks `T001`–`T003` are sequential (no `[P]` tasks in Phase 1).
- In US1, `T008a` (`packages/client/ui-theme`) is `[P]` alongside `T008` and `T011` (disjoint packages/files).
- After `T008` and `T008a`, `T009`, `T010`, `T011`, and `T012` are `[P]` (separate files under `packages/client/ui-frame/src/client/`).
- After `T011a`, `T013c` (`ui-commands` and Settings → Advanced surface routing) is `[P]` alongside `T014` (`packages/client/ui-frame/src/client/locale.ts`); `T013`, `T013a`, and `T013b` are not marked `[P]` because they touch overlapping retained client surface packages (`ui-workspace`, `ui-sidebar-files`, `ui-schedule`, etc.) and must be sequenced or partitioned per package.
- In Polish, `T025` and `T026` are `[P]`.
- US1 must finish before US2/US3, so the stories are sequential here (staffing is secondary to the additive-first gate).

---

## Parallel Example: User Story 1

```text
# Immediately after the T007 review gate:
Task T008:  "Declare root, 12 root-scoped slots, and 3 keyed child seats in packages/client/ui-frame/src/client/apply.ts"
Task T008a: "Add the 10 † theme tokens to packages/client/ui-theme/src/styles/design-platform.css"
Task T011:  "Implement the FramePresentationState store in packages/client/ui-frame/src/client/store.ts"

# After T008 and T008a complete:
Task T009:  "Implement the Stage-Adaptive layout container in packages/client/ui-frame/src/client/frame.tsx"
Task T010:  "Implement the unified project rail in packages/client/ui-frame/src/client/navigation.tsx"
Task T012:  "Implement window-chrome seats and --dsh-frame-* geometry in packages/client/ui-frame/src/client/chrome.tsx"

# After T008 and T011 complete (then unblocking T013, T013a, T013b, T013c):
Task T011a: "Provide ctx.frameNavigation, ctx.canvasTabs, ctx.canvas, and ctx.canvasSelection in packages/client/ui-frame/src/client/services.ts"

# After T011a completes (parallelizable with T014; T013/T013a/T013b coordinate shared client packages):
Task T013c: "Wire openSurface(surfaceId) and / command routes in ui-commands + Settings → Advanced"
Task T014:  "Route new frame copy through typed en + zh dictionaries in packages/client/ui-frame/src/client/locale.ts"
```

---

## Implementation Strategy

### MVP First (User Story 1 Only)

1. Complete Phase 1: Setup.
2. Complete Phase 2: Foundational (CRITICAL — the design artifacts and the T007 review gate).
3. Complete Phase 3: User Story 1.
4. **STOP and VALIDATE**: Test US1 independently (Explore ↔ Stage transitions, 25 P0 Core surfaces in primary chrome, P1 surfaces reachable on demand).
5. Demo the new shell before committing to the destructive removal.

### Incremental Delivery

1. Setup + Foundational → design artifacts reviewed.
2. Add User Story 1 → new shell demoable (MVP).
3. Add User Story 2 → core office co-editing jobs verified through the new shell.
4. Add User Story 3 → old frame and excluded surfaces deleted, reachability check green, revertible.
5. Polish → gates green, docs and upgrade guide updated.

---

## Notes

- [P] tasks = different files, no dependencies.
- [Story] label maps each task to a user story for traceability.
- The design-first sequence (FR-010) is a hard gate: do not start T008 before T004/T005 are reviewed and the T007 review gate is signed off.
- The removal step (US3) is one revertible commit; the reachability check (T021) must exist before the deletion (T022).
- Commit after each task or logical group; stop at any checkpoint to validate the story independently.
