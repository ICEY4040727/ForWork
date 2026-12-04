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

- [ ] T001 Create the `@forwork/client-ui-frame` package skeleton — `packages/client/ui-frame/package.json` (scope `@forwork/client-ui-frame`, exports `.`/`./client`/`./src/*`/`./package.json`, `dsh.client` manifest, `files` list), `tsconfig.json` (extends `tsconfig.base.client.json`, workspace `references`), `tsdown.config.ts` (`clientBundle(import.meta.dirname, ['lib/types/index.js'])`), `src/index.ts` (empty node-half apply), `src/css-modules.d.ts`, `README.md` with the Model Experience section.
- [ ] T002 Register the package in the three required surfaces: a `references` entry in `packages/client/tsconfig.client.json`, a `dsh.client` row in `packages/bundle/web-app/cordis.patch.yml`, and a dependency in `packages/bundle/web-app/package.json`.
- [ ] T003 [P] Add the `dsh.client` manifest with `platform: 'web'` and `./client` export, and set `immediately` only if the frame is a stage-one-prefetch row (default `false`).

---

## Phase 2: Foundational (Blocking Prerequisites)

**Purpose**: The design artifacts FR-010 requires before any frame implementation, plus the review gate that blocks implementation.

**⚠️ CRITICAL**: No user story work can begin until this phase is complete.

- [ ] T004 Confirm the shipped-surface inventory (FR-010a) seeded in `specs/002-replace-desktop-frame/surface-inventory.md` and maintain the tiered `specs/002-replace-desktop-frame/parity-checklist.md` (25 P0 Core Office, 8 P1 Contextual, 15 P1 Advanced, 3 Excluded alongside `ui-plugin-market`) — one row per surface with tier, new-frame seat, and the verification command that proves reachability or exclusion.
- [ ] T005 Produce and record the reviewed Stage-Adaptive Office Workbench IA/layout design (FR-010b) in `specs/002-replace-desktop-frame/ia-design.md` — Explore Mode (`activeCanvasKey === null`) and Document Stage Mode (`activeCanvasKey !== null`), 13 root slots including `frame.rail.files`, modal Settings in `frame.overlay`, no inspector, `ui-dockkit` dropped; keep `specs/002-replace-desktop-frame/design-system.md` and the Paper/HTML visual design artifacts synced to the dual-mode layout and 25 P0 Core surfaces.
- [ ] T006 Keep the design-tooling decision record current in `.agents/notes/proposed/process/2026-11-18-visual-design-tooling-for-frame-replacement.md` and record the removal set (`ui-layout`, `ui-sidebar`, `ui-sidebar-right`, `ui-dockkit`, `ui-plugin-market`, `ui-entry-customization`).
- [ ] T007 Review gate: the design owner and engineering sign off `specs/002-replace-desktop-frame/ia-design.md`, `specs/002-replace-desktop-frame/parity-checklist.md`, `specs/002-replace-desktop-frame/data-model.md`, `specs/002-replace-desktop-frame/contracts/frame-slots.md`, `specs/002-replace-desktop-frame/contracts/frame-services.md`, and the synced Paper boards covering Explore Mode, Stage Mode, and the 25 P0 Core surfaces, recording the sign-off in `ia-design.md`; this gate blocks all frame implementation tasks. The frame-services contract MUST name replacements for `ctx.layout`, `ctx.sidebarRightTabs`, and `ctx.sidebarRight`, define `ArtifactTab`/`ActiveDocumentSelection` objects, and resolve T017's selection-pill capability as in scope (FR-007a/FR-008a) or formally amend US2/SC-005 before implementation.

**Checkpoint**: Design artifacts reviewed and signed off — frame implementation can begin.

---

## Phase 3: User Story 1 - New Frame Becomes the Desktop Shell (Priority: P1) 🎯 MVP

**Goal**: The desktop client renders the new Stage-Adaptive Office Workbench frame as its sole shell, breaking the old layout and IA, with all 25 P0 Core Office surfaces in primary chrome, 8 P1 Contextual surfaces on demand, and 15 P1 Advanced surfaces via `/` commands or Settings → Advanced, while excluding `ui-plugin-market`, `ui-entry-customization`, `ui-settings-account`, and `ui-settings-session-log`.

**Independent Test**: Launch the app with the new frame active; confirm Explore Mode and Stage Mode transitions (zero `ui-conversation` remount), unified project files in `frame.rail.files`, modal Settings in `frame.overlay`, and reachability of all retained surfaces without relying on the old frame.

### Implementation for User Story 1

- [ ] T008 [US1] Register the `root` slot and declare the frame's 13 root-scoped child slots per `ia-design.md` §6 and `contracts/frame-slots.md` in `packages/client/ui-frame/src/client/apply.ts`.
- [ ] T009 [P] [US1] Implement the Stage-Adaptive layout container (the `AppFrame` replacement) in `packages/client/ui-frame/src/client/frame.tsx`, keeping fixed `[frame.rail] [frame.canvas] [frame.chat]` DOM order so `frame.chat` never remounts across Explore (`frame.canvas` `0px`, `frame.chat` `flex: 1` with `800px` measure) and Stage (`frame.canvas` `flex: 1` `≥640px`, `frame.chat` `400px` resizable `340–520px` / collapsible) transitions, with active-only `frame.status` and `frame.overlay`.
- [ ] T010 [P] [US1] Implement the unified project rail in `packages/client/ui-frame/src/client/navigation.tsx`, mounting `frame.rail.workspaces`, `frame.rail.files`, and the bottom `frame.rail.settings` modal trigger, with auto-collapse on initial Explore → Stage entry unless `navigationPinned` is `true` and zero top-level `Schedules`/`Plugins` rows.
- [ ] T011 [P] [US1] Implement the `FramePresentationState` declared store in `packages/client/ui-frame/src/client/store.ts` per `data-model.md`: `activeCanvasKey` is a derived getter from `ctx.canvas.activeTab.definitionId` (never stored); `activeTabIdBySession`, `navigationCollapsed`, `navigationCollapsedReason`, `navigationPinned`, `chatPanelOpen`, and `chatPanelWidth` are writable, non-durable fields; `canvasTabOrder` is removed in favor of controller-owned tab order.
- [ ] T011a [US1] Provide the injected services in `packages/client/ui-frame/src/client/services.ts` and, where definitions live with their owner, `packages/client/ui-office-editor/src/client/definition.ts` per `contracts/frame-services.md`: `ctx.frameNavigation` (including `beginNavigation()` cancellation), `ctx.canvasTabs` (two-stage registration with `extension > builtin > fallback`, `scope`, keyed body/title/header seats), `ctx.canvas` (`openTabs`, `openResourceIn`, `activateTab`, `closeTab` with handler veto/flush/durable close, `registerCloseHandler`), and `ctx.canvasSelection`. Add the service name patterns to `scripts/verify-frame-removal.ts` (T021) so old names become unreachable, not merely aliased.
- [ ] T012 [P] [US1] Implement the window-chrome seats and theme presentation in `packages/client/ui-frame/src/client/chrome.tsx`, publishing the `--dsh-frame-*` clearance and dual-mode geometry variables that panels read.
- [ ] T013 [US1] Remount retained surfaces through slots per `parity-checklist.md` — wire `ui-conversation` into `frame.chat`, `ui-workspace` into `frame.rail.workspaces`, `ui-sidebar-files` into `frame.rail.files`, `ui-office-editor` and `ui-sidebar-documentpreview` into `frame.canvas.tab`, `ui-jobs` into active-only `frame.status`, `ui-settings-general` and Settings sections into `frame.overlay` (modal, with `deepseek-official` onboarding stripped and `ui-settings-account` / `ui-settings-session-log` unwired), and P1 Contextual / P1 Advanced surfaces into their on-demand `/` and Settings → Advanced paths (depends on T008).
- [ ] T014 [US1] Route all new frame copy through typed locale dictionaries (en + zh) in `packages/client/ui-frame/src/client/locale.ts`, so `verify-client-ui-i18n` passes.
- [ ] T015 [US1] Verify US1: launch the **desktop app on Windows and macOS** and confirm Explore ↔ Stage transitions, all 48 retained surfaces in `parity-checklist.md` (with P0 Core in primary chrome and P1 Advanced out of default headers/rail), and exclusion of the 4 out-of-scope surfaces; `pnpm forwork web` remains the dev inner loop; `pnpm run test:gui`, `pnpm run typecheck`, and `DSH_SNAPSHOT=replay pnpm run test:web`.
- [ ] T016 [US1] Capture a startup-to-first-render baseline of the old frame on Windows and macOS desktop before the swap, then re-measure with the new frame after US1 and record the before/after evidence in the PR; no measurable regression per plan.md Performance Goals.

**Checkpoint**: User Story 1 is a functioning, independently demonstrable shell.

---

## Phase 4: User Story 2 - Core Capabilities Work Through the New Frame (Priority: P2)

**Goal**: Open, edit, and save documents and converse with the agent entirely within the new frame, with no regression to existing behavior and smooth office co-editing context between `frame.canvas` and `frame.chat`.

**Independent Test**: With the new frame active, open a `.docx`/`.xlsx` from `frame.rail.files`, select a range, edit, save, and run an agent conversation; verify lossless, version-guarded saves, active selection context pill in `frame.chat`, and unchanged session-log behavior.

### Implementation for User Story 2

- [ ] T017 [US2] Implement and verify the `ui-office-editor` migration per `contracts/frame-services.md`: `.docx`/`.docm`/`.xlsx`/`.xlsm` open into `frame.canvas.tab` through `ctx.canvasTabs`/`ctx.canvas` (definition, keyed body/title/header seats, `scope: 'session'`, dirty-close veto with `flushDraft`/`warnClose`/`closeDocument`, legacy-format `replaceTab`), publish `ActiveDocumentSelection` via injected `ctx.canvasSelection`, and confirm `ui-reference` consumes it in `frame.chat` without importing the editor; save losslessly with version guards.
- [ ] T018 [US2] Verify the agent conversation (`ui-conversation`) and its session log behave as before the swap through the new frame, and verify Explore ↔ Stage transitions never unmount `ui-conversation` or drop composer drafts/streaming state.
- [ ] T019 [US2] Verify the open-document set survives restart (session-log persistence) and restores into Document Stage Mode with no frame-owned durable state, per FR-007.
- [ ] T020 [US2] Run the core-journey validation from `quickstart.md` US2 on the desktop app on Windows and macOS (lossless save, version guards, agent conversation, active selection context) and `pnpm run test:gui`.

**Checkpoint**: User Stories 1 and 2 both work; core jobs are preserved through the new frame.

---

## Phase 5: User Story 3 - Old Frame Is Completely Removed (Priority: P3)

**Goal**: Delete the old frame (and retired/out-of-scope packages) in a single revertible step; after removal, no shipped surface reaches the old frame, and the app still works end to end.

**Independent Test**: After the removal step, run the reachability check (zero old-frame references) and a full launch/edit/save/chat pass; revert the step and confirm no data loss.

### Implementation for User Story 3

- [ ] T021 [US3] Implement the removal reachability check `scripts/verify-frame-removal.ts` and wire it into a `package.json` script plus the aggregate verify gate: it MUST scan (a) direct imports of removed packages (`@forwork/client-ui-layout`, `@forwork/client-ui-sidebar`, `@forwork/client-ui-sidebar-right`, `@forwork/client-ui-dockkit`, `@forwork/client-ui-plugin-market`, `@forwork/client-ui-entry-customization`) in shipped client sources, (b) dependency rows in published manifests, (c) `cordis.patch.yml` bundle wiring rows (not tests or docs), and (d) old injected service names `ctx.layout`, `ctx.sidebarRight`, `ctx.sidebarRightTabs` per FR-006/FR-007a; include a negative test that plants a reference and proves the check rejects it; after the removal this check remains a standing invariant that removed client packages and service names stay unreferenced.
- [ ] T022 [US3] Delete the old frame packages `packages/client/ui-layout`, `packages/client/ui-sidebar`, `packages/client/ui-sidebar-right`, and `packages/client/ui-dockkit` (per `ia-design.md` §11) in one revertible commit, removing their rows from `packages/bundle/web-app/cordis.patch.yml`, `packages/bundle/web-app/package.json`, `packages/client/tsconfig.client.json`, and any remaining references.
- [ ] T023 [US3] Remove `packages/client/ui-plugin-market` and `packages/client/ui-entry-customization` and unwire `ui-settings-account` and `ui-settings-session-log` from desktop bundle configuration (FR-009, Constitution Principles I & II), in the same removal step.
- [ ] T024 [US3] Run `scripts/verify-frame-removal.ts` to zero, run the full launch/edit/save/chat pass on Windows and macOS, and verify reverting the removal commit restores a working product with no data loss.

**Checkpoint**: Old frame and excluded surfaces are gone; the product works end to end and the removal is revertible.

---

## Phase 6: Polish & Cross-Cutting Concerns

**Purpose**: Repository-wide gates and durable documentation after all stories.

- [ ] T025 [P] Run the full gates: `pnpm run test:coverage` (per-file 100% on new `ui-frame` sources), `pnpm run lint`, `pnpm run typecheck`, `pnpm run verify-client-ui-i18n`, `pnpm run verify-forwork-identity`.
- [ ] T026 [P] Update documentation: the surface table in `packages/client/README.md` (add `ui-frame`, remove deleted packages), the web-client subsystem docs, and `docs/upgrade-guide/` entry for the removed packages and IA break (per dsh-create-upgrade-guide); the upgrade guide MUST record the Stage-Adaptive IA break, the 13-slot external-plugin key break (old `sidebar.*`, `rightbar`, `shell.*`, and old `main` panel keys lose support, per FR-011), the injected service break (`ctx.layout`, `ctx.sidebarRight`, `ctx.sidebarRightTabs` → `ctx.frameNavigation`, `ctx.canvas`, `ctx.canvasTabs`, per `contracts/frame-services.md`), project files unifying into `frame.rail.files`, and the demotion of coding-harness surfaces to `/` commands and Settings → Advanced.
- [ ] T027 Run the `quickstart.md` end-to-end validation and confirm SC-001 through SC-005.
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

- The frame's `root` registration and 13 slot declarations (T008) precede the surface remount (T013).
- Layout/navigation/store/chrome are parallelizable (different files) once the IA design exists.
- Verification closes each story before the next priority begins.

### Parallel Opportunities

- All Setup tasks marked [P] can run in parallel.
- In US1, T009–T012 are [P] (different files) after T008's slot declarations.
- In Polish, T025 and T026 are [P].
- US1 must finish before US2/US3, so the stories are sequential here (staffing is secondary to the additive-first gate).

---

## Parallel Example: User Story 1

```text
# After the IA design (T005) and root/slot declarations (T008):
Task: "Implement the Stage-Adaptive layout container in packages/client/ui-frame/src/client/frame.tsx"
Task: "Implement the unified project rail in packages/client/ui-frame/src/client/navigation.tsx"
Task: "Implement the FramePresentationState store in packages/client/ui-frame/src/client/store.ts"
Task: "Implement window-chrome seats and theme presentation in packages/client/ui-frame/src/client/chrome.tsx"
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
