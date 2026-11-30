---
description: "Task list for feature implementation"
---

# Tasks: Replace Desktop UI Frame

**Input**: Design documents from `/specs/002-replace-desktop-frame/`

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

- [ ] T004 Confirm the shipped-surface inventory (FR-010a) seeded in `specs/002-replace-desktop-frame/surface-inventory.md`: every shipped `packages/client/ui-*` surface except the plugin market, with its current slot seat; resolve every **verify** row from the package README or registration, then produce `specs/002-replace-desktop-frame/parity-checklist.md` — one row per surface with: surface, new-frame seat, and the verification command that proves it is reachable.
- [ ] T005 Produce and record the reviewed document-first IA/layout design (FR-010b) in `specs/002-replace-desktop-frame/ia-design.md` — rail, canvas, chat, status, and overlay regions, no inspector, `ui-dockkit` dropped; keep `specs/002-replace-desktop-frame/design-system.md` and the design artifacts current, and record that the earlier open questions are resolved.
- [ ] T006 Keep the design-tooling decision record current in `.agents/notes/proposed/process/2026-11-18-visual-design-tooling-for-frame-replacement.md` and record the removal set (the old frame packages to delete).
- [ ] T007 Review gate: the design owner and engineering sign off `specs/002-replace-desktop-frame/ia-design.md` and `specs/002-replace-desktop-frame/parity-checklist.md`, recording the sign-off in `ia-design.md`; this gate blocks all frame implementation tasks.

**Checkpoint**: Design artifacts reviewed and signed off — frame implementation can begin.

---

## Phase 3: User Story 1 - New Frame Becomes the Desktop Shell (Priority: P1) 🎯 MVP

**Goal**: The desktop client renders the new frame (layout, IA, navigation, panel organization) as its sole shell, breaking the old layout and IA, with every shipped surface except the plugin market reachable.

**Independent Test**: Launch the app with the new frame active; confirm the new layout/IA renders and the primary navigation reaches each core surface without relying on the old frame.

### Implementation for User Story 1

- [ ] T008 [US1] Register the `root` slot and declare the frame's child slots per `ia-design.md` in `packages/client/ui-frame/src/client/apply.ts`.
- [ ] T009 [P] [US1] Implement the layout container (the `AppFrame` replacement) in `packages/client/ui-frame/src/client/frame.tsx`, rendering the new IA regions instead of the old three-column layout.
- [ ] T010 [P] [US1] Implement the navigation surface (new IA navigation) in `packages/client/ui-frame/src/client/navigation.tsx`, routing to the canvas and chat slots.
- [ ] T011 [P] [US1] Implement the `FramePresentationState` declared store (active canvas key, navigation collapse, chat panel, canvas tab order) in `packages/client/ui-frame/src/client/store.ts`, non-durable per data-model.md.
- [ ] T012 [P] [US1] Implement the window-chrome seats and theme presentation in `packages/client/ui-frame/src/client/chrome.tsx`, publishing the `--dsh-frame-*` geometry variables main panels read.
- [ ] T013 [US1] Remount preserved surfaces through slots — wire the Conversation surface into `frame.chat` and mount documents/detail views into `frame.canvas` / `frame.canvas.tab`, then the other shipped surfaces into the new frame's declared slots (depends on T008).
- [ ] T014 [US1] Route all new frame copy through typed locale dictionaries (en + zh) in `packages/client/ui-frame/src/client/locale.ts`, so `verify-client-ui-i18n` passes.
- [ ] T015 [US1] Verify US1: launch the **desktop app on Windows and macOS** and confirm the new IA and reachability of every surface except the plugin market; `pnpm forwork web` remains the dev inner loop; `pnpm run test:gui`, `pnpm run typecheck`, and `DSH_SNAPSHOT=replay pnpm run test:web`.
- [ ] T016 [US1] Capture a startup-to-first-render baseline of the old frame on Windows and macOS desktop before the swap, then re-measure with the new frame after US1 and record the before/after evidence in the PR; no measurable regression per plan.md Performance Goals.

**Checkpoint**: User Story 1 is a functioning, independently demonstrable shell.

---

## Phase 4: User Story 2 - Core Capabilities Work Through the New Frame (Priority: P2)

**Goal**: Open, edit, and save documents and converse with the agent entirely within the new frame, with no regression to existing behavior.

**Independent Test**: With the new frame active, open a `.docx`/`.xlsx`, edit, save, and run an agent conversation; verify lossless, version-guarded saves and unchanged session-log behavior.

### Implementation for User Story 2

- [ ] T017 [US2] Verify and fix the `ui-office-editor` remount so `.docx`/`.xlsx` open, edit, and save losslessly through the new frame, adjusting slot re-plumbing in `packages/client/ui-frame/src/client/` (or the editor's registration) as needed.
- [ ] T018 [US2] Verify the agent conversation (`ui-conversation`) and its session log behave as before the swap through the new frame.
- [ ] T019 [US2] Verify the open-document set survives restart (session-log persistence) with no frame-owned durable state, per FR-007.
- [ ] T020 [US2] Run the core-journey validation from `quickstart.md` US2 on the desktop app on Windows and macOS (lossless save, version guards, agent conversation) and `pnpm run test:gui`.

**Checkpoint**: User Stories 1 and 2 both work; core jobs are preserved through the new frame.

---

## Phase 5: User Story 3 - Old Frame Is Completely Removed (Priority: P3)

**Goal**: Delete the old frame (and the plugin market) in a single revertible step; after removal, no shipped surface reaches the old frame, and the app still works end to end.

**Independent Test**: After the removal step, run the reachability check (zero old-frame references) and a full launch/edit/save/chat pass; revert the step and confirm no data loss.

### Implementation for User Story 3

- [ ] T021 [US3] Implement the removal reachability check `scripts/verify-frame-removal.ts` and wire it into a `package.json` script plus the aggregate verify gate: it MUST scan (a) direct imports of old-frame packages (`@forwork/client-ui-layout`, `@forwork/client-ui-sidebar`, `@forwork/client-ui-sidebar-right`, plus `@forwork/client-ui-dockkit` if the IA design drops it) in shipped client sources, (b) dependency rows in published manifests, and (c) `cordis.patch.yml` bundle wiring rows (not tests or docs); include a negative test that plants a reference and proves the check rejects it; after the removal this check remains a standing invariant that removed client packages stay unreferenced.
- [ ] T022 [US3] Delete the old frame packages `packages/client/ui-layout`, `packages/client/ui-sidebar`, `packages/client/ui-sidebar-right` (and `packages/client/ui-dockkit` per `ia-design.md`) in one revertible commit, removing their rows from `packages/bundle/web-app/cordis.patch.yml`, `packages/bundle/web-app/package.json`, `packages/client/tsconfig.client.json`, and any remaining references.
- [ ] T023 [US3] Remove the plugin market surface `packages/client/ui-plugin-market` and its wiring (the out-of-scope removal), in the same removal step.
- [ ] T024 [US3] Run `scripts/verify-frame-removal.ts` to zero, run the full launch/edit/save/chat pass on Windows and macOS, and verify reverting the removal commit restores a working product with no data loss.

**Checkpoint**: Old frame and plugin market are gone; the product works end to end and the removal is revertible.

---

## Phase 6: Polish & Cross-Cutting Concerns

**Purpose**: Repository-wide gates and durable documentation after all stories.

- [ ] T025 [P] Run the full gates: `pnpm run test:coverage` (per-file 100% on new `ui-frame` sources), `pnpm run lint`, `pnpm run typecheck`, `pnpm run verify-client-ui-i18n`.
- [ ] T026 [P] Update documentation: the surface table in `packages/client/README.md` (add `ui-frame`, remove deleted packages), the web-client subsystem docs, and `docs/upgrade-guide/` entry for the removed packages and IA break (per dsh-create-upgrade-guide); the upgrade guide MUST record the IA break, the external-plugin slot-key break (old `sidebar.*`, `rightbar`, `shell.*`, and old `main` panel keys lose support, per FR-011), and the Settings modal becoming a canvas page.
- [ ] T027 Run the `quickstart.md` end-to-end validation and confirm SC-001 through SC-005.
- [ ] T028 Update the plugin-market removal in `THIRD_PARTY_NOTICES.md` / package manifests if it drops a dependency, and run `pnpm run hygiene`.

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

- The frame's `root` registration and slot declarations (T008) precede the surface remount (T013).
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
Task: "Implement the layout container in packages/client/ui-frame/src/client/frame.tsx"
Task: "Implement the navigation surface in packages/client/ui-frame/src/client/navigation.tsx"
Task: "Implement the FramePresentationState store in packages/client/ui-frame/src/client/store.ts"
Task: "Implement window-chrome seats and theme presentation in packages/client/ui-frame/src/client/chrome.tsx"
```

---

## Implementation Strategy

### MVP First (User Story 1 Only)

1. Complete Phase 1: Setup.
2. Complete Phase 2: Foundational (CRITICAL — the design artifacts and the T007 review gate).
3. Complete Phase 3: User Story 1.
4. **STOP and VALIDATE**: Test US1 independently (new IA renders, surfaces reachable).
5. Demo the new shell before committing to the destructive removal.

### Incremental Delivery

1. Setup + Foundational → design artifacts reviewed.
2. Add User Story 1 → new shell demoable (MVP).
3. Add User Story 2 → core jobs verified through the new shell.
4. Add User Story 3 → old frame and plugin market deleted, reachability check green, revertible.
5. Polish → gates green, docs and upgrade guide updated.

---

## Notes

- [P] tasks = different files, no dependencies.
- [Story] label maps each task to a user story for traceability.
- The design-first sequence (FR-010) is a hard gate: do not start T008 before T004/T005 are reviewed and the T007 review gate is signed off.
- The removal step (US3) is one revertible commit; the reachability check (T021) must exist before the deletion (T022).
- Commit after each task or logical group; stop at any checkpoint to validate the story independently.
