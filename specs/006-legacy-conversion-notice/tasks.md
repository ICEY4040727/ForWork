# Tasks: Legacy Conversion Notice on the Preview Tab

**Input**: Design documents from `/specs/006-legacy-conversion-notice/`

**Prerequisites**: plan.md (required), spec.md (required), research.md, data-model.md, contracts/

**Tests**: Included — SC-001 through SC-005 require automated proofs, and the repository
enforces per-file 100% coverage on every touched file.

**Organization**: One user story (US1, P1), so the MVP is the whole feature. Setup and
Foundational phases prepare the slot seam; US1 delivers the seat, the rendering, the lifetime
cleanup, and their tests; Polish closes the assembled-app evidence.

## Format: `[ID] [P?] [Story] Description`

- **[P]**: Can run in parallel (different files, no dependencies)
- **[Story]**: Which user story this task belongs to (US1)
- Include exact file paths in descriptions

## Path Conventions

Monorepo of Cordis plugin packages; paths are repository-relative as given per task.

---

## Phase 1: Setup (Shared Infrastructure)

**Purpose**: Make the document-preview package's slot types visible to the office-editor
package — type-only, so no runtime edge appears.

- [x] T001 Add the type-only preview edge in `packages/client/ui-office-editor/package.json`
      (`@forwork/client-ui-sidebar-documentpreview` in `dsh.client.inject`; the devDependency
      already exists) and in `packages/client/ui-office-editor/tsconfig.client.json`
      (`{ "path": "../ui-sidebar-documentpreview/tsconfig.client.json" }`), per research D7.
      No source import is added by this task.

---

## Phase 2: Foundational (Blocking Prerequisite)

**Purpose**: Declare the child slot both packages type-check against.

- [x] T002 Declare the notice seat in the document-preview package: add the `SlotMap` row
      (`kind: 'list'`, `scope: 'session'`, owner `{ readonly resourceAddress: string }` —
      `data-model.md` `NoticeChildSlot.owner`) and the `'sidebar.right.tab.document.office.notice'`
      key in the body's `PropsRenderSlots` union in
      `packages/client/ui-sidebar-documentpreview/src/client/office/OfficeBody.tsx`; add the
      matching `children` entry (`{ kind: 'list', scope: 'session' }`) to the
      `sidebar.right.tab.document` registration in
      `packages/client/ui-sidebar-documentpreview/src/client/office/index.ts`, per contract §1.

**Checkpoint**: The declaration exists; the office-editor contributor can now type-check.

---

## Phase 3: User Story 1 - The `.ppt` preview names its converted source (Priority: P1) — MVP

**Goal**: The converted `.pptx` preview shows the dismissible banner naming the legacy source,
shares dismissal with the office tab, degrades to absent without the contributor, and drops the
record when the converted tab closes.

**Independent Test**: Render the office body with a registered notice contributor and a record
for the addressed copy; assert the banner text and dismissal. Separately, render the office
seat over the real notice store; assert banner, dismissal write-back, and hidden state.

### Implementation

- [x] T004 [P] [US1] Extract the banner markup from
      `packages/client/ui-office-editor/src/client/OfficePanel.tsx` into
      `packages/client/ui-office-editor/src/client/LegacyNoticeBanner.tsx`: same
      `banner`/`bannerAction` CSS-module classes, same `data-office-legacy-notice` and
      `data-office-dismiss-legacy` attributes, same `legacyNotice`/`dismiss` copy; render the
      shared component from `OfficePanel.tsx` (research D5; contract §2).
- [x] T005 [US1] Create the seat `packages/client/ui-office-editor/src/client/LegacyNotice.tsx`
      with derived props `PropsRuntime<'sidebar.right.tab.document.office.notice'> &
      PropsLocale<'officeEditor'> & InjectFace<LegacyNoticeSeatInjected>`, the type-only import
      `import type {} from '@forwork/client-ui-sidebar-documentpreview/client'`, and the
      visibility rule over `data-model.md` `LegacyConversionNotice.dismissed` and
      `LegacyConversionNotice.source` (return `null` when absent or dismissed; otherwise render
      `LegacyNoticeBanner`).
- [x] T006 [US1] Add `LegacyNoticeSeatInjected` and `legacyNoticeSeatInjected(notices)` to
      `packages/client/ui-office-editor/src/client/face.ts`: `hooks.legacyNotice` is
      `notices.source` itself, and `dismissLegacyNotice(address)` calls `notices.dismiss(address)`
      (contract §2; FR-006).
- [x] T007 [US1] Register the contributor from `apply` in
      `packages/client/ui-office-editor/src/client/index.ts`, inside `ctx.effect`, via
      `ctx.slots.inject('sidebar.right.tab.document.office.notice', () => ctx.slots.register({
      name, id: 'legacy-source', locale: NS, inject: () => legacyNoticeSeatInjected(notices) },
      LegacyNotice))` (contract §2).
- [x] T008 [US1] Render the seat in
      `packages/client/ui-sidebar-documentpreview/src/client/office/OfficeBody.tsx` as the first
      child of the body wrapper, above the failure guidance, the loading indicator, and the PDF
      slot, passing exactly the body's own `props.resourceAddress` (contract §1; `data-model.md`
      `NoticeChildSlot.owner.resourceAddress`). Adjust
      `packages/client/ui-sidebar-documentpreview/src/client/office/OfficeBody.module.css` so the
      notice is fixed-height content above a flex-filling content region; the pre-request
      (`content.kind !== 'renderer'`) `null` state stays.
- [x] T009 [US1] Add `packages/client/ui-office-editor/src/client/notice-lifecycle.ts`:
      `pruneLegacyNotices({ openTabs, notices })` subscribes to the inventory, records the
      addresses open in each snapshot, and forgets only addresses that were open in the previous
      snapshot and open in none now; it returns the unsubscribe. Wire it from `apply` in
      `index.ts` as a `ctx.effect` (research D6; US1 #5; `data-model.md` `LegacyConversionNotice`
      lifetime).

### Tests

These may run in parallel once T004–T009 are in place.

- [x] T010 [P] [US1] Add `packages/client/ui-office-editor/tests/legacy-notice-seat.spec.tsx`:
      empty store renders nothing; a record renders the source-naming banner; dismissal writes
      `dismissed: true` to the shared store and removes the banner; the office panel bound to the
      same store then shows none (SC-001, SC-002).
- [x] T011 [P] [US1] Add `packages/client/ui-office-editor/tests/notice-lifecycle.client.spec.ts`:
      the first snapshot forgets nothing; an address still open keeps its record; an address that
      leaves the inventory is forgotten; unsubscribing stops further pruning (US1 #5).
- [x] T012 [P] [US1] Update `packages/client/ui-office-editor/tests/editor.spec.tsx`: the
      registration expectation gains the fourth row (`sidebar.right.tab.document.office.notice`,
      no key, `'officeEditor'`, `LegacyNotice`), the local `Recorded` shape tolerates the `id`
      property, and the disposal assertion still ends with no registrations.
- [x] T013 [P] [US1] Rework the `renderSlot` stub in
      `packages/client/ui-sidebar-documentpreview/tests/renderer-loading.client.spec.tsx` to
      answer the PDF marker only for `'sidebar.right.tab.document.office.pdf'`; assert the
      `'sidebar.right.tab.document.office.notice'` call with owner `{ resourceAddress }` in the
      loaded, loading, and failure states, and that returning `null` for it throws nothing
      (SC-001, SC-005).
- [x] T014 [P] [US1] Extend `packages/client/ui-office-editor/tests/face.client.spec.ts` for
      `legacyNoticeSeatInjected`: the hook is the same store snapshot and dismissal reaches the
      record (per-file coverage of `face.ts`).

**Checkpoint**: US1 functional and independently testable; the office-tab `.doc`/`.xls` path is
untouched (`legacy-open.spec.tsx`, `legacy-notice.spec.tsx` stay green unmodified — SC-004).

---

## Phase 4: Polish & Cross-Cutting Concerns

- [x] T015 Update the `.ppt` block in `apps/web/tests/document-preview.e2e.ts`: after the
      converted preview settles, assert an element `[data-office-legacy-notice]` inside the
      preview body names `legacy.ppt`, activate `[data-office-dismiss-legacy]`, assert it is
      gone, and keep the existing "no office edit surface" assertion (SC-001 assembled).
- [x] T016 Update the Legacy PPT line in
      `snapshots/web/document-preview/document.expected.md` to include the legacy-source notice.
- [x] T017 Run the validation ladder and record actual results: narrow Vitest for the two
      packages, `corepack pnpm run test:gui`, `corepack pnpm run lint`,
      `corepack pnpm run check:all`; run `DSH_SNAPSHOT=replay corepack pnpm run test:web:built`
      only if a full build is available, and state plainly if it was not (quickstart.md;
      Constitution VI).

      **Recorded results (2026-11-30, worktree `busy-payne-034581`):**
      - Narrow Vitest for `ui-office-editor` + `ui-sidebar-documentpreview`: **907 tests
        pass**, per-file 100% coverage gate green on every touched file. `legacy-open.spec.tsx`
        and `legacy-notice.spec.tsx` (SC-004) pass unmodified.
      - `corepack pnpm run test:gui` (authoritative second full run, log
        `E:/temp/claude/gui-full.log`): **Test Files 3 failed | 763 passed | 3 skipped (769);
        Tests 4 failed | 13374 passed | 7 skipped (13385)**. All four failures are
        pre-existing flakes in packages this increment never touches —
        `packages/client/connection/tests/binary-rpc.host.spec.ts` (gzip and none HTTP-bridge
        config), `packages/client/ui-deliverables/tests/review-tab.client.spec.tsx`, and
        `packages/client/ui-sidebar-right/tests/expand-button.client.spec.tsx`. The
        `ui-renderer` `reconnect.client.spec.tsx` timeout (seen in run 1 and in isolation) is a
        separate timing flake — it **passed** on this run, and this branch changes nothing in
        that package.
      - `corepack pnpm run lint`: clean.
      - `check:all`: still fails on the pre-existing branch debt already on `main` for this
        series (client domain-graph violations, `tool-office` runtime closure, `build:web`
        brand-font build, vendor module re-scope) — none of it in `ui-office-editor` or
        `ui-sidebar-documentpreview`.
      - `DSH_SNAPSHOT=replay corepack pnpm run test:web:built`: **NOT run** — `apps/web/dist`
        is not present in this worktree, so the assembled-app snapshot replay requires a full
        build that is not available here. The `document-preview` e2e and snapshot edits (T015,
        T016) are committed as part of the increment and await that replay on a built
        checkout.
- [x] T018 Tick T115 in `specs/001-office-agent-framework/tasks.md` with a
      `Done (2026-11-29)` note citing the two packages' specs and the e2e block; correct the
      stale citation only if the same line is touched.
- [x] T019 Commit the increment with the repository's attribution trailer.
      **Done (2026-11-30): `05d4548daa` on `claude/busy-payne-034581` — 32 files,
      +1590/−98, trailer `Co-Authored-By: Claude Code`. Lefthook pre-commit (translation
      pairing on staged records, staged lint, whitespace, vendor manifest guard) passed. Not
      pushed. `docs/module-graph{,.zh}.md` left out as pre-existing debt.**

---

## Dependencies & Execution Order

### Phase Dependencies

- **Setup (T001)**: no dependencies.
- **Foundational (T002)**: depends on T001 for type resolution in the office package.
- **US1 (T004–T014)**: depends on T002. T004 and T005/T006/T007 are different files; T008
  depends on T002; T009 depends on T001 only for lint, not behavior.
- **Polish (T015–T019)**: depends on US1 tests passing; T016 is independent of T015; T017
  depends on all code tasks; T018/T019 depend on T017.

### User Story Dependencies

- US1 is the only story; there is no cross-story edge.

### Within US1

- T004 before T005 and T010 (seat renders the shared banner).
- T006 before T007 and T014.
- T005 + T006 + T007 before T010.
- T008 before T013.
- T009 before T011.
- T012 depends on T007 (registration exists).

### Parallel Opportunities

- After T002: T004 and T009 touch unrelated files and can proceed together; T005/T006/T007 are
  sequential within one coherent slice but T004 is separable.
- After T004–T009: T010, T011, T012, T013, T014 each touch a different test file and can run in
  parallel.
- T015 and T016 touch different files and can run in parallel after US1.

---

## Parallel Example: User Story 1 tests

```text
Task: "Seat spec in packages/client/ui-office-editor/tests/legacy-notice-seat.spec.tsx"
Task: "Lifecycle spec in packages/client/ui-office-editor/tests/notice-lifecycle.client.spec.ts"
Task: "Registration expectation in packages/client/ui-office-editor/tests/editor.spec.tsx"
Task: "Office-body stub in packages/client/ui-sidebar-documentpreview/tests/renderer-loading.client.spec.tsx"
Task: "Face spec in packages/client/ui-office-editor/tests/face.client.spec.ts"
```

---

## Implementation Strategy

### MVP First (US1 Only)

1. T001–T002: type edge and slot declaration.
2. T004–T009: banner extraction, seat, inject face, registration, body rendering, lifecycle.
3. T010–T014: tests to the per-file coverage gate.
4. **STOP and VALIDATE**: narrow run, then `test:gui`; the feature is the MVP.

### Incremental Delivery

1. After T002 + T005–T008, the banner path is visible; run the narrow suite before adding the
   lifecycle prune.
2. Add T009/T011; confirm no regression in tab-close behavior.
3. Finish T015–T017 for assembled-app evidence; tick and commit last.

---

## Notes

- [P] tasks = different files, no dependencies.
- Every `LegacyConversionNotice` field constraint used here is defined in
  `data-model.md` (`LegacyConversionNotice.source`, `LegacyConversionNotice.dismissed`); the
  owner constraint is `NoticeChildSlot.owner.resourceAddress`.
- Tests must pass under the per-file 100% coverage gate; a new module without both a visible
  and a hidden rendering path fails it.
- Commit after the logical group, not after each task.
- Do not modify `legacy-open.spec.tsx` or `legacy-notice.spec.tsx`; their unchanged pass is
  SC-004's evidence.