# Quickstart: Validate the Frame Replacement

Phase 1 output (updated 2026-12-03 for the Stage-Adaptive Office Workbench; synced 2026-12-20 with owner annotations D1–D5). Runnable scenarios that prove the feature end-to-end, mapped to the spec's user stories and success criteria. Implementation details live in `tasks.md`.

## Prerequisites

- Node >= 24.9, pnpm, a clean build (`pnpm install`).
- `FORWORK_API_KEY` only for real-model runs; keyless snapshot replay self-skips without it.

## Build and run the new frame

```sh
pnpm run build:artifacts
pnpm --filter @forwork/client-ui-frame bundle

# Additive window (US1/US2, while ui-frame is wired with `disabled: true` in `packages/bundle/web-app/cordis.patch.yml`):
pnpm forwork web --patch packages/client/ui-frame/frame-preview.overlay.yml
# Launch the Windows/macOS Electron desktop app with `--patch packages/client/ui-frame/frame-preview.overlay.yml` during US1/US2.
# After T022 removes `disabled: true` from `ui-frame` and deletes `frame-preview.overlay.yml` with the old frame,
# run `pnpm forwork web` or launch the desktop app without `--patch`.
```

## Validation scenarios

### US1 — new frame is the shell (SC-001, SC-005, SC-006)

1. Before enabling `packages/client/ui-frame/frame-preview.overlay.yml` (and before T022 deletion), record ≥5 cold desktop launches on Windows and macOS against the default old frame as the `SC-006` startup-to-first-render baseline.
2. Launch the desktop app with `--patch packages/client/ui-frame/frame-preview.overlay.yml` and zero open artifacts; confirm Explore Mode renders (`frame.canvas` collapsed, `frame.chat` expanded as a single visual container with a centered column `min(100% − 2 × 32px gutter, 1280px)` — `1136px` at the `1440px` reference width with the rail open — no chat header, project → session tree in `frame.rail` showing brand, New Session, Add Project, projects with nested sessions, and Settings, no empty document home, no old three-column `AppFrame`).
3. Open the `files` canvas tab from a project row's Open Files action or `/files` (`ctx.canvas.openPage('files', sessionId)`); confirm Document Stage Mode activates (`frame.canvas` expands to flexible center stage, `frame.rail` auto-collapses unless pinned, `frame.chat` docks right at `400px` resizable `340–520px`, with only a compact `≤40px` conversation title line, without unmounting `ui-conversation`). Click a document row in the `files` tab (`文件 · <project name>`) and confirm it opens or activates the matching document tab in the same session. Confirm `ctx.canvas.openTabs` holds session-scoped `ArtifactTab`s (including the `kind: 'files'` tab) and the derived `activeCanvasKey` is the active tab's renderer definition id, not a file path or document instance id.
4. Click Settings at the bottom of `frame.rail`; confirm the Settings modal opens in `frame.overlay` without mutating `activeCanvasKey` and keeps any open workbook visible underneath.
5. Confirm all 48 retained surfaces out of 51 inventoried product surfaces are reachable in their assigned tier (25 P0 Core Office directly in primary chrome, 8 P1 Contextual on demand when triggered, 15 P1 Advanced absent from default rail/headers yet reachable via `/` commands or Settings → Advanced), and all 4 excluded surfaces total (3 inventoried excluded surfaces — `ui-entry-customization`, `ui-settings-account`, `ui-settings-session-log` — plus separately removed `ui-plugin-market`) are absent.
6. Measure ≥5 cold desktop launches on Windows and macOS with the new frame active and confirm `SC-006`: `p50` startup-to-first-render regresses by `≤10%` or `≤100ms` (whichever is smaller) relative to step 1, and Stage-mode drag/resize maintains `≤16.6ms` frame pacing while honoring `prefers-reduced-motion: reduce`.

### US2 — core capabilities through the new frame (SC-003)

1. Open a `.docx` or `.xlsx` from the `files` canvas tab, select a range or text span, confirm the editor publishes an `ActiveDocumentSelection` through `ctx.canvasSelection` and `ui-reference` shows the attachable/dismissible context pill in `frame.chat`; attaching it adds a structured reference to the composer without persisting selection-only events, edit, and save; confirm the save is lossless and version-guarded. Close the tab with unsaved changes and confirm the dirty-close veto warns and keeps the tab open until the draft is flushed or saved.
2. Start an agent conversation in Explore Mode, type an unsent draft or start a turn, open and close an artifact tab, and confirm `ui-conversation` never remounts and its session log behaves as before.
3. With a document open, restart the app and confirm the document remains open in Document Stage Mode (session-log persistence, FR-007).

### US3 — old frame is completely removed (SC-002, SC-004)

1. Apply the single revertible removal commit (`ui-layout`, `ui-sidebar`, `ui-sidebar-right`, `ui-dockkit`, `ui-plugin-market`, `ui-entry-customization`, deleting `packages/client/ui-frame/frame-preview.overlay.yml`, removing `disabled: true` from `ui-frame`, and unwiring `ui-settings-account` and `ui-settings-session-log`).
2. Run `scripts/verify-frame-removal.ts`; confirm it reports zero violations across all six FR-006 scan categories: (a) direct imports of removed packages in shipped client sources, (b) dependency rows in published manifests, (c) `cordis.patch.yml` wiring rows for removed packages, (d) old service names `ctx.layout`, `ctx.sidebarRight`, `ctx.sidebarRightTabs`, (e) desktop `cordis.patch.yml` wiring confirming excluded `ui-settings-account` and `ui-settings-session-log` are absent, and (f) shipped client sources confirming zero residual `--dsh-sidebar-*` CSS variables, with negative tests covering every scan category (a)–(f).
3. Revert the removal step; confirm the product returns to the pre-removal state with no data loss.
4. Re-apply the removal step and run the full launch/edit/save/chat pass on Windows and macOS without `--patch`.

## Automated checks

```sh
pnpm run test:gui                                # client + host GUI suites (inner loop)
DSH_SNAPSHOT=replay pnpm run test:web            # keyless browser smoke + replayed e2e
pnpm run test:coverage                           # per-file 100% gate
pnpm run typecheck
pnpm run lint
pnpm run verify-client-ui-i18n                   # locale-owned copy
pnpm run verify-forwork-identity                 # independent ForWork identity (Principle I)
```

## Expected outcomes

- SC-001: across the 51 inventoried product surfaces, all 48 retained surfaces are reachable in their designated tier (25 P0 Core + 8 P1 Contextual + 15 P1 Advanced) and all 4 excluded surfaces total (3 inventoried excluded surfaces — `ui-entry-customization`, `ui-settings-account`, `ui-settings-session-log` — plus separately removed `ui-plugin-market`) are absent, counted against `parity-checklist.md`.
- SC-002: automated reachability check reports zero violations across scan categories (a)–(f) after removal.
- SC-003: a pre-swap document stays open and losslessly editable.
- SC-004: reverting the removal step restores a working product with no data loss.
- SC-005: core journeys complete on both Windows and macOS.
- SC-006: across ≥5 cold desktop launches on Windows and macOS recorded against the default old frame before switching to `frame-preview.overlay.yml` / before T022 deletion and re-measured on the new frame, `p50` startup-to-first-render regresses by `≤10%` or `≤100ms` (whichever is smaller), and Stage-mode drag/resize maintains `≤16.6ms` frame pacing with `prefers-reduced-motion: reduce`.
