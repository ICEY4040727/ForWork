# Quickstart: Validate the Frame Replacement

Phase 1 output (updated 2026-12-03 for the Stage-Adaptive Office Workbench). Runnable scenarios that prove the feature end-to-end, mapped to the spec's user stories and success criteria. Implementation details live in `tasks.md`.

## Prerequisites

- Node >= 24.9, pnpm, a clean build (`pnpm install`).
- `FORWORK_API_KEY` only for real-model runs; keyless snapshot replay self-skips without it.

## Build and run the new frame

```sh
pnpm run build:artifacts
pnpm --filter @forwork/client-ui-frame bundle
pnpm forwork web          # web host; or launch the desktop app for Windows/macOS
```

## Validation scenarios

### US1 — new frame is the shell (SC-001, SC-005)

1. Launch the desktop app with zero open artifacts; confirm Explore Mode renders (`frame.canvas` collapsed, `frame.chat` expanded with centered `800px` reading measure, unified `frame.rail` showing workspaces + `frame.rail.files`, no empty document home, no old three-column `AppFrame`).
2. Click a workspace document in `frame.rail.files`; confirm Document Stage Mode activates (`frame.canvas` expands to flexible center stage, `frame.rail` auto-collapses unless pinned, `frame.chat` docks right at `400px` resizable `340–520px` without unmounting `ui-conversation`). Confirm `ctx.canvas.openTabs` holds one session-scoped `ArtifactTab` for the document and the derived `activeCanvasKey` is its renderer definition id, not a file path or document instance id.
3. Click Settings at the bottom of `frame.rail`; confirm the Settings modal opens in `frame.overlay` without mutating `activeCanvasKey` and keeps any open workbook visible underneath.
4. Confirm all 25 P0 Core Office surfaces are directly reachable in primary chrome, all 8 P1 Contextual surfaces appear when triggered, all 15 P1 Advanced coding-harness surfaces are absent from default rail/headers yet reachable via `/` commands or Settings → Advanced, and all 4 excluded surfaces (`ui-plugin-market`, `ui-entry-customization`, `ui-settings-account`, `ui-settings-session-log`) are absent.

### US2 — core capabilities through the new frame (SC-003)

1. Open a `.docx` or `.xlsx` from `frame.rail.files`, select a range or text span, confirm the editor publishes an `ActiveDocumentSelection` through `ctx.canvasSelection` and `ui-reference` shows the attachable/dismissible context pill in `frame.chat`; attaching it adds a structured reference to the composer without persisting selection-only events, edit, and save; confirm the save is lossless and version-guarded. Close the tab with unsaved changes and confirm the dirty-close veto warns and keeps the tab open until the draft is flushed or saved.
2. Start an agent conversation in Explore Mode, type an unsent draft or start a turn, open and close an artifact tab, and confirm `ui-conversation` never remounts and its session log behaves as before.
3. With a document open, restart the app and confirm the document remains open in Document Stage Mode (session-log persistence, FR-007).

### US3 — old frame is completely removed (SC-002, SC-004)

1. Apply the single revertible removal commit (`ui-layout`, `ui-sidebar`, `ui-sidebar-right`, `ui-dockkit`, `ui-plugin-market`, `ui-entry-customization`, plus unwiring `ui-settings-account` and `ui-settings-session-log`).
2. Run `scripts/verify-frame-removal.ts`; confirm it reports zero references to the removed packages and the old service names `ctx.layout`, `ctx.sidebarRight`, `ctx.sidebarRightTabs`.
3. Revert the removal step; confirm the product returns to the pre-removal state with no data loss.
4. Re-apply the removal step and run the full launch/edit/save/chat pass on Windows and macOS.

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

- SC-001: all 48 retained surfaces reachable in their designated tier (25 P0 Core, 8 P1 Contextual, 15 P1 Advanced) and all 4 excluded surfaces absent, counted against `parity-checklist.md`.
- SC-002: automated reachability check reports zero old-frame references after removal.
- SC-003: a pre-swap document stays open and losslessly editable.
- SC-004: reverting the removal step restores a working product with no data loss.
- SC-005: core journeys complete on both Windows and macOS.
