# Quickstart: Validate the Frame Replacement

Phase 1 output. Runnable scenarios that prove the feature end-to-end, mapped to the spec's user stories and success criteria. Implementation details live in `tasks.md`.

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

1. Launch the app; confirm the new layout and IA render (not the old three-column `AppFrame`).
2. Open the primary navigation and confirm each shipped surface — documents, document editing, agent conversation, and every other surface except the plugin market — is reachable.
3. Confirm the plugin market is absent or not reachable.

### US2 — core capabilities through the new frame (SC-003)

1. Open a `.docx` (or `.xlsx`), edit, and save; confirm the save is lossless and version-guarded.
2. Start an agent conversation; confirm the conversation and its session log behave as before.
3. With a document open, restart the app and confirm the document remains open (session-log persistence).

### US3 — old frame is completely removed (SC-002, SC-004)

1. Apply the removal step.
2. Run the reachability check; confirm it reports zero references to the old frame packages.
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
```

## Expected outcomes

- SC-001: every shipped surface except the plugin market reachable from the new navigation.
- SC-002: automated reachability check reports zero old-frame references after removal.
- SC-003: a pre-swap document stays open and losslessly editable.
- SC-004: reverting the removal step restores a working product with no data loss.
- SC-005: core journeys complete on both Windows and macOS.
