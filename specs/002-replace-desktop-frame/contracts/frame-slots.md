# Contract: Frame <-> Panel Composition

Phase 1 output. The frame's interface to the rest of the client is the slot composition contract. This page fixes the contract shape and the preserved seams; the concrete slot-key set is final in [`ia-design.md`](../ia-design.md) §6.

## The contract shape

The shell alone renders the `root` slot. The new frame:

1. Registers `root` and renders the new layout, navigation, and panel organization.
2. Declares its child slots — the new IA is exactly the set of declared slot keys plus where each renders.
3. Surface panels register into declared slots through `ctx.slots.register` / `ctx.slots.inject`; declaration = render authorization = runtime spec (`ui-slots`).

Slot kinds available to the frame and its occupants: `single`, `list`, `keyed`, `chain`, `hoc` (see `packages/client/ui-slots/README.md`). The frame MUST follow the declaration and export discipline in `packages/client/AGENTS.md`:

- Declaring a slot claims it; rendering an undeclared slot or declaring a slot someone else declared fails at load.
- The frame's `/client` export is limited to `apply`/`inject`/`Config` plus contract types; implementation components stay internal.
- The frame MUST NOT runtime-import another feature plugin's values; behavior crosses packages through injected Cordis services, and UI crosses packages through slots.

## Final declared slots

The frame declares exactly these slot keys, fixed in [`ia-design.md`](../ia-design.md) §6:

| Slot | Kind | Scope |
|------|------|-------|
| `root` | single | root |
| `frame.chrome` | single | root |
| `frame.chrome.leading` | list | root |
| `frame.chrome.trailing` | list | root |
| `frame.rail` | list | root |
| `frame.rail.workspaces` | single | root |
| `frame.rail.settings` | single | root |
| `frame.canvas` | keyed | root |
| `frame.canvas.tab` | list | root |
| `frame.chat` | single | root |
| `frame.status` | single | root |
| `frame.overlay` | list | root |

These keys are the documented plugin contract for external plugins (FR-011). `frame.inspector` does not exist in this frame: document and detail views register a `frame.canvas.tab` instead.

## Preserved seams

The following surface packages remount into the new frame unchanged in capability. Their registration target changes only if the new IA declares a different slot key.

| Package | Capability preserved | Notes |
|---------|----------------------|-------|
| `ui-conversation` | agent conversation | Mounts in `frame.chat`; it is no longer a center canvas surface |
| `ui-office-editor` | `.docx`/`.xlsx` editing | Lossless, version-guarded (FR-008); opens as a `frame.canvas.tab` |
| `ui-workspace` | workspace/session browsing | Mounts in `frame.rail.workspaces` |
| `ui-settings` + `ui-settings-*` | settings surfaces | Open as `frame.canvas` pages with section navigation inside the canvas |
| remaining `ui-<domain>` | their shipped capabilities | All surfaces except the plugin market |

## Frame-owned seats

The old frame owns `shell.leading`, `shell.bottom`, `shell.overlay`, and the theme presenter (`ui-layout`). The new frame owns the chrome (`frame.chrome`, `frame.chrome.leading`, `frame.chrome.trailing`), rail, canvas, chat, status, and overlay seats plus theme presentation. The frame publishes the window-chrome geometry variables (`--dsh-frame-*`) that main panels read to clear the title bar.

## Removal contract

After verification, the removal step deletes `ui-layout`, `ui-sidebar`, `ui-sidebar-right`, and `ui-dockkit` (dropped with the old frame, `ia-design.md` §11). The executed reachability check asserts no shipped client artifact references those package names (see R7).

## External plugin compatibility

- The old frame's slot keys (`sidebar.*`, `rightbar`, `shell.*`, and the old `main` panel keys) lose support in the removal step; external or optional plugins that target them are out of scope for compatibility, per FR-011.
- The new frame's final declared slot keys (this document, `ia-design.md` §6) are the documented plugin contract for external plugins, by category:
  - Root: `root`.
  - Chrome: `frame.chrome`, `frame.chrome.leading`, `frame.chrome.trailing`.
  - Rail: `frame.rail`, `frame.rail.workspaces`, `frame.rail.settings`.
  - Canvas: `frame.canvas`, `frame.canvas.tab`.
  - Conversation: `frame.chat`.
  - Status: `frame.status`.
  - Overlay: `frame.overlay`.
- No compatibility shim for the old keys is retained (Constitution Principle IX forbids fallback paths).
- The break is recorded in the upgrade guide, including the IA break, the slot-key break, and the Settings modal becoming a `frame.canvas` page.
