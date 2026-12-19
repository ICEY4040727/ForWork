# Agent Note: Use dev-only visual design tooling for the frame-replacement IA design

Status: proposed

English | [中文](2026-11-18-visual-design-tooling-for-frame-replacement.zh.md)

## Problem

The frame replacement (spec `002-replace-desktop-frame`) requires a reviewed IA/layout design before frame implementation (FR-010), and it deliberately breaks the old layout and IA (FR-002). The team needs a real-time visual way to explore and settle that IA without adding product dependencies, without breaking license hygiene, and without creating a second design-token authority.

## Proposal

Adopt a dev-only visual design workflow for this feature. Nothing in it is added to `package.json`, `pnpm-lock.yaml`, shipped bundles, or the app.

### Tool roles, licenses, and hosting

| Tool | Role | License | Notes |
|------|------|---------|-------|
| Paper | Primary design canvas for the IA, layout, panel organization, and annotations | — | The real-time design canvas used for this feature's IA/layout work. Paper boards carry the current design (see `specs/002-replace-desktop-frame/ia-design.md`) |
| OpenUI | Pre-stage generative ideation from prompts | Apache-2.0 | Output is throwaway: Tailwind-based and not shippable (the repo bans Tailwind). Rebuild any chosen direction in the real stack |
| Onlook | Optional live checks against the real repo (macOS only) | Apache-2.0 | Edits real files through an agent; run it on a throwaway git worktree and never commit its changes |
| Penpot | Not adopted — historically considered as primary canvas | MPL-2.0 | See "Alternatives considered". Kept only as a historical/optional reference |
| tldraw | Not adopted | tldraw license | Free in development but paid for production, so it conflicts with the dependency-license rule |

### Artifact form

The reviewed design is committed as `specs/002-replace-desktop-frame/ia-design.md` (Stage-Adaptive Office Workbench IA) plus `specs/002-replace-desktop-frame/design-system.md` (token sheet) and the design folder `specs/002-replace-desktop-frame/design/`. The current visual deliverable is the synced dual-mode HTML reference `specs/002-replace-desktop-frame/design/new-frame-final.html`, which links the real `ui-theme` stylesheets and toggles Explore Mode / Document Stage Mode, Light/Dark, the active-only `frame.status`, the modal Settings page in `frame.overlay`, and an annotation layer marking all 16 slot keys and 25 P0 Core Office surfaces; optional exported PNG/SVG frames and annotations can accompany it. The Paper file is linked from `design/README.md`, not treated as the sole source. Every designed region maps to a slot key in `contracts/frame-slots.md`.

The frame replacement removes six packages: `ui-layout`, `ui-sidebar`, `ui-sidebar-right`, `ui-dockkit`, `ui-plugin-market`, and `ui-entry-customization`. The design also excludes `ui-settings-account` and `ui-settings-session-log`.

### Review gate

Design owner and engineering approve `ia-design.md`, `design-system.md`, and the design exports (the synced `design/new-frame-final.html` plus `parity-checklist.md`). That approval is the gate that unblocks frame implementation (tasks T007+).

No design-token pipeline is introduced. `packages/client/ui-theme/src/styles/` remains the sole `--dsw-*` authority. The frame reuses existing `--dsw-alias-*` and `--dsh-*` tokens; the 10 `†` new-frame tokens documented in `design-system.md` (`--dsw-alias-bubble-user`, `--dsw-alias-bubble-assistant`, `--dsw-alias-accent`, `--dsw-alias-doc-surface`, `--dsw-glass-window`, `--dsw-glass-panel`, `--dsw-glass-canvas`, `--dsw-glass-line`, `--dsw-glass-shadow`, `--dsh-radius-control`) were added through the existing `ui-theme` process (static entry plus semantic alias in one change). Any further genuinely new token follows the same process.

## Alternatives considered

- **Penpot file as the only source of truth.** Review would depend on an external tool and the artifact would be hard to archive offline; committed exports keep the review self-contained.
- **A design-token pipeline from Penpot into `ui-theme`.** It would create a second token authority and add build/gate machinery; the frame only needs the 10 `†` tokens, which follow the ordinary `ui-theme` change process instead.
- **Embedding a visual editor (Puck, MIT) in the product.** That is a new user-facing capability with permission, state, and persistence questions, not design tooling, and would need its own specification.
- **tldraw as the design canvas.** Production use requires a paid license, which conflicts with license hygiene for a shipped dependency.
- **Onlook as the primary tool.** Its desktop build is macOS-only today, while the product targets Windows and macOS; Paper is the cross-platform choice.
- **OpenUI as the production generator.** Its output is Tailwind-based and not polished; it stays an ideation-only spike.

## Acceptance criteria

- `ia-design.md`, `design-system.md`, and the `design/` exports (the synced dual-mode `new-frame-final.html`) cover all 25 P0 Core Office surfaces and 16 slot keys, exclude the 4 out-of-scope surfaces (`ui-plugin-market`, `ui-entry-customization`, `ui-settings-account`, `ui-settings-session-log`), and carry a reviewed sign-off.
- Every designed region maps to a slot key in `contracts/frame-slots.md`.
- No `package.json`, `pnpm-lock.yaml`, shipped bundle, or source change results from adopting the tools.
- No design-token pipeline exists; `ui-theme` remains the sole token authority (the 10 `†` tokens enter through a normal `ui-theme` change).

## Risks

- **Onlook edits real files through an agent** — use a throwaway worktree; never commit; treat output as screenshots only.
- **Hosted Paper needs a cloud account for design work** — acceptable because it is not the product; self-host when offline design work is required.
- **OpenUI output is Tailwind-based and not shippable** — ideation only; rebuild in the real stack.
- **Canvas code** — the design canvas is a separate tool; never copy its code into the product.
- **Windows developers** — Onlook desktop is macOS-only; use Paper and the committed exports.
- **Design drift** — map every region to a slot key and do not invent tokens; update `ia-design.md` when the IA changes.
