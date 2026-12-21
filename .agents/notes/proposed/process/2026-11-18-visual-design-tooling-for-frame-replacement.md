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
| Paper | Sole visual source of truth for the new frame; all visual changes and T007 visual sign-off happen here | — | The real-time design canvas used for this feature. Paper boards carry the current design (see `specs/002-replace-desktop-frame/ia-design.md`); the committed HTML is only a read-only `export_jsx` preview snapshot |
| OpenUI | Pre-stage generative ideation from prompts | Apache-2.0 | Output is throwaway: Tailwind-based and not shippable (the repo bans Tailwind). Rebuild any chosen direction in the real stack |
| Onlook | Optional live checks against the real repo (macOS only) | Apache-2.0 | Edits real files through an agent; run it on a throwaway git worktree and never commit its changes |
| Penpot | Not adopted — historically considered as primary canvas | MPL-2.0 | See "Alternatives considered". Kept only as a historical/optional reference |
| tldraw | Not adopted | tldraw license | Free in development but paid for production, so it conflicts with the dependency-license rule |

### Artifact form

The reviewed design is committed as `specs/002-replace-desktop-frame/ia-design.md` (Stage-Adaptive Office Workbench IA, structure/slot/service authority), `specs/002-replace-desktop-frame/design-system.md` (token sheet), `contracts/` + `parity-checklist.md`, and the design folder `specs/002-replace-desktop-frame/design/`. Paper is the **sole visual layer**: all layout, spacing, color, type and control styling are authored there, and T007 visual sign-off is against Paper. `design/new-frame-final.html` is a read-only offline preview snapshot generated from Paper `export_jsx` exports of the 4 D1–D5 main artboards (minimal board switcher + real `ui-theme` token stylesheets; no hand-authored visual CSS/DOM). Runtime CSS tokens are owned by `packages/client/ui-theme`. Every designed region maps to a slot key in `contracts/frame-slots.md`.

The frame replacement removes six packages: `ui-layout`, `ui-sidebar`, `ui-sidebar-right`, `ui-dockkit`, `ui-plugin-market`, and `ui-entry-customization`. The design also excludes `ui-settings-account` and `ui-settings-session-log`.

### Review gate

Design owner and engineering approve `ia-design.md`, `design-system.md`, and the design exports (the synced `design/new-frame-final.html` plus `parity-checklist.md`). That approval is the gate that unblocks frame implementation (tasks T007+).

No design-token pipeline is introduced. `packages/client/ui-theme/src/styles/` remains the sole `--dsw-*` authority. The frame reuses existing `--dsw-alias-*` and `--dsh-*` tokens; the 10 `†` new-frame tokens documented in `design-system.md` (`--dsw-alias-bubble-user`, `--dsw-alias-bubble-assistant`, `--dsw-alias-accent`, `--dsw-alias-doc-surface`, `--dsw-glass-window`, `--dsw-glass-panel`, `--dsw-glass-canvas`, `--dsw-glass-line`, `--dsw-glass-shadow`, `--dsh-radius-control`) were added through the existing `ui-theme` process (static entry plus semantic alias in one change). Any further genuinely new token follows the same process.

## Alternatives considered

- **Penpot file as the only source of truth.** Rejected: review would depend on an external tool and the artifact would be hard to archive offline. The current v1.2 model keeps Paper as the sole *visual* source and commits read-only `export_jsx` snapshots for offline preview; structure/slots/services and runtime tokens have separate document/code authorities.
- **A design-token pipeline from Penpot into `ui-theme`.** It would create a second token authority and add build/gate machinery; the frame only needs the 10 `†` tokens, which follow the ordinary `ui-theme` change process instead.
- **Embedding a visual editor (Puck, MIT) in the product.** That is a new user-facing capability with permission, state, and persistence questions, not design tooling, and would need its own specification.
- **tldraw as the design canvas.** Production use requires a paid license, which conflicts with license hygiene for a shipped dependency.
- **Onlook as the primary tool.** Its desktop build is macOS-only today, while the product targets Windows and macOS; Paper is the cross-platform choice.
- **OpenUI as the production generator.** Its output is Tailwind-based and not polished; it stays an ideation-only spike.

## Acceptance criteria

- `ia-design.md`, `contracts/`, and `parity-checklist.md` carry the structural/slot/service authority (15 slot keys, 25 P0 Core surfaces, 4 excluded surfaces); Paper is the sole visual source and T007 visual sign-off target, and `design/new-frame-final.html` is its read-only export preview snapshot — not a second visual source.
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
