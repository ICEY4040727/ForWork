# Design Exports

English | [中文](README.zh.md)

This folder holds the exported visual design for the new frame (FR-010b). It is a **design reference**, not a build input: nothing here is imported by code, and no dependency is added.

## What goes here

- `new-frame-final.html` — a **read-only offline preview snapshot** generated from the Paper file's four D1–D5 main artboards via `export_jsx` (2026-12-22). Open it in a browser to switch the four exported artboards — Explore Mode, Document Stage Mode — Sheet, Document Stage Mode — Files Tab & Project Menu, and Settings Modal Overlay. The page carries only a minimal board-switcher and the real `ui-theme` token stylesheets; all visuals are Paper-exported inline styles/tokens, with no hand-authored visual CSS/DOM. Paper is the sole visual source of truth and the T007 visual sign-off target; structural/slot/service authority stays in `../ia-design.md` + `../contracts/` + `../parity-checklist.md`.
- `01-overview.svg` — the Stage-Adaptive IA overview boards (Explore Mode and Document Stage Mode across rail / canvas / chat / chrome / status / overlay).
- `NN-<surface>.png|svg` — one frame per P0 Core Office surface (25 boards) plus any needed on-demand P1 reference boards, mapped to `../parity-checklist.md`.
- `annotations/` — layout, interaction, state, and responsive notes that are hard to read from the images.

Naming: zero-padded order prefix + surface slug, e.g. `02-conversation.png`, `07-office-editor.png`.

## Paper

Paper file `01M7W00FZQP71YENPNG7RQRWKF` is the **sole visual source of truth** for the new frame (Stage-Adaptive Workbench, owner annotations D1–D5); all visual changes are made in Paper and T007 visual sign-off is against Paper. Per `../ia-design.md` (superseding the earlier 50-board fixed-split draft), its main page `New Frame — Stage-Adaptive (D1–D5)` holds 4 D1–D5 main artboards — Explore Mode, Document Stage Mode — Sheet, Document Stage Mode — Files Tab & Project Menu, and Settings Modal Overlay; the 3 excluded-surface artboards were deleted, and the old artboard pages are archived below the divider. The committed `new-frame-final.html` is a read-only export snapshot of those 4 boards, not a second visual source:

- Paper document: `01M7W00FZQP71YENPNG7RQRWKF`
- Tooling note: `.agents/notes/proposed/process/2026-11-18-visual-design-tooling-for-frame-replacement.md`

Paper is a design tool only. It is not a runtime or build dependency, and its boards are not imported by any code. Boards exported from the Paper file land in this folder as read-only preview snapshots; do not hand-edit their visual DOM/CSS.

## Rules

- Do not invent design tokens here; map to existing `--dsw-alias-*` and `--dsh-*` variables (including the 10 `†` new-frame tokens documented in `../design-system.md`). Any genuinely new token goes through `packages/client/ui-theme` (static entry + semantic alias in one change).
- Keep every exported frame mapped to a slot key in `../contracts/frame-slots.md` and a region in `../ia-design.md`.
- Update the exports when the structure changes; the reviewed `../ia-design.md` is the authority.
