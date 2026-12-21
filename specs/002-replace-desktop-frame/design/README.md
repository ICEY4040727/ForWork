# Design Exports

English | [中文](README.zh.md)

This folder holds the exported visual design for the new frame (FR-010b). It is a **design reference**, not a build input: nothing here is imported by code, and no dependency is added.

## What goes here

- `new-frame-final.html` — the **synced dual-mode HTML reference** for the Stage-Adaptive Office Workbench (updated 2026-12-20 with owner annotations D1–D5). Open it in a browser to toggle Explore Mode (`240px` rail with the Claude Code–style project → session tree — brand header, New Session, Add Project, expandable projects with nested sessions, Settings; `flex: 1` chat as a single visual container with a centered column `min(100% − 2 × 32px gutter, 1280px)` = `1136px` at the `1440px` reference width, no chat header; no empty canvas placeholder) and Document Stage Mode (rail default collapsed `0px`, expandable to `240px`, compact `≤40px` conversation title line; `flex: 1` canvas `≥640px` with tab strip — `0号台账.xlsx`, `0号台账.pdf`, and the `文件 · 销售台账` files tab — and the `ActiveDocumentSelection` selection pill; `400px` right chat dock resizable `340–520px` / collapsible), the top-bar 「打开文件标签」 demo button (enters Stage Mode and activates the files tab), Light/Dark, the active-only `frame.status`, the modal Settings page in `frame.overlay`, and the annotation layer (`显示标注`) that marks the 12 root-scoped slots + 3 keyed child seats = 15 slot keys and the 25 P0 Core Office surfaces. It links the real stylesheets in `packages/client/ui-theme/src/styles/` and mirrors the 10 `†` tokens from `../design-system.md`; the 4 excluded surfaces (`ui-plugin-market`, `ui-entry-customization`, `ui-settings-account`, `ui-settings-session-log`) are only named in the exclusion legend, which also notes that removing "Ungrouped" and multi-folder projects are delivered by spec 007.
- `01-overview.svg` — the Stage-Adaptive IA overview boards (Explore Mode and Document Stage Mode across rail / canvas / chat / chrome / status / overlay).
- `NN-<surface>.png|svg` — one frame per P0 Core Office surface (25 boards) plus any needed on-demand P1 reference boards, mapped to `../parity-checklist.md`.
- `annotations/` — layout, interaction, state, and responsive notes that are hard to read from the images.

Naming: zero-padded order prefix + surface slug, e.g. `02-conversation.png`, `07-office-editor.png`.

## Paper

The source design lives in the Paper file `01M7W00FZQP71YENPNG7RQRWKF`, synced 2026-12-21 to the Stage-Adaptive Workbench with owner annotations D1–D5 (per `../ia-design.md`, superseding the earlier 50-board fixed-split draft). Its main page `New Frame — Stage-Adaptive (D1–D5)` holds 4 D1–D5 main artboards — Explore Mode, Document Stage Mode — Sheet, Document Stage Mode — Files Tab & Project Menu, and Settings Modal Overlay; the 3 excluded-surface artboards were deleted, and the old artboard pages are archived below the divider. The committed HTML reference `new-frame-final.html` is synced to the same dual-mode layout and is the artifact the owner reviews for T007 visual sign-off:

- Paper document: `01M7W00FZQP71YENPNG7RQRWKF`
- Tooling note: `.agents/notes/proposed/process/2026-11-18-visual-design-tooling-for-frame-replacement.md`

Paper is a design tool only. It is not a runtime or build dependency, and its boards are not imported by any code. Boards exported from the Paper file land in this folder.

## Rules

- Do not invent design tokens here; map to existing `--dsw-alias-*` and `--dsh-*` variables (including the 10 `†` new-frame tokens documented in `../design-system.md`). Any genuinely new token goes through `packages/client/ui-theme` (static entry + semantic alias in one change).
- Keep every exported frame mapped to a slot key in `../contracts/frame-slots.md` and a region in `../ia-design.md`.
- Update the exports when the structure changes; the reviewed `../ia-design.md` is the authority.
