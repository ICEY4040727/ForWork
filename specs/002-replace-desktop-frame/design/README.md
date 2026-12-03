# Design Exports

English | [中文](README.zh.md)

This folder holds the exported visual design for the new frame (FR-010b). It is a **design reference**, not a build input: nothing here is imported by code, and no dependency is added.

## What goes here

- `01-overview.png` — the Stage-Adaptive IA overview boards (Explore Mode and Document Stage Mode across rail / canvas / chat / chrome / status / overlay).
- `NN-<surface>.png|svg` — one frame per P0 Core Office surface (25 boards) plus any needed on-demand P1 reference boards, mapped to `../parity-checklist.md`.
- `annotations/` — layout, interaction, state, and responsive notes that are hard to read from the images.

Naming: zero-padded order prefix + surface slug, e.g. `02-conversation.png`, `07-office-editor.png`.

## Paper

The source design lives in the Paper file `01M7W00FZQP71YENPNG7RQRWKF` (Stage-Adaptive Workbench and 25 P0 Core Office surface boards, per `../ia-design.md`, superseding the earlier 50-board fixed-split draft):

- Paper document: `01M7W00FZQP71YENPNG7RQRWKF`
- Tooling note: `.agents/notes/proposed/process/2026-11-18-visual-design-tooling-for-frame-replacement.md`

Paper is a design tool only. It is not a runtime or build dependency, and its boards are not imported by any code. Boards exported from the Paper file land in this folder.

## Rules

- Do not invent design tokens here; map to existing `--dsw-alias-*` and `--dsh-*` variables. Any genuinely new token goes through `packages/client/ui-theme` (static entry + semantic alias in one change).
- Keep every exported frame mapped to a slot key in `../contracts/frame-slots.md` and a region in `../ia-design.md`.
- Update the exports when the structure changes; the reviewed `../ia-design.md` is the authority.
