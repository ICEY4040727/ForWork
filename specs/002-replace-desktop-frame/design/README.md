# Design Exports

English | [中文](README.zh.md)

This folder holds the exported visual design for the new frame (FR-010b). It is a **design reference**, not a build input: nothing here is imported by code, and no dependency is added.

## What goes here

- `01-overview.png` — the full IA board (rail / canvas / inspector / chrome).
- `NN-<surface>.png|svg` — one frame per shipped surface, in the order of `../surface-inventory.md`.
- `annotations/` — layout, interaction, state, and responsive notes that are hard to read from the images.

Naming: zero-padded order prefix + surface slug, e.g. `02-conversation.png`, `07-office-editor.png`.

## Penpot

The source design lives in Penpot, linked here once the project is created:

- Penpot project: _TBD (add URL)_
- Tooling note: `.agents/notes/proposed/process/2026-11-18-visual-design-tooling-for-frame-replacement.md`

Penpot is a design tool only. It is not a runtime or build dependency, and its MPL-2.0 code is never copied into the product.

## Rules

- Do not invent design tokens here; map to existing `--dsw-alias-*` and `--dsh-*` variables. Any genuinely new token goes through `packages/client/ui-theme` (static entry + semantic alias in one change).
- Keep every exported frame mapped to a slot key in `../contracts/frame-slots.md` and a region in `../ia-design.md`.
- Update the exports when the structure changes; the reviewed `../ia-design.md` is the authority.
