# Plan: Adopt Real-Time Visual Design Tooling for the Frame Replacement

Status: implementation-ready (dev-only tooling; no product/runtime change)

## Goal

Use real-time visual design tooling to produce the reviewed IA/layout design that FR-010 requires before the new desktop frame is implemented, without adding any product dependency.

This deploys `A + C`:
- **Paper** (primary): cross-platform design canvas used to author the new IA, layout, panel organization, and interaction annotations. Penpot was previously considered and is not adopted.
- **OpenUI** (pre-stage only): prompt-driven generative mockups used only to explore directions; output is discarded.
- **Onlook** (optional, macOS only): live visual tweaks against the real repo on a throwaway worktree.

## Locked decisions

- These tools are **dev-only**. Nothing is added to `package.json`, `pnpm-lock.yaml`, shipped bundles, or the app.
- Design artifact form (Option A): `ia-design.md` + exported PNG/SVG + layout/interaction annotations committed under the feature dir; the Paper board is linked, not the sole source.
- **No design-token pipeline.** `packages/client/ui-theme/src/styles/` stays the sole `--dsw-*` authority. The new frame reuses `--dsw-alias-*` semantic aliases; `--dsh-*` runtime variables stay as they are. Any genuinely new token follows the existing `ui-theme` process (static entry + semantic alias in one change), not a Paper export.
- Licensing: OpenUI and Onlook are Apache-2.0; Penpot was considered and is not adopted. tldraw is excluded (paid for production).

## Deliverables

- `specs/002-replace-desktop-frame/surface-inventory.md` (FR-010a; feeds the existing T004).
- `specs/002-replace-desktop-frame/ia-design.md` (FR-010b; feeds the existing T005).
- `specs/002-replace-desktop-frame/design/` — exported board overview + per-surface PNG/SVG and annotations.
- A durable Agent Note recording the tool choice, licenses, and "dev-only" status (feeds T006).

## Tasks (ordered)

1. Check out the Paper canvas per the tooling note and create the feature board set scoped to this feature.
2. (Optional) Run OpenUI locally via Docker (`ghcr.io/wandb/openui`) and generate 2–3 candidate layouts from prompts; pick a direction. Do not commit output or copy its Tailwind markup.
3. Produce `surface-inventory.md` first (T004): every shipped `packages/client/ui-*` surface except the plugin market, with the slot seat and capabilities each needs.
4. Build the design in Paper: an overview board plus one frame per primary surface; the new navigation model, panel organization, window-chrome seats, responsive breakpoints, and interaction/state annotations. Map every region to slot keys in `contracts/frame-slots.md`.
5. Decide `ui-dockkit` keep/drop as part of the IA design and record it in `ia-design.md` (resolves the open point in research R5).
6. Export PNG/SVG (or screenshots) into `specs/002-replace-desktop-frame/design/`.
7. Write `ia-design.md` (T005): purpose, principles (deliberately breaks old layout/IA), IA tree, slot-key topology, region→slot map, window-chrome seats, responsive rules, states/annotations, links to exports and the Paper file (`01M7W00FZQP71YENPNG7RQRWKF`), and a reviewed sign-off line.
8. (Optional, macOS only) Install Onlook, point it at a **throwaway git worktree** of this repo, and use it to sanity-check the design against the real dev server. Never let it commit; discard code changes.
9. Run the review gate: design owner + engineering approve `ia-design.md` and the exports. This gate blocks frame implementation (T007+ in `tasks.md`).
10. Record the tool decision, licenses, and dev-only status in the Agent Note (T006), and cross-link it from `ia-design.md`.

## Risks and mitigations

- **Onlook edits real files via an agent** → use a throwaway worktree; never commit; treat its output as screenshots only.
- **Hosted Paper needs a cloud account for design work** → acceptable because it is not the product; switch to self-host if offline design work is required.
- **OpenUI output is Tailwind-based and not shippable** (repo bans Tailwind) → ideation only; rebuild the chosen direction in the real stack.
- **MPL-2.0 is not applicable** (Penpot not adopted) → no canvas code enters the product.
- **Windows developers** → Onlook desktop is macOS-only; skip it and use Paper + the design artifact.
- **Token drift** → do not invent tokens in Paper; map to existing `--dsw-alias-*`; new tokens go through `ui-theme`.

## Out of scope

- Embedding a visual editor in the product (that would be a new feature needing `/speckit.specify`).
- A design-token pipeline or any build/gate for token sync.
- Any runtime dependency on Paper, OpenUI, Onlook, or tldraw.

## Validation

- `ia-design.md` and `design/` exports exist, cover every shipped surface except the plugin market, and carry a reviewed sign-off.
- Every designed region maps to a slot key in `contracts/frame-slots.md`.
- `git status` after the work shows only docs/spec artifacts — no `package.json` or `pnpm-lock.yaml` changes, no source edits.
- The Agent Note records the tools, licenses, and dev-only status.

## Execution note

This plan adds documentation/design artifacts and sets up external design tools; it requires file writes that the plan agent cannot perform. Switch to an implementation-capable agent to execute tasks 1–10.
