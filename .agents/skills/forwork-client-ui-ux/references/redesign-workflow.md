# UI redesign stages

Use this reference when a change replaces or restructures shipped UI: a new frame, a different information architecture (IA) or navigation model, or a product-wide visual language. The [UI change workflow](../SKILL.md#required-review-loop) still governs each landed change, and the [review cookbook](../../../../docs/cookbook/reviewing-ui-design.md) governs post-hoc review. This reference covers what comes before either: deciding what the product should become while the number of designed screens is still small.

## Why a redesign needs its own sequence

A local change has a reference — the rest of the page. A redesign has none, so every early screen becomes a precedent. Keep four decisions separate and close them in order: structure (which regions exist), direction (what it looks like), coverage (which component shapes and states exist), and production (how the rest of the product arrives). Each stage below closes one decision; its exit criteria are the evidence that it closed.

| Stage | Decision it closes | Artifact | Wrong turn it prevents |
|---|---|---|---|
| 0. Inventory | What ships, for which user tasks, and what is in scope | Surface inventory with dispositions | Redesigning part of the product from memory |
| 1. Graybox IA | Which regions exist and what lives in each | Shell diagram, slot map, region budget, collapse order | Choosing a visual style before the layout exists |
| 2. One-screen direction | What the product feels like | One hero screen rendered in 2–3 directions, plus the decision record | Styling many screens before a direction is chosen |
| 3. Archetype coverage | Which component shapes and states exist | Archetype × state matrix | Many screens holding many incompatible local solutions |
| 4. Live shell | Whether the direction survives the real stack | The frame, hero and archetypes running in real code | A design board presented as proof the client works |
| 5. Migration | Whether the rest of the product arrives intact | Batch plan, parity checklist, gate results | A big-bang swap with unknown regressions |

## Stage 0 — Inventory the shipped surfaces

List every shipped surface and the user task it serves. Derive the list from code and configuration — slot registrations, route or view tables, package inventory — not from memory. For each surface record its current seat and a disposition: keep its seat, remap it, replace it, or delete it.

Exit criteria:

- Every shipped surface is listed once, with a user task and a disposition.
- The product owner confirms scope and non-goals; engineering confirms the inventory.
- No visual decision is made in this stage.

## Stage 1 — Draw the IA in graybox

Decide regions, not appearance: which regions exist, which surface sits in each, how the window collapses, and what each region may contain. Produce a shell diagram with region sizes, a slot map (`slot key → kind → owner → content`), a region budget that names what each region may and may not hold, and a collapse order for at least three widths.

Exit criteria:

- Every inventory surface maps to exactly one seat; no surface has two homes.
- The slot map uses declared slots and their owning frame; content that needs a new slot changes the map before it changes the frame.
- The collapse order names which region concedes width first and what becomes an overlay.
- The diagram carries no color, typography, shadow or brand decisions; review feedback is about structure, not taste.

## Stage 2 — Choose one direction on one hero screen

Pick the one screen that carries the most product identity and the most constraints — usually the screen the product exists for, not the settings page. Render it at production width in two or three complete visual directions. A direction is a complete set: material, type scale, density, color roles, radius stance and motion. It is not a color swap on one layout.

Exploration tools — Paper boards, static HTML artifacts, sketches — are appropriate here, and their output is disposable. A direction that depends on rendering a tool cannot produce is not a candidate: Paper cannot blur, for example, and generated output built on another CSS system is rewritten before it counts.

Exit criteria:

- The product owner chooses one direction in writing: the options, the chosen direction, why, the rejected alternatives, the decider and the date, recorded in the repository — in the feature design document, or in an Agent Note when the decision is repository-wide.
- The chosen direction fixes the visual language every later screen inherits.
- No second screen is styled before this record exists.
- An agent renders options and explains trade-offs; it never picks the direction.

## Stage 3 — Cover archetypes, not screens

Group the inventory into five to seven component archetypes — shapes that recur across surfaces, such as a navigation list, a document canvas, a conversation panel, a composer, a dialog or menu, an empty state, and a status strip. Render each archetype once at real content density, and define it in five states: empty, loading, normal, overflow (long or narrow content), and error/disabled.

Exit criteria:

- Every inventory surface is covered by exactly one archetype.
- Every archetype defines all five states; overlays also define focus and dismissal.
- Long-content and narrow-width variants exist for text-bearing archetypes, and both themes exist for anything with color.
- Screens are composed from archetypes; a screen that needs a new shape adds an archetype here or returns to Stage 1's slot map.

## Stage 4 — Prove it in the real shell

Implement the frame, the hero screen and the archetypes in real code: tokens from `ui-theme`, controls from `ui-primitives`, declared slot registrations, locale-owned copy, real motion and reduced motion. Run it in the actual browser or Electron shell and inspect both themes, the platform chrome and the minimum checks in the UI change workflow.

Exit criteria:

- The shell runs in the real client, not only in a design tool.
- No literal colors, radii, durations or fonts; primitives are reused or extended rather than duplicated per surface.
- The facts a design board cannot establish are established here: desktop material and blur, platform clearance, font loading, focus behavior, scroll containment and overlay clipping.
- From this stage on, the real shell is the reference and design boards are historical.

## Stage 5 — Migrate in batches and accept visually

Move the remaining surfaces by archetype group, not by package, so each batch is independently verifiable. Maintain a parity checklist that maps every inventory surface to its new seat and its verification. Keep additive-first: the new frame works and is verified before the old frame is deleted, and the deletion is one scheduled, revertible step.

Exit criteria:

- Every inventory surface is verified in its new seat.
- Machine checks pass: typecheck, lint, coverage, and — when a frame is replaced — a reachability check that no shipped surface reaches the old frame.
- Visual acceptance uses the review cookbook evidence: actual pages, both themes, affected states, and before/after captures where the risk warrants them.
- The product owner accepts the result, with a designer when one is available; an agent never signs off its own design.

## Decision protocol (A/B/C)

For a non-designer owner, the question is not “which design is better” but “which product should this be”. Keep the options comparable and the record short:

| Field | Content |
|---|---|
| Options | Two or three named directions: same screen, same content, same width, same fidelity, each with a one-line intent |
| Chosen | One direction, in writing |
| Why | The user task or product quality the direction serves |
| Rejected | Why each other direction lost, so it is not relitigated |
| Decider | The product owner's role and the date |
| Artifacts | Paths or links to the rendered options and the chosen screen |

If no option is acceptable, request another round. Do not blend options silently, and do not let implementation drift the direction without a new record.

## Who decides what

| Decision | Decides | Consulted | Agent role |
|---|---|---|---|
| Scope, user-task priority, non-goals | Product owner | Designer, engineering | Build the inventory; state trade-offs |
| IA, region geometry, slot map | Designer; engineering acting as designer when none is available | Product owner, engineering | Draft the map; check slot feasibility |
| Visual direction (Stage 2) | Product owner, from the designer's options | Engineering cost | Render complete options; never choose |
| Archetype and state coverage | Designer | Engineering | Produce the matrix and renders |
| Tokens, primitives, feasibility | Engineering | Designer | Flag conflicts; extend the shared owners |
| Visual acceptance | Product owner; designer when available | Engineering evidence | Provide evidence; never self-approve |

## Tool roles

| Purpose | Tools | Status |
|---|---|---|
| Early directions and structure review | Paper boards, static HTML artifacts, sketches | Disposable exploration; never acceptance evidence |
| Committed design reference | Renders under the feature's `design/` directory | Reference for review; not proof |
| Acceptance | Real code in the real browser or Electron shell | The only acceptance surface |
| Optional design canvases | Penpot, OpenUI or similar, development only | Optional; no pipeline into the repository and no second token authority |

`ui-theme` remains the only token source. New values enter through its normal static-entry-plus-alias change, never by exporting a design tool's palette.

## Handoffs

- Per-change checks: [UI change workflow](../SKILL.md#required-review-loop) and its minimum checks.
- Review evidence: [review cookbook](../../../../docs/cookbook/reviewing-ui-design.md).
- Execution steps and owner guidance for this sequence: [redesign cookbook](../../../../docs/cookbook/redesigning-ui.md).
- Width, input and collapse rules: [responsive UI](../../forwork-responsive-ui/SKILL.md).
- Tokens and materials: [Web styling](../../../../docs/web-styling.md).
- Slot and package discipline: [client instructions](../../../../packages/client/AGENTS.md).
