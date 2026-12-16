---
description: "Run a UI redesign from surface inventory to visual acceptance: stage sequence, artifacts, owner decisions and checks."
---

# Cookbook: redesign a UI

English | [中文](redesigning-ui.zh.md)

## Summary

Use this cookbook when a change replaces or restructures shipped UI — a new desktop frame, a different information architecture or navigation model, or a product-wide visual language. It is the execution companion to the [redesign stages](../../.agents/skills/forwork-client-ui-ux/references/redesign-workflow.md); that reference owns the rules, artifacts and exit criteria, and this page explains how to run each stage and what the owner is deciding. Local changes follow the [UI change workflow](../../.agents/skills/forwork-client-ui-ux/SKILL.md#required-review-loop); an explicitly requested review uses the [review cookbook](reviewing-ui-design.md).

The sequence exists because a redesign has no reference page. Every early screen becomes a precedent, so the expensive mistakes happen early: styling many screens before choosing a direction, rebuilding the old layout instead of redesigning the information architecture, or treating a design board as proof that the real client works. The stages make those mistakes cheap to catch.

## Table of Contents

- [1. Decide whether this is a redesign](#triage)
- [2. Stage 0: inventory the surfaces](#inventory)
- [3. Stage 1: draw the graybox IA](#graybox)
- [4. Stage 2: choose a direction](#direction)
- [5. Stage 3: cover archetypes and states](#archetypes)
- [6. Stage 4: build the live shell](#live-shell)
- [7. Stage 5: migrate and accept](#migration)
- [What to record, and where](#records)
- [Common failure modes](#failure-modes)
- [Further Exploration](#further-exploration)
- [Dev Note](#dev-note)

<a id="triage"></a>
## 1. Decide whether this is a redesign

Classify the change before choosing a process. The stages apply only when the structure or the product-wide visual language changes; using them for a local fix spends the owner's decision time on the wrong question.

| Change | Process |
|---|---|
| Copy, icon, color, spacing or one control's local layout | [UI change workflow](../../.agents/skills/forwork-client-ui-ux/SKILL.md#required-review-loop) |
| One page or component family restructured inside the existing frame | Lightweight path plus [review evidence](reviewing-ui-design.md) when the risk warrants it |
| New frame, regions, navigation model or information architecture | Stages 0–5 |
| New or replaced design language across shipped surfaces | Stages 0–5, with Stage 3 expanded to every affected family |
| A capability added inside the current structure | Ordinary feature work; use the UI skill for the surfaces it touches |

The stages need three roles, which one person may hold on a small team: a product owner who decides scope and direction, a designer who proposes structure and coverage (engineering acts in this role when no designer is available), and engineering, which owns tokens, primitives and feasibility. Name the people in the plan before Stage 2; an unassigned decision stalls the work later.

<a id="inventory"></a>
## 2. Stage 0: inventory the surfaces

Start from what ships, not from what you remember. Derive the inventory from the code: slot registrations (`ctx.slots.register`, `registerFactory`), route or view tables, and the client package list. Include surfaces that are easy to forget — menus, dialogs, empty states, status strips, settings pages — because a surface missing from the inventory becomes a regression at the swap.

| Surface | User task | Current seat | Disposition |
|---|---|---|---|
| A shipped screen, panel, dialog or menu | The task a user completes there | Its current slot, route or window region | Keep, remap, replace or delete |

Done when every shipped surface has a task and a disposition, the product owner has confirmed scope and non-goals, and engineering has confirmed the inventory against the code. Do not discuss color in this stage; a visual preference raised now has no artifact to attach to and will be raised again later.

<a id="graybox"></a>
## 3. Stage 1: draw the graybox IA

Decide the regions before their appearance. Draw the shell with named regions and pixel sizes at the reference window width, then fill it with gray boxes labelled by the inventory's surfaces. Gray is deliberate: it keeps the review on structure, and it prevents a polished mockup from winning an argument about layout.

Write the slot map beside the diagram. Each row names the slot key, its kind, its owning frame and the content registered into it. A surface that needs a slot absent from the map is a map change, not a local exception.

| Slot key | Kind | Owning frame | Content |
|---|---|---|---|
| The declared key, such as `frame.canvas` | single, list or keyed | The frame that declares it | The inventory surfaces registered there |

Then fix the region budget — what each region may and may not contain — and the collapse order: which region concedes width first, which becomes an overlay, and what remains at the narrowest supported width. Test the collapse order on the diagram, not in code.

Done when every inventory surface maps to exactly one seat, the diagram and slot map agree, and the collapse order is defined for at least three widths. Review this stage with color removed; feedback about taste waits for Stage 2, where it has options to attach to.

<a id="direction"></a>
## 4. Stage 2: choose a direction

This is the decision the rest of the redesign inherits, and the one a non-designer owner most needs prepared. Pick the hero screen: the one that carries the product's identity and the most constraints. A settings page proves nothing about the product; the screen users spend their day in does.

Prepare two or three complete directions on that same screen. A direction includes material, type scale, density, color roles, radius stance and motion — not one swapped accent color. Render every option at production width with the same content and the same states. Paper boards and static HTML are appropriate here; the output is disposable.

Run the decision as a comparison, not a taste vote. For each option, state in one line the product quality it serves — for example “calm reading surface with the conversation as a fixed companion” versus “denser workspace with more visible controls”. Ask the owner which product they want, not which rectangle looks better. Record the choice where the next agent will find it, using the reference's decision-record fields; do not leave it in chat.

| Field | What to write |
|---|---|
| Options | Two or three named directions with one-line intents and artifact links |
| Chosen | One direction |
| Why | The user task or product quality it serves |
| Rejected | Why each other direction lost |
| Decider | The product owner's role and the date |

Done when the record exists in the repository, the chosen direction is fixed, and no second screen has been styled. If no option is acceptable, run another round; never blend options without a new record.

<a id="archetypes"></a>
## 5. Stage 3: cover archetypes and states

Screens are combinations of a few recurring shapes. Name five to seven archetypes from the inventory — for a document-first desktop client, a navigation list, a document canvas, a conversation panel, a composer, a dialog or menu, an empty state and a status strip — and render each once at real content density. Then define each archetype across five states.

| State | What it proves |
|---|---|
| Empty | The surface explains itself and offers the first action |
| Loading | A stable skeleton or spinner exists at the final size |
| Normal | The common case fits, with real labels in the shipped locales |
| Overflow | Long text, long lists, narrow containers and wrapping hold |
| Error/disabled | Failure is visible, actionable and does not collapse the layout |

Add focus and dismissal to overlays. Map every inventory surface to exactly one archetype; a screen that fits no archetype reveals either a missing archetype or a surface that belongs in another region — resolve that here or return to Stage 1, and do not special-case it later.

Done when the matrix has no empty cell that the product ships, both themes exist for anything with color, and the long-content and narrow-width variants have been rendered.

<a id="live-shell"></a>
## 6. Stage 4: build the live shell

Implement the frame, the hero screen and the archetypes with the real owners: `ui-theme` tokens, `ui-primitives` controls, declared slots, locale dictionaries and the theme's motion rules. Do not restyle a design board's CSS into the client; rebuild the chosen direction on the primitives. Extending a primitive is normal; a per-surface copy of a control is a defect the review will find.

| Check | Why the design board cannot settle it |
|---|---|
| Desktop material, blur and translucency | Paper cannot blur; the real window material and backdrop layering differ from any mockup |
| Platform chrome and title-bar clearance | macOS and Windows clearances come from the frame's geometry tokens |
| Font loading and metrics | The shipped font assets and fallbacks change line boxes |
| Focus, hover, disabled and reduced motion | They are runtime states, not pictures |
| Scroll containment, overlay clipping and viewport fit | They depend on the real DOM and window |

Run the client in the actual browser or Electron shell at production width, in both themes, and inspect the affected states with the [minimum checks](../../.agents/skills/forwork-client-ui-ux/SKILL.md#minimum-checks-for-affected-ui). From this point the running client is the reference; design boards become historical artifacts.

Done when the shell runs, no literal colors or geometry values were introduced, and the facts above are verified in the real client.

<a id="migration"></a>
## 7. Stage 5: migrate and accept

Migrate by archetype group rather than by package, so each batch can be verified on its own and a bad batch is revertible. Keep the additive-first order: the new frame and its surfaces work before the old frame is deleted; the deletion is one scheduled step with its own review.

Maintain the parity checklist as the acceptance ledger: every inventory surface, its new seat, the command or scene that verifies it, and the result. Run the machine checks — typecheck, lint, coverage, and a reachability check when a frame is replaced — and collect the visual evidence the [review cookbook](reviewing-ui-design.md) defines: actual pages, both themes, affected states, before/after captures where the risk warrants them. Keep generated evidence in `.ui-review/` at the checkout root.

Done when every inventory surface is verified in its new seat, the machine checks pass, and the product owner has accepted the result with a designer when one is available. An agent may prepare all of the evidence; it does not sign off its own design.

<a id="records"></a>
## What to record, and where

| Artifact | Home |
|---|---|
| Surface inventory, slot map, region budget, collapse order | The feature design document under `specs/<feature>/` |
| Direction decision (options, chosen, why, decider, date) | The same design document, or an Agent Note for a repository-wide language |
| Archetype × state matrix and renders | `specs/<feature>/design/` |
| Parity checklist and gate results | `specs/<feature>/parity-checklist.md` and the PR's verification section |
| Before/after captures | `.ui-review/`, linked from the review evidence |
| Durable rationale and what was given up | An Agent Note |

<a id="failure-modes"></a>
## Common failure modes

| Symptom | Cause | Correction |
|---|---|---|
| Every screen needs rework after a direction change | Screens were styled before Stage 2 | Return to the hero screen and re-decide; migration waits |
| The new frame resembles the old one | The old layout's CSS was treated as the starting point | Redo Stage 1 from the inventory and the user tasks |
| A polished mockup wins a layout argument | The graybox was skipped or already colored | Re-present the structure in gray and compare regions |
| State bugs appear only after migration | Archetypes were not defined across the five states | Fill the matrix before migrating that group |
| Design and implementation drift apart | The design tool stayed the reference after Stage 4 | Accept from the running client; treat boards as historical |
| The direction is blamed on the agent | No recorded owner decision | Record the Stage 2 fields and name the decider |

<a id="further-exploration"></a>
## Further Exploration

- [Redesign stages](../../.agents/skills/forwork-client-ui-ux/references/redesign-workflow.md) — the normative stages, exit criteria, decision protocol and tool roles.
- [Review cookbook](reviewing-ui-design.md) — coverage records, findings and visual evidence.
- [UI design principles and review cases](../ui-design-review-cases.md) — the judgment criteria each stage's review applies.
- [Web UI style reference](../web-styling.md) — tokens, materials and component reuse.
- [Responsive UI](../../.agents/skills/forwork-responsive-ui/SKILL.md) — width, input and collapse rules.

<a id="dev-note"></a>
## Dev Note

None.
