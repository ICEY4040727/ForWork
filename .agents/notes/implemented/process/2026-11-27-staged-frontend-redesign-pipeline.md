# Agent Note: A staged frontend redesign pipeline

Status: implemented

English | [中文](2026-11-27-staged-frontend-redesign-pipeline.zh.md)

## Problem

The repository already had detailed UI constraints — tokens owned by `ui-theme`, primitives owned by `ui-primitives`, slot composition, alignment and review cases — and a [cookbook for reviewing a change](../../../../docs/cookbook/reviewing-ui-design.md) after it exists. It had no method for a redesign. A frame replacement or a product-wide visual language had no defined order, artifacts or decision owner, so work drifted into the expensive sequence: styling many screens before the information architecture and the visual direction were settled, rebuilding the old layout's CSS instead of redesigning the structure, and treating a design board as evidence that the running client worked. The client UI skill also carried upstream assumptions — a fixed right sidebar and a named reviewer roster — that do not hold here, and a non-designer product owner had no place in the process to make the one decision only they can make.

This note records the pipeline that replaces that gap. Its normative rules live in the client UI skill, its execution manual lives in the cookbook, and this note records why the shape was chosen and what it costs.

## Decision

A redesign runs as six stages, each closing one decision before the next opens:

- Stage 0 inventories every shipped surface with its user task and a disposition, derived from code rather than memory.
- Stage 1 fixes the graybox information architecture: regions, slot map, region budget and collapse order, without color or typography.
- Stage 2 renders one hero screen in two or three complete visual directions; the product owner chooses one, and the choice is recorded in the repository.
- Stage 3 defines five to seven archetypes, each across empty, loading, normal, overflow and error/disabled, and maps every surface to one of them.
- Stage 4 implements the frame, the hero and the archetypes in real code with the real token and primitive owners; the running client becomes the reference.
- Stage 5 migrates by archetype group, verifies each surface against a parity checklist, runs the machine checks and collects owner acceptance.

Three roles make the stages usable without a dedicated design department. The product owner decides scope and direction; a designer proposes structure and coverage when one is available, with engineering holding that role otherwise; engineering owns tokens, primitives and feasibility. An agent prepares options, artifacts and evidence but never chooses a direction or approves its own design.

The toolchain separates exploration from acceptance. Paper boards and static HTML are disposable exploration; renders committed under the feature's `design/` directory are review references; the running browser or Electron client is the only acceptance surface. Penpot, OpenUI and similar canvases stay optional development-only tools with no pipeline into the repository, and `ui-theme` remains the only token source.

The pipeline has one home per fact. The [redesign stages](../../../skills/forwork-client-ui-ux/references/redesign-workflow.md) own the normative rules, exit criteria, decision protocol and tool roles. The [redesign cookbook](../../../../docs/cookbook/redesigning-ui.md) owns the execution steps and owner guidance. The Spec-Kit [plan template](../../../../.specify/templates/plan-template.md) adds a UI redesign gate: a feature that replaces or restructures shipped UI records its stage, approved direction and archetype/state coverage, and generates no implementation tasks before the direction is approved.

The client UI skill changed with the decision. Its workflow table and rule-owner map route redesigns to the new reference; the reuse rule binds content to the owning frame's declared slots instead of naming a fixed sidebar; and the approval rule no longer cites a dated roster — it requires product-owner review, a designer when available, and the recorded Stage 2 decision.

## Alternatives considered

- **Keep post-hoc review as the only design process.** Review judges what exists; it cannot recover a wrong information architecture or a direction chosen by accident. The review cookbook remains the evidence owner after a change, not a substitute for the sequence that produces it.
- **Make a design canvas the primary source and commit its boards.** A second source of visual truth imports the old frame's assumptions when it starts from the old CSS, and it cannot express blur, platform chrome or runtime states. Paper and static HTML cover exploration at lower cost, and the real client is the only surface that can be accepted.
- **Build a design-token pipeline from the design tool into `ui-theme`.** It creates a second token authority and a generation gate for a problem the repository does not have; `ui-theme` already owns the token lifecycle through a static entry plus semantic aliases.
- **Require a dedicated designer for every redesign.** The role is not always available, and blocking on it leaves the work without a process. The role-based protocol keeps the owner decision explicit and lets engineering hold the design role when necessary.
- **Let the agent choose the direction or sign off its own design.** An agent can render options and explain trade-offs, but it cannot carry the product accountability the decision requires, and self-approval hides the reversal cost until late implementation.
- **Style all surfaces first and let the direction emerge.** This produces many local solutions, none inherited from a shared direction, and every later direction change reopens all of them.

## Consequences

A redesign now has explicit stages, reviewable artifacts and a recorded owner decision, so the most expensive mistakes become visible while only one screen exists. The cost is process weight: a full redesign needs the inventory, the graybox, one recorded direction and an archetype matrix before implementation, and a direction change after Stage 2 needs a new record rather than a quiet CSS edit.

The pipeline governs design decisions, not packaging, signing or release mechanics, and it does not apply to local UI changes, which keep the lightweight skill path. Because acceptance happens in the real client, a redesign cannot be declared complete from design artifacts alone; platform and runtime checks must run.

The executed checks for this documentation change are the documentation gates that cover the new pair and note: `pnpm run test:docs`, including translation pairing, links, wrap, budgets and Agent Note format, plus the updated plan-template hash in the Spec-Kit manifest.

## Testing

No runtime behavior changed, so there is no unit test for the sequence. The documentation gates listed under Consequences are the executed checks, and the first feature to run the pipeline records its stage artifacts and parity checklist.

## Related

- [Redesign stages](../../../skills/forwork-client-ui-ux/references/redesign-workflow.md)
- [Redesign cookbook](../../../../docs/cookbook/redesigning-ui.md)
- [Review cookbook](../../../../docs/cookbook/reviewing-ui-design.md)