# Research: Replace Desktop UI Frame

Phase 0 output. Each item records a decision, its rationale, and the alternatives considered.

## R1. Replacement strategy: a new root-owning package

- **Decision**: Land a new `@forwork/client-ui-frame` package that owns the `root` slot and declares the new IA; leave the old frame packages in place until the new frame is verified, then delete them.
- **Rationale**: The shell alone renders `root` (slots rule: "the shell alone renders `root`"). A new package registering `root` and declaring its own child slots replaces the frame without touching the surface panels, which register through `ctx.slots.inject` into declared slots. This makes the replacement additive and independently verifiable (Principle V) and makes complete deletion a separate, reviewable step.
- **Alternatives considered**:
  - In-place rewrite of `ui-layout`/`ui-sidebar`/`ui-sidebar-right` — rejected: no parallel old/new verification window, contradicts additive-first.
  - Forking the old frame into a renamed copy — rejected: the goal is complete deletion, and a fork leaves the old layout semantics in place.

## R2. The IA is the frame's slot-key topology

- **Decision**: The new IA is expressed as a new set of declared slot keys plus their arrangement (navigation, columns, panels), not as changes inside the surface panels.
- **Rationale**: The current IA is encoded in the frame's slot declarations — `sidebar.panellist` → `main` keyed slots, `sidebar.workspaces`, `sidebar.settings`, `rightbar`, and the `shell.*` window-chrome seats. Redefining which slots exist and where they render changes the IA while panel capability stays intact because panels re-register into the new keys.
- **Alternatives considered**:
  - Changing IA by editing individual panels — rejected: scatters IA decisions across many packages and does not break the old layout as a unit (FR-002).

## R3. Design-first sequence (FR-010)

- **Decision**: Produce two artifacts before implementation: (a) a shipped-surface inventory with the capability/seam each surface needs, then (b) a reviewed IA/layout design built from that inventory.
- **Rationale**: The user confirmed the new IA must be designed first, and that the design depends on knowing the full surface inventory. This gives the acceptance tests a concrete reference and prevents IA rework after panels are remounted.
- **Alternatives considered**: Design-as-you-go — rejected by the user's answer and by FR-010.

## R4. Surface inventory (FR-010a input)

Starting inventory of shipped desktop surfaces (excluding the plugin market, which is removed). Each is a `packages/client/ui-*` plugin that registers into a frame slot; the "capability it needs" is its Cordis service injections plus the slot seats it registers into.

| Surface | Package | Current seat |
|---------|---------|--------------|
| Agent conversation | `ui-conversation` | `main` key `conversation` |
| Document editing | `ui-office-editor` | conversation/tool view (panel) |
| Workspace/session browser | `ui-workspace` | `sidebar.workspaces` |
| Settings | `ui-settings` + `ui-settings-*` | `sidebar.settings` + `main` panel |
| Jobs / background | `ui-jobs` | panel |
| Goal / plan / schedule | `ui-goal`, `ui-plan`, `ui-schedule` | panel |
| Deliverables | `ui-deliverables` | panel |
| Subagents / team | `ui-subagent`, `ui-agent-team` | panel |
| Commands / shortcuts | `ui-commands`, `ui-shortcuts` | panel |
| Skill browser | `ui-skill` | panel |
| Workflow runs | `ui-workflow-run` | panel |
| Plugin manager | `ui-plugin-manager` | panel |
| Plugin market | `ui-plugin-market` | panel — REMOVED |

The concrete inventory is a deliverable of FR-010a, not this research note; this table is the known baseline to verify against the actual `ui-*` package list at design time.

## R5. Fate of the docking engine (`ui-dockkit`)

- **Decision**: Deferred to the IA design (FR-010b). If the new IA keeps a split/panel docking metaphor, the new frame may reuse `ui-dockkit` or replace it; if the new IA drops docking, `ui-dockkit` is deleted with the old frame.
- **Rationale**: `ui-dockkit` is statically linked by the old sidebar and is "an internal engine, not a stable API". Its survival is a property of the new IA, not a standalone decision.
- **Alternatives considered**: Retain unconditionally — rejected (would leave old-frame surface reachable); delete unconditionally — rejected (may be reusable).

## R6. Theme and localization are reused

- **Decision**: The new frame consumes `ui-theme` semantic tokens (`--dsw-*`) and the typed locale system; all new frame copy is locale-owned.
- **Rationale**: Repository-wide rules require locale-owned client copy (`verify-client-ui-i18n`) and no literal colors/Tailwind. The frame introduces new chrome copy that must route through typed dictionaries.
- **Alternatives considered**: Frame-local copy — rejected by repo rule.

## R7. Deletion verification approach

- **Decision**: The old-frame removal is verified by a scripted scan asserting no shipped client artifact imports or references `@forwork/client-ui-layout`, `@forwork/client-ui-sidebar`, or `@forwork/client-ui-sidebar-right` (and `ui-dockkit` if deleted), analogous to the identity scan in Principle I.
- **Rationale**: FR-006 requires executed checks, not inspection. A reachability scan is the narrowest check that proves "no shipped surface may reach the old frame" (FR-005, SC-002).
- **Alternatives considered**: Manual grep/inspection — rejected (violates FR-006 and Principle VI).

## R8. Ephemeral frame state

- **Decision**: The frame keeps its viewing state (active panel, sidebar/rail state, panel widths, arrangement) in a declared store and does not persist it to the session log.
- **Rationale**: The web layer is pure presentation; "nothing that is only how to draw enters the session log". Durable state stays in the session log (FR-007).
- **Alternatives considered**: Persisting layout into the session log — rejected (violates web-layer purity and FR-007).
