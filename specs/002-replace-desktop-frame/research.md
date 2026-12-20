# Research: Replace Desktop UI Frame

Phase 0 output. Each item records a decision, its rationale, and the alternatives considered.

## R1. Replacement strategy: a new root-owning package

- **Decision**: Land a new `@forwork/client-ui-frame` package that owns the `root` slot and declares the new IA; leave the old frame packages in place until the new frame is verified, then delete them. During the additive window, `@forwork/client-ui-frame` is wired with `disabled: true` in `packages/bundle/web-app/cordis.patch.yml` (avoiding a `root` slot collision with `ui-layout`), and `packages/client/ui-frame/frame-preview.overlay.yml` flips `ui-layout`/`ui-sidebar`/`ui-sidebar-right` off and `ui-frame` on for independent US1/US2 verification via `--patch`.
- **Rationale**: The shell alone renders `root` (slots rule: "the shell alone renders `root`"). A new package registering `root` and declaring its own child slots replaces the frame without touching the surface panels, which register through `ctx.slots.inject` into declared slots. This makes the replacement additive and independently verifiable (Principle V) and makes complete deletion a separate, reviewable step.
- **Alternatives considered**:
  - In-place rewrite of `ui-layout`/`ui-sidebar`/`ui-sidebar-right` — rejected: no parallel old/new verification window, contradicts additive-first.
  - Forking the old frame into a renamed copy — rejected: the goal is complete deletion, and a fork leaves the old layout semantics in place.

## R2. The IA is the frame's slot-key topology **plus injected behavior contracts**

- **Decision**: The new IA is expressed as a new set of declared slot keys plus their arrangement (navigation, columns, panels), **and** a set of injected Cordis services that replace the old frame's cross-plugin behavior faces. The 2026-12-03 increment adds [`contracts/frame-services.md`](contracts/frame-services.md) for `ctx.frameNavigation` (replacing `ctx.layout`), `ctx.canvasTabs` (replacing `ctx.sidebarRightTabs`), `ctx.canvas` (replacing `ctx.sidebarRight`), and `ctx.canvasSelection` (new selection-pill seam). UI still crosses packages through slots; behavior crosses through injected services, never through another feature plugin's `/client` import.
- **Rationale**: The current IA is encoded both in the frame's slot declarations — `sidebar.panellist` → `main` keyed slots, `sidebar.workspaces`, `sidebar.settings`, `rightbar`, and the `shell.*` window-chrome seats — and in cross-plugin services (`ctx.layout`, `ctx.sidebarRightTabs`, `ctx.sidebarRight`). Redefining which slots exist and where they render changes the visible IA, while the service replacements preserve panel capability (tab arbitration, dirty-close veto, draft flush, navigation cancellation) when panels re-register into the new keys. Measured old-service coupling: 63 `ctx.layout`/old-frame occurrences across 40 files and 75 `sidebarRight*` occurrences across 21 files, so a slot-only redesign would leave the body of the application bound to deleted faces.
- **Alternatives considered**:
  - Changing IA by editing individual panels — rejected: scatters IA decisions across many packages and does not break the old layout as a unit (FR-002).
  - Slot-only migration with an ad-hoc compatibility shim for `ctx.layout`/`ctx.sidebarRight` — rejected: Constitution Principle IX forbids fallback paths, and US3 requires all old faces unreachable after a single revertible deletion step.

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

The concrete inventory is a deliverable of FR-010a, not this research note; this table is the initial baseline expanded into [`surface-inventory.md`](surface-inventory.md) and [`parity-checklist.md`](parity-checklist.md) (`51 inventoried product surfaces = 48 retained [25 P0 Core + 8 P1 Contextual + 15 P1 Advanced] + 3 excluded` [`ui-entry-customization`, `ui-settings-account`, `ui-settings-session-log`], plus separately removed `ui-plugin-market` = 4 excluded total).

## R5. Fate of the docking engine (`ui-dockkit`)

- **Decision**: Resolved in [`ia-design.md`](ia-design.md) §11: `ui-dockkit` is dropped and deleted with the old frame because the new Stage-Adaptive IA uses a pure `frame.canvas.tab` strip and the `files` canvas tab instead of split-tree docking (`frame.rail.files` was removed by owner annotation D5, 2026-12-20).
- **Rationale**: `ui-dockkit` is statically linked by the old sidebar and is "an internal engine, not a stable API". Dropping split-tree docking eliminates unnecessary chrome complexity and prevents old-frame layout semantics from lingering.
- **Alternatives considered**: Retain unconditionally — rejected (would leave old-frame surface reachable); keep docking for multi-pane canvas splits — rejected (conflicts with single active artifact stage and spreadsheet readability).

## R6. Theme and localization are reused

- **Decision**: The new frame consumes `ui-theme` semantic tokens (`--dsw-*`) and the typed locale system; all new frame copy is locale-owned.
- **Rationale**: Repository-wide rules require locale-owned client copy (`verify-client-ui-i18n`) and no literal colors/Tailwind. The frame introduces new chrome copy that must route through typed dictionaries.
- **Alternatives considered**: Frame-local copy — rejected by repo rule.

## R7. Deletion verification approach

- **Decision**: The old-frame removal is verified by a scripted scan (`scripts/verify-frame-removal.ts`) covering all six FR-006 scan categories, with negative tests proving each category rejects planted violations: (a) direct imports of removed packages (`@forwork/client-ui-layout`, `@forwork/client-ui-sidebar`, `@forwork/client-ui-sidebar-right`, `@forwork/client-ui-dockkit`, `@forwork/client-ui-plugin-market`, `@forwork/client-ui-entry-customization`) in shipped client sources, (b) dependency rows in published manifests, (c) `cordis.patch.yml` wiring rows for removed packages, (d) old injected service names (`ctx.layout`, `ctx.sidebarRight`, `ctx.sidebarRightTabs`), (e) desktop `cordis.patch.yml` wiring confirming excluded `ui-settings-account` and `ui-settings-session-log` are absent, and (f) shipped client sources confirming zero residual `--dsh-sidebar-*` CSS variables, analogous to the identity scan in Principle I.
- **Rationale**: FR-006 requires executed checks, not inspection. A reachability scan covering packages, services, excluded desktop wiring, and legacy sidebar CSS variables is the narrowest executed check that proves no shipped surface reaches the old frame or excluded wiring (FR-005, FR-006, SC-002).
- **Alternatives considered**: Manual grep/inspection — rejected (violates FR-006 and Principle VI).

## R8. Ephemeral frame state

- **Decision**: The frame keeps its non-durable, writable viewing state (`activeTabIdBySession`, `navigationCollapsed`, `navigationCollapsedReason`, `navigationPinned`, `chatPanelOpen`, `chatPanelWidth`) in a declared store; `activeCanvasKey` is a **derived getter** from `ctx.canvas.activeTab.definitionId` and is never stored, and `canvasTabOrder` has been removed in favor of the controller-owned `ctx.canvas.openTabs` list. No frame state enters the session log. Explore vs. Document Stage mode is derived purely from `activeCanvasKey === null`, and the per-session active `.tabId` is resolved from the injected canvas controller (see `data-model.md`).
- **Rationale**: The web layer is pure presentation; "nothing that is only how to draw enters the session log". Durable state stays in the session log (FR-007), and deriving mode from `activeCanvasKey` eliminates state drift. The 2026-12-03 contract increment fixes the earlier conflation of renderer key, document instance id, and Session scope: two documents of the same renderer kind can be open in different tabs, and a Session switch must not reuse another Session's tab.
- **Alternatives considered**: Persisting layout into the session log — rejected (violates web-layer purity and FR-007); storing a separate mutable mode boolean — rejected (can drift from the active artifact tab).

## R9. Stage-Adaptive Workbench and Tiered Surface Governance (2026-12-03 revision)

- **Decision**: Replace the earlier fixed-split `240 + 764 + 436` document-first draft and flat un-tiered surface chrome with a Stage-Adaptive Office Workbench (`Explore Mode` when `activeCanvasKey === null`, `Document Stage Mode` when `activeCanvasKey !== null`), open project files as the `files` canvas tab (`ctx.canvas.openPage('files', sessionId)`), keep Settings as a modal in `frame.overlay` (triggered by `frame.rail.settings`), and govern all `51` inventoried product surfaces (`48 retained = 25 P0 Core Office + 8 P1 Contextual + 15 P1 Advanced / Demoted` and `3 excluded`: `ui-entry-customization`, `ui-settings-account`, `ui-settings-session-log`), plus separately removed `ui-plugin-market` (`4 excluded total`).
- **Rationale**: ForWork's target workflow begins with raw source-file intake and natural-language schema design before opening live `.xlsx`/`.docx` workbooks. A fixed three-column split wastes `764px` on an empty document home during intake and pinches wide spreadsheets to `764px` during editing; flattening coding-agent harness features (`Trajectory`, `Schedules`, `Subagent`, `Team`, `Terminal`, `Plugins`) into primary chrome obscures the three-object office mental model, while retaining `ui-settings-account` and `ui-settings-session-log` conflicts with Constitution Principles I and II. Keeping `frame.chat` in a single persistent root slot prevents `ui-conversation` remounts across mode transitions, and modal Settings keeps `frame.canvas` strictly for user documents.
- **Alternatives considered**:
  - Fixed three-column `240 + 764 + 436` layout with an empty "document home" and canvas Settings — rejected (wastes screen space in both intake and spreadsheet editing, forces unnecessary rewrite of `ui-settings-general`'s modal seam, and mixes Settings into document tabs).
  - Hard-deleting all coding-agent harness packages immediately — rejected (preserves capability optionality for power users via `/` commands and Settings → Advanced without cluttering primary office chrome).
