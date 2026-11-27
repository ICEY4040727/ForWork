# Feature Specification: Replace Desktop UI Frame

**Feature Branch**: `002-replace-desktop-frame`

**Created**: 2026-11-18

**Status**: Draft

**Input**: User description: "开发一套用来替代当前桌面UI的frame，做到可以完全删除原来的frame，新的frame将打破旧frame的layout和IA"

## Clarifications

### Session 2026-11-18

- Q: 删除旧 frame 之前，哪些桌面功能面必须已在新 frame 下完全可用？ → A: 全量 parity，但插件市场（plugin market）不在范围内、可删除；其余所有已发布桌面功能面均须在新 frame 下可用后才删除旧 frame。
- Q: 新 frame 的目标 IA 与 layout 是否已有明确设计？ → A: 需要先设计；但设计依赖先整理出所有功能面及其所需能力/服务接口，整理出来之前难以设计，仍应先设计。

## User Scenarios & Testing *(mandatory)*

### User Story 1 - New Frame Becomes the Desktop Shell (Priority: P1)

The desktop client presents a new UI frame as its shell: a new layout, new information architecture (IA), new navigation, and new panel organization that deliberately break the old frame's layout and IA. A user launches the app and finds every core surface reachable through the new navigation.

**Why this priority**: The frame is the entry point for every other surface; without it no other work is demonstrable, and it is the first independently shippable slice.

**Independent Test**: Launch the desktop app with the new frame active and verify the new layout and IA are in effect and the primary navigation surfaces load, without relying on the old frame.

**Acceptance Scenarios**:

1. **Given** the new frame is the active shell, **When** a user launches the desktop app, **Then** the app renders the new layout and IA, not the old one.
2. **Given** the new frame is active, **When** a user opens the primary navigation, **Then** each core surface (documents, document editing, agent conversation) is reachable through the new navigation.

---

### User Story 2 - Core Capabilities Work Through the New Frame (Priority: P2)

A user opens, edits, and saves a document, and converses with the agent, entirely within the new frame. Existing behavior — lossless editing, version-guarded saves, offline local-first operation — is unchanged; the frame changes organization, not capability.

**Why this priority**: The frame is only valuable if the product's core jobs remain fully usable through it.

**Independent Test**: With the new frame active, open a `.docx`/`.xlsx`, edit it, save it, and run an agent conversation; verify no loss of existing editing or session behavior.

**Acceptance Scenarios**:

1. **Given** a document is open in the new frame, **When** a user edits and saves, **Then** the save is lossless and version-guarded exactly as before the swap.
2. **Given** the new frame is active, **When** a user starts an agent conversation, **Then** the conversation and its session log behave as before the swap.

---

### User Story 3 - Old Frame Is Completely Removed (Priority: P3)

The old frame is deleted in a single, reviewable, revertible step. After deletion, no shipped surface reaches the old frame — no fallback, compatibility shim, or residual layout code — and the app still launches and works end to end.

**Why this priority**: Complete removal is the stated goal of the feature and is gated on Stories 1 and 2 being verified first.

**Independent Test**: After the deletion step, run the removal verification and a full end-to-end launch/edit/save/chat pass; verify zero reachable references to the old frame and that the app still works.

**Acceptance Scenarios**:

1. **Given** the new frame is verified working, **When** the old frame deletion step is applied, **Then** no shipped surface references the old frame (verified by an executed check, not inspection).
2. **Given** the old frame is removed, **When** the deletion step is reverted, **Then** the product returns to the pre-deletion state with no data loss.

---

### Edge Cases

- A user has an open document in an existing session when the frame is replaced: the document must remain open and editable because durable state lives in the session log, not the frame.
- During the additive phase both frames coexist: the new frame must be verifiable and demonstrable without the old frame being required.
- An accidental reference to the old frame after deletion must be caught by the executed check, never silently fall back.
- Unsaved edits at the moment of transition must follow the existing version-guard rules; no path may silently overwrite another actor's change.

## Requirements *(mandatory)*

### Functional Requirements

- **FR-001**: The desktop client MUST present the new UI frame (layout, IA, navigation, panel organization) as its sole shipped shell.
- **FR-002**: The new frame MUST break the old frame's layout and IA; preserving the old navigation structure or visual layout is not required.
- **FR-003**: Users MUST be able to reach every shipped desktop surface — documents, document editing, agent conversation, and any other shipped surface (for the plugin-market exclusion, see FR-009) — from the new frame's navigation. The authoritative enumeration of shipped desktop surfaces is `surface-inventory.md`; until every `verify` row in that inventory is resolved, the parity surface set is not considered defined.
- **FR-004**: The new frame MUST land additively: it MUST be delivered and verified as an independent working surface before the old frame is removed.
- **FR-005**: The old frame MUST be removable in a single, reviewable, revertible step; after removal, no shipped surface MAY reach the old frame (no fallback path, compatibility shim, or residual layout code).
- **FR-006**: The removal MUST be verified by executed checks, not by inspection; the check MUST scan (a) direct imports of old-frame packages in shipped client sources, (b) dependency rows in published package manifests, and (c) bundle wiring rows in `cordis.patch.yml`; documentation and test files are not scanned.
- **FR-007**: Durable state MUST remain in the session log; the frame swap MUST NOT make any durable state frame-owned, and open documents MUST survive the transition.
- **FR-008**: Existing product behavior — lossless editing, version-guarded saves, offline local-first operation — MUST be preserved through the swap; the frame changes organization, not panel capability.
- **FR-009**: The plugin market surface is out of scope for the new frame and MAY be removed; it is not required to be reachable from the new frame.
- **FR-010**: The feature MUST first produce two artifacts before frame implementation: (a) an inventory of shipped desktop surfaces and the capabilities each needs to function, and (b) a reviewed target IA/layout design built from that inventory; reviewed means a sign-off by the design owner and engineering, recorded in `ia-design.md`.
- **FR-011**: External or optional plugins that target the old frame's slot keys (`sidebar.*`, `rightbar`, `shell.*`, and the old `main` panel keys) are out of scope for compatibility: those keys lose support in the removal step, the new frame's declared slot keys become the documented plugin contract in `contracts/frame-slots.md`, and the break is recorded in the upgrade guide. No compatibility shim for the old keys is retained.

### Key Entities

- **UI Frame**: the desktop shell owning layout, information architecture, navigation, and panel organization; the unit being replaced and, once replaced, the unit being deleted.
- **Session**: durable state whose log is the source of truth and whose open-document set must survive the swap.
- **Document**: a first-class session entity that must remain openable and losslessly editable across the swap.

## Success Criteria *(mandatory)*

### Measurable Outcomes

- **SC-001**: 100% of shipped desktop surfaces except the plugin market are reachable from the new frame's navigation without the old layout or IA, counted against `surface-inventory.md` as the authoritative enumeration.
- **SC-002**: After the deletion step, an automated check reports zero reachable references to the old frame in the shipped product, per the FR-006 scan scope.
- **SC-003**: A document opened before the swap remains open and losslessly editable after the swap, with no data loss.
- **SC-004**: Reverting the deletion step restores a fully working product with no data loss.
- **SC-005**: The new frame launches and completes the core journeys (open/edit/save, agent conversation) on both Windows and macOS, verified on the desktop app before the removal step.

## Assumptions

- Scope is the desktop client (Windows and macOS); the web client's frame is out of scope.
- The new frame is built within the ForWork identity (Principle I: `@forwork` scope, `forwork` branding, no DeepSeek brand).
- Document editing (Univer) and agent conversation capabilities are reused through their existing seams; the swap reorganizes the UI and does not re-implement those capabilities.
- The acceptance criteria that define "verified working" for the new frame (the parity checklist plus the automated reachability check) are finalized during the plan phase.
- The old frame removal lands as a single revertible step per Principles V and IX.
- The new frame is designed first: an up-front inventory of shipped surfaces and the capabilities each needs is a prerequisite to the IA/layout design.
- External plugins targeting old-frame slot keys are out of scope; the new frame's slot keys are the documented plugin contract, and the break is recorded in the upgrade guide.
