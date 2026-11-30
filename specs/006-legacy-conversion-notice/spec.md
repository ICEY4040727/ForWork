# Feature Specification: Legacy Conversion Notice on the Preview Tab

**Feature Branch**: `006-legacy-conversion-notice`

**Created**: 2026-11-29

**Status**: Draft

**Input**: User description: "Surface the converted-copy notice on the `.ppt` converted preview tab, which never reads the notice store" (specs/001-office-agent-framework T115; FR-003, FR-011).

## User Scenarios & Testing *(mandatory)*

### User Story 1 - The `.ppt` preview names its converted source (Priority: P1)

When a user opens a legacy `.ppt` presentation from the sidebar, ForWork converts it to a read-only `.pptx` copy and shows that copy in the document-preview tab. Today the conversion notice — "Editing a converted copy of X; the original is unchanged" — is written by the office plugin but is unreadable there, because the `.pptx` preview tab belongs to the `ui-sidebar-documentpreview` plugin, which never sees the office plugin's private notice store. The user sees a converted preview with no explanation of where it came from or that the `.ppt` source is unchanged.

**Why this priority**: The legacy-source notice is a user-visible guarantee that FR-003 requires ("the source stays unchanged") and it already exists for `.doc` and `.xls`. `.ppt` is the one format whose converted copy lands in the read-only preview, so its notice is silently unreachable — a missing piece of the same guarantee, and the only remaining gap.

**Independent Test**: Can be fully tested by rendering a `ui-sidebar-documentpreview` `.pptx` preview tab while a legacy notice for that converted address exists, and asserting the banner text and its dismiss action, without an office editor tab.

**Acceptance Scenarios**:

1. **Given** a legacy `.ppt` source has been converted to a read-only `.pptx` copy with an address, **When** that copy opens in the document-preview tab, **Then** a dismissible banner naming the original `.ppt` source ("converted copy of `<source>`; the original is unchanged") appears, with no office edit surface.
2. **Given** the banner is visible in the preview tab, **When** the user dismisses it, **Then** it stays dismissed for that converted address for the rest of the window's session, matching the office-tab notice behavior.
3. **Given** a `.doc` or `.xls` source converted to an editable `.docx`/`.xlsx` copy, **When** that copy opens in the office tab, **Then** the existing office-tab notice still appears exactly as before (no regression).
4. **Given** a plugin that owns the notice store is disabled, **When** a `.pptx` preview tab opens, **Then** the preview renders normally with no banner and no error (the notice is optional).
5. **Given** the converted `.pptx` tab and the notice store, **When** the converted tab closes, **Then** the notice record is dropped rather than leaking for the whole window (bounded reuse of the existing per-tab cleanup).

### Edge Cases

- The converted `.pptx` tab is opened on a fresh render with no prior notice in this window — no banner appears.
- The user opens the same converted address in two tabs — the banner reflects the shared notice state, and dismissing in one is reflected in the other.
- The office plugin and the document-preview plugin are independently disablable (their own overlay fixtures prove it) — the notice must degrade to absent, never an error.
- A `.doc`/`.xls` conversion that reopens inside the office plugin's own panel must keep its current notice path untouched.
- The notice record is keyed by the converted resource address, which equals the preview tab's `contentId` — so the key is already shared; only the read path is missing.

## Requirements *(mandatory)*

### Functional Requirements

- **FR-001**: The document-preview plugin MUST declare a child-slot seat in its office body for a cross-plugin notice, with the converted resource address as owner data, per Constitution Principle VI (UI crosses packages through slots).
- **FR-002**: The office-editor plugin MUST contribute a legacy-source notice component into that slot, reading its own private notice store and rendering the existing `legacyNotice`/`dismiss` copy.
- **FR-003**: The notice MUST appear for a `.pptx` preview whose converted address has a notice record, must name the original source, and must be dismissible once per window session.
- **FR-004**: The office-editor plugin MUST NOT add any new public value export beyond its Cordis loading surface, and MUST NOT runtime-import the document-preview plugin's values (Constitution VI; `packages/client/AGENTS.md` rule 3).
- **FR-005**: The document-preview plugin MUST NOT acquire the office plugin's store through a value import or a new package edge; the only legal channel is the declared slot plus owner data (Constitution VI).
- **FR-006**: Dismissal MUST write back to the private notice store so the office tab and the preview tab agree on the same notice record.
- **FR-007**: A converted `.pptx` MUST remain a read-only preview, never an editable office tab (FR-003/FR-011 of spec 001, and the omitted `.pptx` pattern).

### Key Entities

- **LegacyConversionNotice**: per-converted-address record `{ source; dismissed }`, owned by the office plugin's private snapshot store, keyed by the converted resource address (== preview tab `contentId`).
- **NoticeChildSlot** (`sidebar.right.tab.document.office.notice`): a list child slot owned by the document-preview office body, carrying the resource address as owner data; the office plugin registers a contributor.

## Success Criteria *(mandatory)*

### Measurable Outcomes

- **SC-001**: A converted `.ppt` preview tab shows the source-naming, dismissible notice in at least one automated component test of the preview plugin's office body.
- **SC-002**: Dismissal writes the `dismissed` flag to the shared notice store, proven by a test that renders the same notice through the office panel and asserts it is dismissed.
- **SC-003**: No new public value export from either plugin, and no runtime package import in either direction (verified by the existing dynamic-module/`dsh.client` gates at build).
- **SC-004**: `.doc`/`.xls` conversion and notice behavior has zero regressions (existing `legacy-open.spec.tsx` stays green unchanged).
- **SC-005**: With either plugin disabled, the preview renders with no banner and no error (an overlaid fixture or optional-service test covers one of the two).

## Assumptions

- Both plugins mount in the same Cordis browser app (`packages/bundle/web-app/cordis.patch.yml`), so a slot contribution registered at apply time is visible to the preview body at render time; the notice data itself stays plugin-private and never crosses as a ReactNode, per the client rules.
- The notice's lifetime stays window-scoped (the office README calls it "this window's plugin state"); no session persistence is added by this feature.
- The banner sits inside the preview body (below the frame header), matching the office panel's banner placement; the `PreviewFrame.banner` prop is not required because the office renderer does not use `PreviewFrame` at all.
- T118's replace-in-place behavior is already landed: the converted copy opens in the legacy tab's place, so this feature only adds the read path the preview was missing.