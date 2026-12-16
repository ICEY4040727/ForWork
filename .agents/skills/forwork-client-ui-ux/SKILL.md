---
name: forwork-client-ui-ux
description: "Design and review ForWork user-visible UI: alignment, spacing, icons, visual foundation, geometry, states, accessibility, and interaction. Use before UI changes in client, experimental, and app packages; start frame replacements, information-architecture changes, and product-wide visual changes at the redesign stages, and verify affected rendered results before handoff."
---

# ForWork UI development

Use this skill as the entry point for ForWork UI design and review. It covers workflow, visual foundation, geometry, states, accessibility, and interaction; load only the references relevant to the task. Product identity and scope follow [the ForWork constitution](../../../.specify/memory/constitution.md) and Spec-Kit feature specs under `specs/`.

<a id="required-review-loop"></a>
## UI change workflow

Match inspection effort to impact and regression risk; ordinary local changes do not require a full design audit.

| Change | Required inspection | Additional records |
|---|---|---|
| New frame, information architecture, navigation model, or product-wide visual language | Follow the [redesign stages](references/redesign-workflow.md) in order; each landed stage meets the minimum checks below. | Record the stage, chosen visual direction, and archetype/state coverage in the Spec-Kit feature design document under `specs/`. |
| Local copy, icon reuse, color, or spacing | Inspect the actual page, affected neighbors, and relevant states; run applicable tests and minimum checks below. | Briefly report results and any unverified gaps. |
| Page layout, shared components, or global styles | Identify affected consumers; inspect distinct affected layout, content, and state variants in assembled pages. | Briefly state scope; preserve before/after captures when helpful to assess regression risk. |
| Explicit comprehensive review | Cover the agreed regions and relevant states; distinguish inspected results, defects, and uninspected scope. | Use the [review cookbook](../../../docs/cookbook/reviewing-ui-design.md) for coverage records and findings. |

### Minimum checks for affected UI

Open the actual rendered page and inspect the changed element alongside its neighbors rather than judging CSS or an isolated snippet alone:

- **Color and contrast:** inspect light and dark themes, checking foreground/background contrast and dimmed/state text readability.
- **Layout, spacing, typography, and sizing:** inspect a constrained container and long or wrapping content; verify alignment, clipping, and access to actions.
- **Interaction and accessibility:** exercise the changed path plus affected focus (`:focus-visible`), keyboard navigation, accessible labels, disabled, loading, error, expanded, and overlapping states.
- **Shared components or global styles:** trace affected consumers and inspect distinct assembled layouts and states.

If a required scene is unavailable, state what was not checked, why, and how to verify it. Run applicable client tests (`pnpm run test:gui`, plus `pnpm run verify-client-ui-i18n` for copy changes); tests alone do not verify visual appearance. Optional demo recordings can be captured with [record-browser-gif](../record-browser-gif/SKILL.md) when requested or helpful.

## Rule owners and references

| Topic | Section or reference |
|---|---|
| 0-to-1 redesign (frame, IA, navigation, visual language) | [Redesign stages](references/redesign-workflow.md) |
| Shared axes, text starts, centering, tree indentation | [Alignment](references/alignment.md) |
| Semantic groups, gaps, rhythm, section separation | [Spacing and grouping](references/spacing.md) |
| Interface icons, icon-only controls, tooltips, accessible labels | [Icons](references/icons.md) |
| Color, typography, and tokens | [Visual foundation](#visual-foundation); [Web styling](../../../docs/web-styling.md) |
| Component geometry, nested contours, and radii | [Geometry decisions](#component-geometry); [radius standard](../../../docs/ui-radius.md) |
| Feedback lifetime, loading, overlays, platform clearance | [Interaction and feedback](#interaction-and-feedback); [error handling](../forwork-error-handling/SKILL.md) |
| Responsive layout, compact widths, truncation | [Responsive UI](../forwork-responsive-ui/SKILL.md) |
| Copy, sentence case, and locale ownership | [Prose standard](../forwork-prose-standard/SKILL.md), [client instructions](../../../packages/client/AGENTS.md), [primitives catalog](../../../packages/client/ui-primitives/README.md#component-catalog) |
| Density and combined control states | [Principle reference](../../../docs/ui-design-review-cases.md#density) |

## Reuse before adding

Extend existing components, containers, and interactions when the capability fits. Register content into the owning frame's declared slot; do not create a parallel navigation surface or undeclared region. Follow [icon reuse](references/icons.md#reuse-existing-icons-first). Before restructuring, read [client instructions](../../../packages/client/AGENTS.md) and [client defensive patterns](../../../docs/defensive-patterns/client-components.md).

## Visual foundation

- Reuse `ui-theme` tokens and established surface treatments before adding literals.
- Verify colors in light and dark themes; keep ink/background pairs readable, including muted text.
- Feature CSS you add or change uses **font weight ≤500**; emphasize with size or ink (markdown typography tokens are the exception).
- Use theme typography roles or a comparable page's scale rather than inventing one-off sizes.
- Apply [alignment](references/alignment.md) and the [same-foreground rule](references/icons.md#placement-and-use) to icon/text pairs.

## Component geometry

Compare height, radius, curve, inset, and material together using [radius standards](../../../docs/ui-radius.md#radius-scale):

- **Inset:** coordinate inner/outer curves and inset; inspect diagonal whitespace as well as side gaps.
- **Flush or adjoining:** the enclosure owns exposed corners; internal joins stay square without clipping menus or focus rings.
- **Independent child card/group:** use its own role/size tier.
- **Circles/capsules:** use the theme's round-curve exception.

Keep fills, strokes, and overlays stable across hover, pressed, selected, loading, and disabled states. Reuse [card/elevation materials](../../../docs/ui-radius.md#settings-cards) without doubling neutral borders.

## Interaction and feedback

### Feedback surfaces

Follow [error handling](../forwork-error-handling/SKILL.md#localized-actionable-visible-reports) and pick feedback by lifetime:

- Transient success/failure uses the app-wide Toast hosted in an overlay that survives closing the source panel/tab. Do not toast pending states.
- Failed operations retain visible data; failed deletion keeps the row.
- Surface-owned failures use compact in-place notices (e.g., query failure with Retry or field validation); reserve centered full error states for empty panels.
- Keep error text short and plain without leaking internal jargon. Reserve space or overlay notices so neighbors do not shift.

### Loading states

Use skeletons for lists and a centered spinner for other page-level loads. Keep one loading treatment per region.

### Overlays and menus

Verify menus, popovers, and tooltips close on outside click (and Escape when focusable), stay within the viewport with margin, and escape ancestor clipping via a portal when needed. Keep scrollbars inside rounded containers.

### Platform window adaptation

Account for macOS and Windows desktop window chrome. Menu, Modal, and overlay primitives consume `--dsh-frame-top-clearance`; apply local macOS adjustments with scoped `[data-platform='darwin']` overrides rather than changing global variables.

## Redesign decisions

For 0-to-1 redesigns, record the Stage 2 visual direction decision (options, chosen direction, rationale, decider, and date) in the feature spec/design document before styling additional screens. An agent may prepare options and evidence, but does not sign off on product direction on the owner's behalf.
