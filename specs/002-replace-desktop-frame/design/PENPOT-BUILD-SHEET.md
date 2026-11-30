# Penpot Build Sheet — New Frame

> **Historical.** This build sheet records the 2026-11-19 Penpot exploration under the superseded Rail + Canvas + Inspector IA. The current IA is [`../ia-design.md`](../ia-design.md); the current visual source is [`../design-system.md`](../design-system.md) plus the Paper file `01M7W00FZQP71YENPNG7RQRWKF`. The build details below are kept as the historical record and are not current guidance.

The 2026-11-19 draft used `01-overview.svg` (an importable start board) and the then-current IA draft (§3–§7). This sheet keeps the concrete sizes, names, and token rules from that exploration.

## 1. Artboards (frames)

| Frame | Size | Purpose |
|-------|------|---------|
| `00-overview` | 1440×900 | The region map (rail / canvas / inspector / status / chrome) |
| `01-conversation` | 1440×900 | Default canvas surface + inspector open with a document |
| `02-compact` | 1280×800 | Rail collapsed to icons; inspector collapsible |
| `03-narrow` | 1024×768 | Rail as drawer; inspector as slide-over |
| `10+ surfaces` | 1440×900 | One frame per shipped surface (see `../parity-checklist.md`) |

## 2. Region dimensions (at 1440×900)

| Region | Size | Behavior |
|--------|------|----------|
| chrome | height 40 | window controls · title · global actions; publishes `--dsh-frame-top-clearance` |
| rail | width 240 | collapses to 64 (icons); becomes a drawer < 1024 |
| canvas | flexible | one active surface, keyed by the rail entry |
| inspector | width 320 | contextual: 0 when the active surface declares none; becomes slide-over < 1024 |
| status | height 28 | zero height when empty |
| overlay | full | toasts, dialogs, drag feedback; must not be clipped |

## 3. Token rules (do NOT invent colors)

Map every value to the existing design system, not to new literals:

- Background: `--dsw-alias-bg-*` (canvas/panel/raised)
- Text: `--dsw-alias-label-*` (primary/secondary/tertiary)
- Border: `--dsw-alias-border-*`
- State: `--dsw-alias-state-*` (hover/active/focus)
- Menu / scrollbar / toast: the matching `--dsw-alias-*` groups
- Elevation: `--dsw-elevation-*`
- Frame geometry the code publishes: `--dsh-frame-*`, `--dsh-windows-*`

In Penpot, create **Design Tokens** with the same names so the designer and the `ui-theme` sheet stay
one source. Do not introduce a second token list.

## 4. Frame naming for surfaces

Name each surface frame `NN-<slug>` in `../parity-checklist.md` order (e.g. `10-conversation`,
`11-chat`, `12-tool`, …). Keep the package name in a frame note so the mapping to `surface-inventory.md`
is traceable.

## 5. States to annotate on every surface frame

empty · loading · error · focus/keyboard · reduced-motion. Note overlay safety (menus/dialogs not
clipped by canvas/inspector scrolling).

## 6. Import into Penpot

1. Penpot → project → File → **Import** → choose `01-overview.svg` (or drag it onto the canvas).
2. Convert the imported group to a frame; lock the region rectangles as guides.
3. Build `01-conversation` from it, then clone per surface.

## 7. OpenUI ideation prompts (local qwen2.5:7b)

Run these in OpenUI (point it at Ollama `http://host.docker.internal:11434`, model `qwen2.5:7b`).
Treat output as disposable sketches; rebuild the chosen direction in Penpot.

1. "A desktop agent app layout: a left navigation rail with labels, a large central canvas, a
   collapsible right inspector, and a thin bottom status bar. Minimal top title bar."
2. "Two-pane workspace for a document-editing agent: conversation on the left canvas, document editor
   in a right inspector panel; compact top bar; light neutral theme."
3. "Command-centric desktop shell: a full-width tab strip above a single canvas, plus a slide-over
   inspector; keyboard-first."

## 8. Definition of done for the design

- `01-overview` + `01-conversation` + `02-compact` + `03-narrow` exist.
- Every surface row in `../parity-checklist.md` has a frame and a filled **New-frame seat**.
- All values resolve to existing `--dsw-*`/`--dsh-*` tokens.
- The five open decisions are resolved and reflected, then `ia-design.md` is signed off (T007).
