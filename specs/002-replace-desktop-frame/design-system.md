# New Frame Design System

Status: **Revised final (2026-12-03).** The authoritative token sheet and usage rules for the new desktop frame: Stage-Adaptive Office Workbench, frosted glass, and the full Welcome style (Scheme B). Structural decisions live in [ia-design.md](ia-design.md) §3–§6; visual references live in [design/](design/).

Token naming: `--dsw-*` is the canonical semantic token namespace owned by `packages/client/ui-theme` (`src/styles/design-platform.css`, `src/styles/base.css`). `--dsh-*` carries frame geometry and layout clearance. Color tokens without **†** already have a matching semantic alias today. All 10 CSS tokens marked **†** (`--dsw-alias-bubble-user`, `--dsw-alias-bubble-assistant`, `--dsw-alias-accent`, `--dsw-alias-doc-surface`, `--dsw-glass-window`, `--dsw-glass-panel`, `--dsw-glass-canvas`, `--dsw-glass-line`, `--dsw-glass-shadow`, and `--dsh-radius-control`) are introduced in `packages/client/ui-theme` in Phase 3 (as static entries plus semantic aliases in one change) before frame styling begins; the typography scale, geometry, motion, and region-width names below are introduced alongside them or in the frame stylesheet.

## 1. Principles

- **Frosted chrome, readable stage.** Glass belongs to the window, project rail, AI assistant panel, and status bar. The artifact stage (`frame.canvas`) stays higher-opacity so dense spreadsheets and long-form documents remain legible.
- **One palette, two schemes.** Light and dark use the same semantic names; components never branch on the scheme or write literal colors.
- **Stage-adaptive workbench.** Explore Mode gives the AI assistant the main reading area (single visual container, no chat header; inner column `min(100% − 2 × --dsh-frame-chat-gutter, --dsh-frame-chat-measure-max)` centered — `--dsh-frame-chat-gutter: 32px`, `--dsh-frame-chat-measure-max: 1280px`, ≈`1136px` at `1440px` with the rail open) with no empty canvas placeholder; Document Stage Mode hands the flexible center stage (`≥640px`, `1040px` default at `1440px`) to the active artifact while docking the assistant on the right (`400px`, resizable `340–520px`, collapsible, one compact `≤40px` title line).
- **Calm motion.** Short durations and a single easing curve; reduced motion removes transitions.

## 2. Color tokens

| Token | Light | Dark | Use |
|-------|-------|------|-----|
| `--dsw-alias-label-primary` | `#0f1115` | `#f9fafb` | Body copy, headings, primary icons |
| `--dsw-alias-label-secondary` | `#61666b` | `#cfd3d6` | Supporting copy, secondary icons |
| `--dsw-alias-label-tertiary` | `#81858c` | `#adb2b8` | Metadata, placeholders, inactive rows |
| `--dsw-alias-label-caption` | `#adb2b8` | `#81858c` | Captions and timestamps |
| `--dsw-alias-label-primary-inverted` | `#ffffff` | `#353638` | Text on filled/brand surfaces |
| `--dsw-alias-brand-primary` | `#0f1115` | `#f9fafb` | Brand mark and brand fills |
| `--dsw-alias-button-primary-hover` | `#43454a` | `#ebeef2` | Hover state of the primary button |
| `--dsw-alias-button-elevated-fill` | `#ffffff` | `#43454a` | Elevated buttons and menus on chrome |
| `--dsw-alias-button-floating-hover` | `#f1f3f5` | `#353638` | Hover fill for ghost/floating actions |
| `--dsw-alias-border-l2` | `#0000001a` | `#ffffff1f` | Hairline dividers and input borders |
| `--dsw-alias-border-l4` | `#00000029` | `#ffffff33` | Stronger borders and focus outlines |
| `--dsw-alias-bubble-user` **†** | `#edf3fe` | `#24304a` | User message bubble |
| `--dsw-alias-bubble-assistant` **†** | `#f7f8fa` | `#23262b` | Assistant message bubble |
| `--dsw-alias-accent` **†** | `#4176e6` | `#6c8cff` | Links, selected state, progress |
| `--dsw-alias-doc-surface` **†** | `#ebeff2` | `#2a2d32` | Artifact stage fallback behind sheets and pages |

## 3. Frosted surfaces

CSS-simulated glass for the browser/prototype. On the real desktop the OS window material provides the blur and these tokens remain the tint and border colors.

| Token | Light | Dark | Use |
|-------|-------|------|-----|
| `--dsw-glass-window` **†** | `rgba(255,255,255,.30)` | `rgba(24,25,28,.40)` | Whole window; browser blur `36px` + `saturate(160%)` |
| `--dsw-glass-panel` **†** | `rgba(255,255,255,.24)` | `rgba(24,25,28,.32)` | Rail, conversation panel, status bar; browser blur `18px` |
| `--dsw-glass-canvas` **†** | `rgba(255,255,255,.54)` | `rgba(24,25,28,.60)` | Artifact stage (`frame.canvas`); no blur, higher opacity for readability |
| `--dsw-glass-line` **†** | `rgba(255,255,255,.55)` | `rgba(255,255,255,.14)` | 1px panel borders on frosted surfaces |
| `--dsw-glass-shadow` **†** | `0 28px 70px rgba(15,17,21,.22)` | `0 28px 70px rgba(0,0,0,.52)` | Window elevation |

## 4. Typography

Brand and body use Montserrat. For v1, typography uses only the shipped Montserrat `300 / 400 / 500` weights (`500` covers emphasis, active rows, control labels, and brand moments); weight `600` is deferred until a semibold Montserrat font asset is explicitly added in a separate change so v1 does not depend on an unbundled font asset. UI copy is locale-owned: the client ships typed en and zh dictionaries and the Settings → General → Language row switches them. Paper boards are drawn in English; the Chinese strings follow the zh dictionary.

| Token | Value | Use |
|-------|-------|-----|
| `--dsw-font-family-brand` | `'Montserrat', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif` | All frame, navigation, and conversation copy |
| `--dsw-font-weight-*` | `300` / `400` / `500` (v1 shipped) | Light / regular / medium (`600` deferred until a semibold Montserrat asset is explicitly added) |
| `--dsw-font-display` | `28px / 36px / 300` | Page titles and empty-state headlines |
| `--dsw-font-tagline` | `24px / 40px / 300` | Hero taglines and Welcome-style lead copy |
| `--dsw-font-section` | `20px / 32px / 400` | Section headings inside documents and settings |
| `--dsw-font-body` | `15px / 26px / 300` | Default body and navigation copy |
| `--dsw-font-body-strong` | `15px / 26px / 500` | Emphasis, active nav rows, control labels |
| `--dsw-font-caption` | `13px / 20px / 300` | Captions and secondary metadata |
| `--dsw-font-micro` | `12px / 18px / 300` | Timestamps, status bar, badges |
| `--dsw-font-brand` | `18px / 26px / 300` | Brand name beside the mark |

## 5. Geometry and spacing

| Token | Value | Use |
|-------|-------|-----|
| `--dsh-row-height` | `48px` | Rail rows, list rows, menu rows |
| `--dsh-button-height` | `44px` | Buttons and toolbar controls |
| `--dsh-input-height` | `52px` | Composer and form inputs |
| `--dsw-radius-sm` / `--dsw-radius-md` / `--dsw-radius-lg` / `--dsw-radius-xl` | `8px` / `12px` / `16px` / `20px` | Chips / panels and menus / window / large surfaces |
| `--dsh-radius-control` **†** | `10px` | Buttons and chips |
| `--dsh-space-*` | `4px` / `8px` / `12px` / `16px` / `24px` | Inner padding, gaps, section rhythm |

## 6. Motion

| Token | Value | Use |
|-------|-------|-----|
| `--dsh-motion-standard` | `0.2s` | Hover, focus, and small state changes |
| `--dsh-motion-surface` | `0.3s` | Panel, drawer, and canvas-tab transitions |
| `--dsh-ease` | `cubic-bezier(0.4, 0, 0.2, 1)` | The single easing curve for all transitions |

Reduced motion is honored: `prefers-reduced-motion: reduce` removes panel, drawer, and tab transitions; content changes remain instant.

## 7. Frame geometry

Published by the frame so panels can clear the title bar and align with dual-mode region geometry.

| Token | Value | Region |
|-------|-------|--------|
| `--dsh-frame-chrome-top` | `40px` | Title bar height |
| `--dsh-frame-rail-width` | `240px` | Project rail width when expanded (`0px` collapsed) |
| `--dsh-frame-canvas-min-width` | `640px` | Desktop minimum width of the flexible `frame.canvas` stage in Stage Mode (`0px` in Explore Mode) |
| `--dsh-frame-chat-width` | `400px` | Default Stage-mode `frame.chat` dock width (user-resizable `340px–520px`; `0px` collapsed in Stage Mode) |
| `--dsh-frame-chat-gutter` | `32px` | Horizontal gutter on each side of the Explore-mode `frame.chat` inner column |
| `--dsh-frame-chat-measure-max` | `1280px` | Maximum width of the centered Explore-mode `frame.chat` inner column: `.chat-inner` width = `min(100% − 2 × --dsh-frame-chat-gutter, --dsh-frame-chat-measure-max)` |
| `--dsh-frame-status-height` | `28px` | Active-only status bar height (`0px` when idle) |

At `1440px` reference width, the active horizontal budgets are `240 + 0 + 1200 = 1440px` in Explore Mode (rail open; chat inner column `min(1200 − 2 × 32, 1280) = 1136px` centered), `0 + 1040 + 400 = 1440px` in Stage Mode default (rail auto-collapsed), `240 + 800 + 400 = 1440px` in Stage Mode with rail expanded, and `0 + 1440 + 0 = 1440px` in Stage Mode focus (rail and chat collapsed). The frame keeps publishing `--dsh-frame-top-clearance`, `--dsh-frame-leading-clearance`, `--dsh-frame-overlay-top`, and `--dsh-windows-*` for native title-bar clearance.

## 8. Usage rules

- **Body weight is 300 (v1 weights: 300 / 400 / 500).** Use shipped Montserrat 300 for body, navigation, and conversation copy; 400 for section headings; and 500 for emphasis, active rows, control labels, and brand moments. Weight 600 is deferred until a semibold Montserrat font asset is explicitly added in a separate change.
- **Frosted surfaces are chrome only.** Apply glass to the window, rail, conversation panel, and status bar. Do not frost message bubbles, cards, document pages, spreadsheet grids, or menus inside the canvas; the canvas keeps `glass-canvas` opacity for readability.
- **One blur per window.** On desktop the OS native material (macOS vibrancy / Windows acrylic) plus the 40% tint owns the blur; do not layer CSS `backdrop-filter` on top. CSS blur is the browser/prototype simulation.
- **Paper cannot blur.** Paper exposes fills, borders, and shadows only — no blur, filter, or backdrop support. Paper boards hold the solid/translucent approximation and are not a blur reference.
- **Borders follow the surface.** Use `glass-line` on frosted panels and `border-l2`/`border-l4` on solid surfaces.
- **No literals.** Every color, radius, duration, and font value above must be consumed through its token; components define none locally.
- **Reduced motion is not optional.** Gate transitions on the media query; never animate blur or opacity continuously.

## 9. How to use in code

- Consume `--dsw-*` semantic aliases from `packages/client/ui-theme` through CSS Modules; do not import a second token source.
- Consume `--dsh-*` frame geometry tokens where a panel must clear the title bar or adapt to active region geometry. The frame publishes them; surfaces read them.
- The 10 **†** CSS tokens above are introduced in `packages/client/ui-theme` in Phase 3 (as static entries plus semantic aliases in one change) before frame styling begins; any subsequent token additions follow the same `ui-theme` rule and are documented here.
- The browser/prototype applies `backdrop-filter: blur(36px) saturate(160%)` to the window and `18px` to the rail, conversation, and status panels; desktop builds rely on the native material bridge and must not paint an opaque background over it.
- The companion structural reference is [ia-design.md](ia-design.md) §3–§6 (structure/slots/services authority). Paper (`01M7W00FZQP71YENPNG7RQRWKF`) is the sole visual layer and the T007 visual sign-off target; [design/new-frame-final.html](design/new-frame-final.html) is a read-only offline preview snapshot generated from 4 Paper `export_jsx` artboards — no hand-authored visual CSS/DOM, and not a second visual source. Runtime CSS tokens remain owned by `packages/client/ui-theme`.
