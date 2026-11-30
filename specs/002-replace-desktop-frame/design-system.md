# New Frame Design System

Status: **Final (2026-11-20).** The authoritative token sheet and usage rules for the new desktop frame: document-first layout, frosted glass, and the full Welcome style (Scheme B). Structural decisions live in [ia-design.md](ia-design.md) §3–§6; visual references live in [design/](design/).

Token naming: `--dsw-*` is the canonical semantic token namespace owned by `packages/client/ui-theme` (`src/styles/design-platform.css`, `src/styles/base.css`). `--dsh-*` carries frame geometry and layout clearance. Color tokens without **†** already have a matching semantic alias today. Tokens marked **†**, plus the typography scale, geometry, motion, and region-width names below, are the target contract and are introduced through the normal `ui-theme` or frame change (a static entry plus a semantic alias in one change).

## 1. Principles

- **Frosted chrome, readable canvas.** Glass belongs to the window, rail, conversation panel, and status bar. The document canvas stays higher-opacity so long-form text remains legible.
- **One palette, two schemes.** Light and dark use the same semantic names; components never branch on the scheme or write literal colors.
- **Document-first.** The center canvas is the primary reading and editing surface; the right conversation panel is fixed-width chrome.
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
| `--dsw-alias-doc-surface` **†** | `#ebeff2` | `#2a2d32` | Document canvas fallback behind pages |

## 3. Frosted surfaces

CSS-simulated glass for the browser/prototype. On the real desktop the OS window material provides the blur and these tokens remain the tint and border colors.

| Token | Light | Dark | Use |
|-------|-------|------|-----|
| `--dsw-glass-window` **†** | `rgba(255,255,255,.30)` | `rgba(24,25,28,.40)` | Whole window; browser blur `36px` + `saturate(160%)` |
| `--dsw-glass-panel` **†** | `rgba(255,255,255,.24)` | `rgba(24,25,28,.32)` | Rail, conversation panel, status bar; browser blur `18px` |
| `--dsw-glass-canvas` **†** | `rgba(255,255,255,.54)` | `rgba(24,25,28,.60)` | Document canvas; no blur, higher opacity for readability |
| `--dsw-glass-line` **†** | `rgba(255,255,255,.55)` | `rgba(255,255,255,.14)` | 1px panel borders on frosted surfaces |
| `--dsw-glass-shadow` **†** | `0 28px 70px rgba(15,17,21,.22)` | `0 28px 70px rgba(0,0,0,.52)` | Window elevation |

## 4. Typography

Brand and body use Montserrat. The shipped font assets cover 300/400/500; weight 600 needs a semibold Montserrat asset before it can be used. UI copy is locale-owned: the client ships typed en and zh dictionaries and the Settings → General → Language row switches them. Paper boards are drawn in English; the Chinese strings follow the zh dictionary.

| Token | Value | Use |
|-------|-------|-----|
| `--dsw-font-family-brand` | `'Montserrat', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif` | All frame, navigation, and conversation copy |
| `--dsw-font-weight-*` | `300` / `400` / `500` / `600` | Light / regular / medium / semibold |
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

Published by the frame so panels can clear the title bar and keep fixed widths.

| Token | Value | Region |
|-------|-------|--------|
| `--dsh-frame-chrome-top` | `40px` | Title bar height |
| `--dsh-frame-rail-width` | `240px` | Navigation rail |
| `--dsh-frame-canvas-width` | `764px` | Document canvas |
| `--dsh-frame-chat-width` | `436px` | Conversation panel |
| `--dsh-frame-status-height` | `28px` | Status bar |

The total is `240 + 764 + 436 = 1440px`. The 764px canvas replaces the earlier 767px draft that overflowed by 3px. The frame keeps publishing `--dsh-frame-top-clearance`, `--dsh-frame-leading-clearance`, and `--dsh-frame-overlay-top` for native title-bar clearance.

## 8. Usage rules

- **Body weight is 300.** Use Montserrat 300 for body, navigation, and conversation copy; 500 for emphasis, active rows, and control labels; 400 for section headings; 600 only for display-level brand moments.
- **Frosted surfaces are chrome only.** Apply glass to the window, rail, conversation panel, and status bar. Do not frost message bubbles, cards, document pages, or menus inside the canvas; the canvas keeps `glass-canvas` opacity for readability.
- **One blur per window.** On desktop the OS native material (macOS vibrancy / Windows acrylic) plus the 40% tint owns the blur; do not layer CSS `backdrop-filter` on top. CSS blur is the browser/prototype simulation.
- **Paper cannot blur.** Paper exposes fills, borders, and shadows only — no blur, filter, or backdrop support. Paper boards hold the solid/translucent approximation and are not a blur reference.
- **Borders follow the surface.** Use `glass-line` on frosted panels and `border-l2`/`border-l4` on solid surfaces.
- **No literals.** Every color, radius, duration, and font value above must be consumed through its token; components define none locally.
- **Reduced motion is not optional.** Gate transitions on the media query; never animate blur or opacity continuously.

## 9. How to use in code

- Consume `--dsw-*` semantic aliases from `packages/client/ui-theme` through CSS Modules; do not import a second token source.
- Consume `--dsh-*` frame geometry tokens where a panel must clear the title bar or match the fixed region widths. The frame publishes them; surfaces read them.
- New tokens are added in `packages/client/ui-theme` as a static entry plus a semantic alias in the same change, then documented here. Until then, the **†** entries above are targets, not available variables.
- The browser/prototype applies `backdrop-filter: blur(36px) saturate(160%)` to the window and `18px` to the rail, conversation, and status panels; desktop builds rely on the native material bridge and must not paint an opaque background over it.
- The companion structural reference is [ia-design.md](ia-design.md) §3–§6; the visual starting draft is [design/new-frame-final.html](design/new-frame-final.html).
