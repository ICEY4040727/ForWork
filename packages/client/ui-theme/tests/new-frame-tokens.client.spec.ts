/** New-frame design tokens (design-system.md §2-§3, §5; T008a): 10 † tokens in ui-theme. */
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import { parseRules } from './stylesheet-scan.ts'

const platform = readFileSync(fileURLToPath(new URL('../src/styles/design-platform.css', import.meta.url)), 'utf8')
const base = readFileSync(fileURLToPath(new URL('../src/styles/base.css', import.meta.url)), 'utf8')

/** Declarations of every rule whose selector list includes exactly this selector, merged in source order. */
function declarationsFor(css: string, selector: string): Map<string, string> {
  const declarations = new Map<string, string>()
  for (const rule of parseRules(css)) {
    if (!rule.selectors.includes(selector)) continue
    for (const [property, value] of rule.declarations) declarations.set(property, value)
  }
  return declarations
}

const light = declarationsFor(platform, 'body')
const dark = declarationsFor(platform, 'body[data-ds-dark-theme]')

/**
 * Resolve a value through `var(--name)` chains within one scheme (falling back to Light static entries).
 * @param nameOrValue - Custom-property name or raw value.
 * @param scheme - Declarations for the scheme under test.
 * @returns The final literal value.
 */
function resolve(nameOrValue: string, scheme: Map<string, string>): string {
  let value = nameOrValue
  for (let depth = 0; depth < 8; depth += 1) {
    const reference = /^var\(\s*(--[\w-]+)\s*\)$/.exec(value)
    if (!reference) break
    const [, name = ''] = reference
    const next = scheme.get(name) ?? light.get(name)
    if (next === undefined) throw new Error(`unresolved token ${name}`)
    value = next
  }
  if (value.startsWith('var(')) throw new Error(`unresolved nested value ${value}`)
  return value
}

/**
 * Normalize a color literal (hex, rgb(), rgba()) to `r,g,b,a` with a 0–1 alpha.
 * @param literal - CSS color literal.
 * @returns Normalized comparable string, or the trimmed input when it is not a color.
 */
function normalizeColor(literal: string): string {
  const trimmed = literal.trim()
  const hex = /^#([0-9a-f]{6})$/i.exec(trimmed)
  if (hex) {
    const value = hex[1] ?? ''
    const [r, g, b] = [0, 2, 4].map(index => Number.parseInt(value.slice(index, index + 2), 16))
    return `${r},${g},${b},${(1).toFixed(2)}`
  }
  const rgb = /^rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)\s*(?:,\s*([\d.]+)\s*)?\)$/.exec(trimmed)
  if (rgb) {
    const [, r = '', g = '', b = '', a = '1'] = rgb
    return `${Number(r)},${Number(g)},${Number(b)},${Number(a).toFixed(2)}`
  }
  return trimmed
}

/**
 * Normalize a shadow literal so spacing and leading-zero differences do not matter.
 * @param literal - CSS box-shadow literal.
 * @returns Comparable string.
 */
function normalizeShadow(literal: string): string {
  const rgba = /rgba?\([^)]*\)/.exec(literal)
  const color = rgba ? normalizeColor(rgba[0]) : ''
  const geometry = literal.replace(/rgba?\([^)]*\)/, '').trim().replace(/\s+/g, ' ')
  return `${geometry} ${color}`.trim()
}

const colorTokens: [name: string, lightValue: string, darkValue: string][] = [
  ['--dsw-alias-bubble-user', '#edf3fe', '#24304a'],
  ['--dsw-alias-bubble-assistant', '#f7f8fa', '#23262b'],
  ['--dsw-alias-accent', '#4176e6', '#6c8cff'],
  ['--dsw-alias-doc-surface', '#ebeff2', '#2a2d32'],
]

const glassTokens: [name: string, lightValue: string, darkValue: string][] = [
  ['--dsw-glass-window', 'rgba(255,255,255,.30)', 'rgba(24,25,28,.40)'],
  ['--dsw-glass-panel', 'rgba(255,255,255,.24)', 'rgba(24,25,28,.32)'],
  ['--dsw-glass-canvas', 'rgba(255,255,255,.54)', 'rgba(24,25,28,.60)'],
  ['--dsw-glass-line', 'rgba(255,255,255,.55)', 'rgba(255,255,255,.14)'],
  ['--dsw-glass-shadow', '0 28px 70px rgba(15,17,21,.22)', '0 28px 70px rgba(0,0,0,.52)'],
]

describe('new-frame design tokens (design-system.md §2-§3, §5)', () => {
  it.each(colorTokens)('defines %s in Light and Dark with the design-system.md values', (name, lightValue, darkValue) => {
    expect(light.has(name)).toBe(true)
    expect(dark.has(name)).toBe(true)
    expect(normalizeColor(resolve(light.get(name) ?? '', light))).toBe(normalizeColor(lightValue))
    expect(normalizeColor(resolve(dark.get(name) ?? '', dark))).toBe(normalizeColor(darkValue))
  })

  it.each(glassTokens)('defines %s in Light and Dark with the design-system.md values', (name, lightValue, darkValue) => {
    expect(light.has(name)).toBe(true)
    expect(dark.has(name)).toBe(true)
    expect(normalizeShadow(resolve(light.get(name) ?? '', light))).toBe(normalizeShadow(lightValue))
    expect(normalizeShadow(resolve(dark.get(name) ?? '', dark))).toBe(normalizeShadow(darkValue))
  })

  it('maps solid color aliases through neutral-named static entries and never introduces deepseek in new names', () => {
    for (const [name] of colorTokens) {
      for (const scheme of [light, dark]) {
        const value = scheme.get(name) ?? ''
        const staticName = /^var\(\s*(--dsw-static-[\w-]+)\s*\)$/.exec(value)?.[1]
        expect(staticName, `${name} should alias a --dsw-static-* entry`).toBeDefined()
        expect(staticName?.includes('deepseek')).toBe(false)
        expect(scheme.has(staticName ?? '')).toBe(true)
      }
    }
    for (const name of [...colorTokens, ...glassTokens].map(([token]) => token)) {
      expect(name.includes('deepseek')).toBe(false)
    }
  })

  it('defines --dsh-radius-control: 10px in base.css :root', () => {
    const root = declarationsFor(base, ':root')
    expect(root.get('--dsh-radius-control')).toBe('10px')
  })
})
