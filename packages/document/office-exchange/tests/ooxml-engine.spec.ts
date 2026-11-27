/**
 * LibreOffice import/render smoke for saved DOCX, DOCM, and XLSX outputs.
 *
 * This is an import/render smoke, not a no-repair proof: LibreOffice can repair
 * a malformed package silently and the kit reports no repair diagnostics, so a
 * successful PDF render does not show that the saved package opens without
 * repair. Desktop Word and Excel are unavailable on the release host, so no
 * matrix establishes that claim; it is a disclosed residual risk. The bundled
 * kit cannot import macro-enabled Word packages at all (it admits only
 * `.doc/.docx/.odt` Writer inputs and a plain-docx main content type), so the
 * `.docm` case verifies the saved macro package and records that limit as a skip.
 */
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { Context } from '@forwork/cordis'
import { ConversionError, createConverter } from '@deepseek-ai/libreoffice-kit'
import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import LocalOfficeExchange from '../src/index.ts'
import { open } from '../src/package/ooxml-package.ts'
import type { SourcePackage } from '../src/package/types.ts'

const FIXTURES = fileURLToPath(new URL('./fixtures/', import.meta.url))
const DOCX_FIXTURE = join(FIXTURES, 'roundtrip.docx')
const XLSX_FIXTURE = join(FIXTURES, 'roundtrip.xlsx')

/** Per-render engine deadline, matching the legacy conversion test budget. */
const RENDER_TIMEOUT_MS = 180_000

/** Editable fixture formats this smoke saves and renders. */
type SmokeFormat = 'docx' | 'docm' | 'xlsx'

/** A formula-bearing fixture the import/render smoke saves and hands to the engine. */
interface FormulaFixture {
  /** Fixture file name under `fixtures/`. */
  readonly file: string
  /** File-name stem that keeps each render target distinct. */
  readonly label: string
  /** Save target format; `.docm` keeps the VBA project. */
  readonly format: 'docx' | 'docm'
}

/** A mixed image/object fixture the import/render smoke saves and hands to the engine. */
interface MixedFixture {
  /** Fixture file name under `fixtures/`. */
  readonly file: string
  /** File-name stem that keeps each render target distinct. */
  readonly label: string
  /** Save target format; all mixed fixtures are plain DOCX. */
  readonly format: 'docx'
  /** Relationship targets under `word/` the saved package must still carry. */
  readonly mediaTargets: readonly string[]
}

const INLINE_FORMULA_FIXTURE: FormulaFixture = {
  file: 'preserve-formula.docx',
  label: 'inline-formula',
  format: 'docx',
}

const DISPLAY_FORMULA_FIXTURE: FormulaFixture = {
  file: 'preserve-formula-display.docx',
  label: 'display-formula',
  format: 'docx',
}

const MACRO_FORMULA_FIXTURE: FormulaFixture = {
  file: 'preserve-formula-macro.docm',
  label: 'macro-formula',
  format: 'docm',
}

const MIXED_FIXTURES: readonly MixedFixture[] = [
  {
    file: 'preserve-multi-media.docx',
    label: 'multi-media',
    format: 'docx',
    mediaTargets: ['media/image1.png', 'media/image2.jpeg', 'media/image3.emf'],
  },
  {
    file: 'preserve-mixed-run.docx',
    label: 'mixed-run',
    format: 'docx',
    mediaTargets: ['media/mixed-run.png'],
  },
  {
    file: 'preserve-embedded-object.docx',
    label: 'embedded-object',
    format: 'docx',
    mediaTargets: ['embeddings/oleObject1.bin', 'media/ole-preview.png'],
  },
]

let ctx: Context
let workspace: string
let availability: Promise<string | undefined> | undefined

/** Report why the render smoke must skip, or `undefined` when the engine exists. */
function unavailableReason(): Promise<string | undefined> {
  availability ??= probeEngine()
  return availability
}

async function probeEngine(): Promise<string | undefined> {
  try {
    const converter = await createConverter()
    await converter.dispose()
    return undefined
  } catch (error) {
    if (error instanceof ConversionError && error.code === 'unavailable') return error.message
    throw error
  }
}

async function sourcePackageOf(path: string): Promise<SourcePackage> {
  return open(new Uint8Array(await readFile(path)), { maxEntries: 10_000 }).source
}

/**
 * Render saved package bytes through the bundled engine and assert the reported
 * result and the PDF signature. This is an import/render smoke only: a rendered
 * PDF shows the engine imported the package, not that it needed no repair.
 * @param bytes - Saved package bytes to render.
 * @param label - Distinct file-name stem for the temporary input and output.
 * @param format - Saved package format, used for the file extension.
 */
async function renderSavedBytes(bytes: Uint8Array, label: string, format: SmokeFormat): Promise<void> {
  expect(bytes.byteLength).toBeGreaterThan(0)
  const inputPath = join(workspace, `saved-${label}.${format}`)
  const outputPath = join(workspace, `rendered-${label}.${format}.pdf`)
  await writeFile(inputPath, bytes)

  const converter = await createConverter({ timeoutMs: RENDER_TIMEOUT_MS })
  try {
    const result = await converter.render({ inputPath, outputPath })
    expect(['native', 'wasm']).toContain(result.backend)
    expect(Array.isArray(result.missingFonts)).toBe(true)
    const pdf = new Uint8Array(await readFile(outputPath))
    expect(pdf.byteLength).toBeGreaterThan(0)
    expect(new TextDecoder().decode(pdf.subarray(0, 5))).toBe('%PDF-')
  } finally {
    await converter.dispose()
  }
}

/**
 * Save one fixture through the exchange writer with its source package and
 * render the saved bytes through the bundled engine.
 * @param format - Fixture and target format under test.
 */
async function renderSavedFixture(format: 'docx' | 'xlsx'): Promise<void> {
  const fixture = format === 'docx' ? DOCX_FIXTURE : XLSX_FIXTURE
  const exchange = ctx.officeExchange
  const read = await exchange.read(fixture)
  const written = await exchange.write(read.snapshot, format, await sourcePackageOf(fixture))
  await renderSavedBytes(written.bytes, 'roundtrip', format)
}

/**
 * Save any editable DOCX/DOCM fixture through the exchange writer as an
 * identity save.
 * @param fixture - Formula or mixed fixture under test.
 * @returns the saved package bytes.
 */
async function saveFixture(fixture: FormulaFixture | MixedFixture): Promise<Uint8Array> {
  const path = join(FIXTURES, fixture.file)
  const exchange = ctx.officeExchange
  const read = await exchange.read(path)
  const written = await exchange.write(read.snapshot, fixture.format, await sourcePackageOf(path))
  expect(written.bytes.byteLength).toBeGreaterThan(0)
  return written.bytes
}

/**
 * Assert that a saved package still carries every media or embedding part its
 * `word/_rels/document.xml.rels` resolves to. The rels of the SAVED package are
 * read back, each expected relationship target (`media/*`, `embeddings/*`) must
 * be present, and the referenced part must decompress to non-zero bytes.
 * @param bytes - Saved DOCX package bytes.
 * @param targets - Relationship targets under `word/` that must survive.
 */
function assertSavedMediaParts(bytes: Uint8Array, targets: readonly string[]): void {
  const packageFile = open(bytes, { maxEntries: 10_000 })
  const names = new Set(packageFile.source.entries.map(entry => entry.name))
  const relsText = new TextDecoder().decode(packageFile.readPart('word/_rels/document.xml.rels'))
  const resolved = [...relsText.matchAll(/Target="(media\/[^"]+|embeddings\/[^"]+)"/gu)]
    .map(match => match[1] ?? '')
  for (const target of targets) {
    expect(resolved).toContain(target)
    const part = `word/${target}`
    expect(names).toContain(part)
    expect(packageFile.readPart(part).byteLength).toBeGreaterThan(0)
  }
}

describe('libreoffice-load-smoke', () => {
  beforeAll(async () => {
    ctx = new Context()
    await ctx.plugin(LocalOfficeExchange)
    workspace = await mkdtemp(join(tmpdir(), 'dsh-office-exchange-engine-'))
  })

  afterAll(async () => {
    await ctx.fiber.dispose()
    await rm(workspace, { recursive: true, force: true })
  })

  it('renders a saved DOCX as a PDF', { timeout: RENDER_TIMEOUT_MS }, async (context) => {
    const reason = await unavailableReason()
    if (reason !== undefined) {
      context.skip(`LibreOffice unavailable: ${reason}`)
      return
    }
    await renderSavedFixture('docx')
  })

  it('renders a saved XLSX as a PDF', { timeout: RENDER_TIMEOUT_MS }, async (context) => {
    const reason = await unavailableReason()
    if (reason !== undefined) {
      context.skip(`LibreOffice unavailable: ${reason}`)
      return
    }
    await renderSavedFixture('xlsx')
  })

  // Formula cases below are import/render smokes: they show the engine imports
  // the preserved math, not that the saved package opens without repair.

  it(
    'renders a saved inline-formula DOCX as a PDF (import/render smoke)',
    { timeout: RENDER_TIMEOUT_MS },
    async (context) => {
      const reason = await unavailableReason()
      if (reason !== undefined) {
        context.skip(`LibreOffice unavailable: ${reason}`)
        return
      }
      const bytes = await saveFixture(INLINE_FORMULA_FIXTURE)
      await renderSavedBytes(bytes, INLINE_FORMULA_FIXTURE.label, INLINE_FORMULA_FIXTURE.format)
    },
  )

  it(
    'renders a saved display-formula DOCX as a PDF (import/render smoke)',
    { timeout: RENDER_TIMEOUT_MS },
    async (context) => {
      const reason = await unavailableReason()
      if (reason !== undefined) {
        context.skip(`LibreOffice unavailable: ${reason}`)
        return
      }
      const bytes = await saveFixture(DISPLAY_FORMULA_FIXTURE)
      await renderSavedBytes(bytes, DISPLAY_FORMULA_FIXTURE.label, DISPLAY_FORMULA_FIXTURE.format)
    },
  )

  it(
    'renders a saved macro-enabled formula DOCM as a PDF (import/render smoke)',
    { timeout: RENDER_TIMEOUT_MS },
    async (context) => {
      const reason = await unavailableReason()
      if (reason !== undefined) {
        context.skip(`LibreOffice unavailable: ${reason}`)
        return
      }
      const bytes = await saveFixture(MACRO_FORMULA_FIXTURE)
      const savedNames = open(bytes, { maxEntries: 10_000 }).source.entries.map(entry => entry.name)
      expect(savedNames).toContain('word/document.xml')
      expect(savedNames).toContain('word/vbaProject.bin')
      try {
        await renderSavedBytes(bytes, MACRO_FORMULA_FIXTURE.label, MACRO_FORMULA_FIXTURE.format)
      } catch (error) {
        // The bundled kit admits only `.doc/.docx/.odt` Writer inputs and requires
        // the plain-docx main content type, so no macro-enabled package can import.
        if (
          error instanceof ConversionError &&
          (error.code === 'unsupported-format' || error.code === 'invalid-document')
        ) {
          context.skip(`The bundled engine cannot import macro-enabled Word packages: ${error.message}`)
          return
        }
        throw error
      }
    },
  )

  // Mixed content cases below are import/render smokes: they show the saved
  // package still holds the image/object media parts the fixture's document
  // relationships resolve and that the engine renders the package to a PDF.

  for (const fixture of MIXED_FIXTURES) {
    it(
      `renders a saved ${fixture.label} DOCX as a PDF (import/render smoke)`,
      { timeout: RENDER_TIMEOUT_MS },
      async (context) => {
        const reason = await unavailableReason()
        if (reason !== undefined) {
          context.skip(`LibreOffice unavailable: ${reason}`)
          return
        }
        const bytes = await saveFixture(fixture)
        assertSavedMediaParts(bytes, fixture.mediaTargets)
        await renderSavedBytes(bytes, fixture.label, fixture.format)
      },
    )
  }
})
