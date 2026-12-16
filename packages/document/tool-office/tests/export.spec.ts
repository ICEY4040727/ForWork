/**
 * `document_export_pdf`: real LocalFileSystem harness coverage of the default
 * and explicit destinations, the refusal table, the overwrite guards, render
 * failure mapping, and the guarantee that every refusal leaves both the
 * destination and the source untouched.
 *
 * The tool is called directly (`exportDocumentPdf(call, input)`) because its
 * registry entry is registered by the tool-surface step; the `DocumentToolCall`
 * below is assembled from the harness's real services.
 */
import { createHash } from 'node:crypto'
import { mkdir, readFile, stat, writeFile } from 'node:fs/promises'
import { dirname, join } from 'node:path'
import { FsError } from '@forwork/fs'
import type { OfficeToPdfErrorCode } from '@forwork/office-to-pdf'
import { RemoteError } from '@forwork/typert-protocol'
import type { ToolRunContext } from '@forwork/tools'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { exportDocumentPdf } from '../src/export.ts'
import type { ExportPdfInput, ExportPdfOutput } from '../src/export.ts'
import type { OfficeToolErrorCode, OfficeToolFailure, OfficeToolResult } from '../src/errors.ts'
import type { DocumentToolCall, DocumentToolRuntime, RenderPdfPort } from '../src/runtime.ts'
import { createHarness, disposeHarness } from './harness.ts'
import type { ToolTestHarness } from './harness.ts'

const DEFAULT_CONFIG = {
  summaryCells: 200,
  maxEditSteps: 2_000,
  maxCreateBytes: 26_214_400,
  maxReadCells: 200,
  maxReadParagraphs: 200,
  maxReadBytes: 26_214_400,
}

/** The byte sequence the fake renderer returns by default. */
const FAKE_PDF = new TextEncoder().encode('%PDF-1.4\n%%EOF\n')

let h: ToolTestHarness
let controller: AbortController

beforeEach(async () => {
  h = await createHarness()
  controller = new AbortController()
})
afterEach(async () => {
  await disposeHarness(h)
})

/** Assemble the real Host seams behind a `DocumentToolCall`. */
function runtimeOf(): DocumentToolRuntime {
  const renderer = h.ctx.get('officeToPdf')
  const renderPdf: RenderPdfPort | undefined = renderer === undefined
    ? undefined
    : (scope, path, priority, signal) => renderer.render(scope, path, priority, signal)
  return {
    documents: h.server,
    commands: {
      execute: async () => {
        throw new Error('document_export_pdf never dispatches commands')
      },
      currentVersion: () => 0,
      remember: () => {},
    },
    fs: h.fs,
    exchange: {
      read: async () => {
        throw new Error('document_export_pdf never reads saved files')
      },
      write: async () => {
        throw new Error('document_export_pdf never regenerates snapshots')
      },
    },
    ...renderPdf === undefined ? {} : { renderPdf },
    sandboxPolicyOf: () => undefined,
    declareWrite: async (target, actor) => {
      await h.ctx.waterfall('fs/write-intent', target, actor, () => undefined)
    },
    turnOf: () => undefined,
  }
}

/** Build one resolved tool call for the current harness and signal. */
function callOf(): DocumentToolCall {
  return {
    runtime: runtimeOf(),
    config: DEFAULT_CONFIG,
    session: h.agent.session,
    scope: h.scope,
    signal: controller.signal,
    actor: { signal: controller.signal } as ToolRunContext,
  }
}

/** Call the export tool directly, bypassing the not-yet-registered tool entry. */
async function exportPdf(input: ExportPdfInput): Promise<OfficeToolResult<ExportPdfOutput>> {
  return await exportDocumentPdf(callOf(), input)
}

/** Narrow a result to a refusal. */
function refusalOf(result: OfficeToolResult<ExportPdfOutput>): OfficeToolFailure {
  if (result.status !== 'error') throw new Error(`expected a refusal, got ${JSON.stringify(result)}`)
  return result
}

/** Narrow a result to the exported-document payload. */
function exportedOf(result: OfficeToolResult<ExportPdfOutput>): ExportPdfOutput {
  if (result.status !== 'ok') throw new Error(`expected an exported document, got ${JSON.stringify(result)}`)
  return result
}

/** SHA-256 of one file's bytes. */
async function hashOf(path: string): Promise<string> {
  return createHash('sha256').update(await readFile(path)).digest('hex')
}

/** Whether a path exists. */
async function exists(path: string): Promise<boolean> {
  return await stat(path).then(() => true, () => false)
}

describe('document_export_pdf success', () => {
  it('renders the source and writes the default destination beside it', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')
    const sourcePath = join(h.root, source)
    const before = await hashOf(sourcePath)
    const call = callOf()

    const result = await exportDocumentPdf(call, { source })

    expect(result).toEqual({
      status: 'ok',
      source: 'preserve-calc-chain.xlsx',
      path: 'preserve-calc-chain.pdf',
      bytes: FAKE_PDF.byteLength,
      missingFonts: [],
    })
    const exported = exportedOf(result)
    expect(exported.source).toBe('preserve-calc-chain.xlsx')
    expect(exported.path).toBe('preserve-calc-chain.pdf')

    const destination = join(h.root, 'preserve-calc-chain.pdf')
    expect(Array.from(await readFile(destination))).toEqual(Array.from(FAKE_PDF))

    expect(h.pdf.calls).toHaveLength(1)
    const render = h.pdf.calls[0]
    expect(render?.scope).toBe(h.scope)
    expect(render?.path).toBe(sourcePath)
    expect(render?.priority).toBe('foreground')
    expect(render?.signal).toBe(call.signal)

    expect(h.writeIntents).toHaveLength(1)
    expect(h.writeIntents[0]?.target.displayPath).toBe(destination)
    expect(h.writeIntents[0]?.actor).toBe(call.actor)
    expect(await hashOf(sourcePath)).toBe(before)
  })

  it('writes an explicit destination inside an existing directory', async () => {
    await mkdir(join(h.root, 'out'))
    const source = await h.copy('preserve-calc-chain.xlsx')

    const exported = exportedOf(await exportPdf({ source, destination: 'out/report.pdf' }))

    expect(exported.path).toBe('out/report.pdf')
    const destination = join(h.root, 'out', 'report.pdf')
    expect(Array.from(await readFile(destination))).toEqual(Array.from(FAKE_PDF))
    expect(h.pdf.calls).toHaveLength(1)
    expect(h.writeIntents).toHaveLength(1)
    expect(h.writeIntents[0]?.target.displayPath).toBe(destination)
  })

  it('accepts an uppercase .PDF destination extension', async () => {
    await mkdir(join(h.root, 'out'))
    const source = await h.copy('preserve-calc-chain.xlsx')

    const exported = exportedOf(await exportPdf({ source, destination: 'out/REPORT.PDF' }))

    expect(exported.path).toBe('out/REPORT.PDF')
    expect(await exists(join(h.root, 'out', 'REPORT.PDF'))).toBe(true)
    expect(h.pdf.calls).toHaveLength(1)
  })

  it('reports the converter bytes and missing fonts', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')
    const custom = new TextEncoder().encode('%PDF-1.4\ncustom body\n%%EOF\n')
    h.pdf.succeed({ data: custom, missingFonts: ['Calibri'] })

    const exported = exportedOf(await exportPdf({ source }))

    expect(exported.bytes).toBe(custom.byteLength)
    expect(exported.missingFonts).toEqual(['Calibri'])
    expect(Array.from(await readFile(join(h.root, 'preserve-calc-chain.pdf')))).toEqual(Array.from(custom))
  })
})

describe('document_export_pdf destination rules', () => {
  it('refuses an explicit destination that does not end in .pdf', async () => {
    await mkdir(join(h.root, 'out'))
    const source = await h.copy('preserve-calc-chain.xlsx')

    const refusal = refusalOf(await exportPdf({ source, destination: 'out/report.txt' }))

    expect(refusal.code).toBe('invalid-request')
    expect(refusal.message).toContain('must end in .pdf')
    expect(h.pdf.calls).toEqual([])
    expect(h.writeIntents).toEqual([])
    expect(await exists(join(h.root, 'out', 'report.txt'))).toBe(false)
  })

  it('refuses a blank destination', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')

    const refusal = refusalOf(await exportPdf({ source, destination: '   ' }))

    expect(refusal.code).toBe('invalid-request')
    expect(refusal.message).toContain('non-empty .pdf path')
    expect(h.pdf.calls).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('refuses a destination whose parent directory does not exist', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')

    const refusal = refusalOf(await exportPdf({ source, destination: 'missing/report.pdf' }))

    expect(refusal.code).toBe('invalid-request')
    expect(refusal.message).toContain('does not exist')
    expect(h.pdf.calls).toEqual([])
    expect(h.writeIntents).toEqual([])
    expect(await exists(join(h.root, 'missing'))).toBe(false)
  })

  it('refuses a destination whose parent is a regular file', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')
    await writeFile(join(h.root, 'occupied.txt'), 'x')

    const refusal = refusalOf(await exportPdf({ source, destination: 'occupied.txt/report.pdf' }))

    expect(refusal.code).toBe('invalid-request')
    expect(h.pdf.calls).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('maps a destination path that passes through a file to invalid-request', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')
    await h.copy('README.md')

    const refusal = refusalOf(await exportPdf({ source, destination: 'README.md/sub/report.pdf' }))

    expect(refusal.code).toBe('invalid-request')
    expect(h.pdf.calls).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('refuses a destination outside the workspace and writes nothing', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')
    const outside = join(dirname(h.root), 'escape.pdf')

    const refusal = refusalOf(await exportPdf({ source, destination: '../escape.pdf' }))

    expect(refusal.code).toBe('out-of-scope')
    expect(await exists(outside)).toBe(false)
    expect(h.pdf.calls).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('refuses an existing destination and leaves its bytes unchanged', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')
    const destination = join(h.root, 'preserve-calc-chain.pdf')
    const original = new TextEncoder().encode('%PDF-1.4\noriginal\n%%EOF\n')
    await writeFile(destination, original)

    const refusal = refusalOf(await exportPdf({ source }))

    expect(refusal.code).toBe('destination-exists')
    expect(refusal.message).toContain('overwrite: true')
    expect(Array.from(await readFile(destination))).toEqual(Array.from(original))
    expect(h.pdf.calls).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('refuses a destination that is a directory', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')
    await mkdir(join(h.root, 'out.pdf'))

    const refusal = refusalOf(await exportPdf({ source, destination: 'out.pdf' }))

    expect(refusal.code).toBe('invalid-request')
    expect(refusal.message).toContain('not a regular file')
    expect(h.pdf.calls).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('replaces an existing destination at the observed version when overwrite is true', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')
    const sourcePath = join(h.root, source)
    const before = await hashOf(sourcePath)
    const destination = join(h.root, 'report.pdf')
    await writeFile(destination, 'old pdf')
    const target = await h.fs.resolve(destination, { cwd: h.root, signal: controller.signal })
    const observed = await h.fs.stat(target, controller.signal)
    const custom = new TextEncoder().encode('%PDF-1.4\nreplacement\n%%EOF\n')
    h.pdf.succeed({ data: custom })
    const write = vi.spyOn(h.fs, 'writeBytes')

    const exported = exportedOf(await exportPdf({ source, destination: 'report.pdf', overwrite: true }))

    expect(exported.path).toBe('report.pdf')
    expect(exported.bytes).toBe(custom.byteLength)
    expect(Array.from(await readFile(destination))).toEqual(Array.from(custom))
    expect(write).toHaveBeenCalledOnce()
    expect(write.mock.calls[0]?.[2]).toEqual({ kind: 'replaceIfVersion', version: observed?.version })
    expect(h.writeIntents).toHaveLength(1)
    expect(await hashOf(sourcePath)).toBe(before)
  })

  it('creates an absent destination even when overwrite is true', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')
    const write = vi.spyOn(h.fs, 'writeBytes')

    const exported = exportedOf(await exportPdf({ source, overwrite: true }))

    expect(exported.path).toBe('preserve-calc-chain.pdf')
    expect(write).toHaveBeenCalledOnce()
    expect(write.mock.calls[0]?.[2]).toEqual({ kind: 'createIfAbsent' })
  })

  it('maps a lost replaceIfVersion guard to conflict and keeps the old destination', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')
    const destination = join(h.root, 'report.pdf')
    await writeFile(destination, 'old pdf')
    const write = vi.spyOn(h.fs, 'writeBytes')
      .mockRejectedValueOnce(new FsError('the destination changed before replacement', 'FS_STALE_VERSION'))

    const refusal = refusalOf(await exportPdf({ source, destination: 'report.pdf', overwrite: true }))

    expect(refusal.code).toBe('conflict')
    expect(write).toHaveBeenCalledOnce()
    expect(write.mock.calls[0]?.[2]).toMatchObject({ kind: 'replaceIfVersion' })
    expect(await readFile(destination, 'utf8')).toBe('old pdf')
    expect(h.writeIntents).toHaveLength(1)
  })

  it('maps an I/O failure during the destination write to write-failed', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')
    vi.spyOn(h.fs, 'writeBytes').mockRejectedValueOnce(new FsError('disk unavailable', 'FS_IO_ERROR'))

    const refusal = refusalOf(await exportPdf({ source }))

    expect(refusal.code).toBe('write-failed')
    expect(await exists(join(h.root, 'preserve-calc-chain.pdf'))).toBe(false)
  })

  it('maps a lost createIfAbsent race to destination-exists', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')
    const write = vi.spyOn(h.fs, 'writeBytes')
      .mockRejectedValueOnce(new FsError('the destination appeared while exporting', 'FS_NOT_OBSERVED'))

    const refusal = refusalOf(await exportPdf({ source }))

    expect(refusal.code).toBe('destination-exists')
    expect(write).toHaveBeenCalledOnce()
    expect(write.mock.calls[0]?.[2]).toEqual({ kind: 'createIfAbsent' })
  })
})

describe('document_export_pdf source rules', () => {
  it('refuses a blank source path', async () => {
    const refusal = refusalOf(await exportPdf({ source: '   ' }))

    expect(refusal.code).toBe('invalid-request')
    expect(refusal.message).toContain('non-empty source path')
    expect(h.pdf.calls).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('refuses a source outside the workspace', async () => {
    const refusal = refusalOf(await exportPdf({ source: '../outside.xlsx' }))

    expect(refusal.code).toBe('out-of-scope')
    expect(h.pdf.calls).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('refuses a source whose extension the converter does not accept', async () => {
    const source = await h.copy('README.md')

    const refusal = refusalOf(await exportPdf({ source }))

    expect(refusal.code).toBe('unsupported-format')
    expect(refusal.message).toContain('.docx')
    expect(refusal.message).toContain('.pptx')
    expect(h.pdf.calls).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('refuses a source that does not exist', async () => {
    const refusal = refusalOf(await exportPdf({ source: 'missing.xlsx' }))

    expect(refusal.code).toBe('document-missing')
    expect(refusal.message).toContain('missing.xlsx')
    expect(h.pdf.calls).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('refuses a source path that is a directory', async () => {
    await mkdir(join(h.root, 'folder.xlsx'))

    const refusal = refusalOf(await exportPdf({ source: 'folder.xlsx' }))

    expect(refusal.code).toBe('invalid-request')
    expect(refusal.message).toContain('not a regular file')
    expect(h.pdf.calls).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('maps a source path that passes through a file to invalid-request', async () => {
    const source = await h.copy('README.md')

    const refusal = refusalOf(await exportPdf({ source: `${source}/report.xlsx` }))

    expect(refusal.code).toBe('invalid-request')
    expect(h.pdf.calls).toEqual([])
    expect(h.writeIntents).toEqual([])
  })
})

describe('document_export_pdf render failures', () => {
  it('refuses when the deployment mounts no PDF renderer', async () => {
    await disposeHarness(h)
    h = await createHarness({ renderPdf: false })
    const source = await h.copy('preserve-calc-chain.xlsx')

    const refusal = refusalOf(await exportPdf({ source }))

    expect(refusal.code).toBe('unavailable')
    expect(refusal.message).toContain('office-to-pdf')
    expect(h.writeIntents).toEqual([])
    expect(await exists(join(h.root, 'preserve-calc-chain.pdf'))).toBe(false)
  })

  it.each([
    ['unavailable', 'unavailable'],
    ['unsupported-format', 'unsupported-format'],
    ['source-changed', 'source-changed'],
    ['input-too-large', 'bound-exceeded'],
    ['output-too-large', 'output-too-large'],
    ['invalid-document', 'conversion-failed'],
    ['invalid-output', 'conversion-failed'],
    ['timeout', 'timeout'],
  ] as const)('maps the %s render failure to %s and writes nothing', async (
    reason: OfficeToPdfErrorCode,
    expected: OfficeToolErrorCode,
  ) => {
    await mkdir(join(h.root, 'out'))
    const source = await h.copy('preserve-calc-chain.xlsx')
    const sourcePath = join(h.root, source)
    const before = await hashOf(sourcePath)
    h.pdf.fail(reason)

    const refusal = refusalOf(await exportPdf({ source, destination: `out/${reason}.pdf` }))

    expect(refusal.code).toBe(expected)
    expect(h.pdf.calls).toHaveLength(1)
    expect(h.writeIntents).toEqual([])
    expect(await exists(join(h.root, 'out', `${reason}.pdf`))).toBe(false)
    expect(await hashOf(sourcePath)).toBe(before)
  })

  it('maps a source that vanished before rendering to document-missing', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')
    const sourcePath = join(h.root, source)
    h.pdf.missing(sourcePath)

    const refusal = refusalOf(await exportPdf({ source }))

    expect(refusal.code).toBe('document-missing')
    expect(refusal.message).toContain(sourcePath)
    expect(h.writeIntents).toEqual([])
    expect(await exists(join(h.root, 'preserve-calc-chain.pdf'))).toBe(false)
  })

  it('rethrows cancellation instead of returning a refusal', async () => {
    const source = await h.copy('preserve-calc-chain.xlsx')
    const sourcePath = join(h.root, source)
    const before = await hashOf(sourcePath)
    h.pdf.cancel()

    const caught = await exportPdf({ source }).catch((cause: unknown) => cause)

    expect(caught).toBeInstanceOf(RemoteError)
    expect((caught as RemoteError).code).toBe('gateway/cancelled')
    expect(h.writeIntents).toEqual([])
    expect(await hashOf(sourcePath)).toBe(before)
  })
})
