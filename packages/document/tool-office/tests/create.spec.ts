/**
 * `document_create`: real LocalFileSystem harness coverage of both formats, the
 * payload/extension rules, the refusal table, the creation byte cap, the
 * createIfAbsent race, and the FR-020 guarantee that a created file opens no
 * tab and records no document fact.
 *
 * The tool is called directly (`createDocument(call, input)`) because its
 * registry entry is registered by the tool-surface step; the `DocumentToolCall`
 * below is assembled from the harness's real services.
 */
import { mkdir, readFile, readdir, stat, writeFile } from 'node:fs/promises'
import { basename, dirname, join } from 'node:path'
import type { FsErrorCode } from '@forwork/fs'
import { FsError } from '@forwork/fs'
import { OfficeExchangeError } from '@forwork/office-exchange'
import type { OfficeDocumentSnapshot } from '@forwork/office-exchange'
import type { ToolRunContext } from '@forwork/tools'
import type { JsonValue } from '@forwork/util-values'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { createDocument } from '../src/create.ts'
import type { CreateDocumentInput, CreateDocumentOutput } from '../src/create.ts'
import type { OfficeToolFailure, OfficeToolResult } from '../src/errors.ts'
import type { DocumentToolCall, DocumentToolRuntime } from '../src/runtime.ts'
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

let h: ToolTestHarness
let controller: AbortController

beforeEach(async () => {
  h = await createHarness()
  controller = new AbortController()
})
afterEach(async () => {
  await disposeHarness(h)
})

/** Options one test may override on the assembled call. */
interface CallOptions {
  /** Deployment creation cap; omitted keeps the 25 MiB default. */
  readonly maxCreateBytes?: number
  /** The tool execution identity asserted on the write-intent record. */
  readonly actor?: ToolRunContext
}

/** Assemble the real Host seams behind a `DocumentToolCall`. */
function runtimeOf(): DocumentToolRuntime {
  return {
    documents: h.server,
    commands: {
      execute: async () => {
        throw new Error('document_create never dispatches commands')
      },
      currentVersion: () => 0,
      remember: () => {},
    },
    fs: h.fs,
    exchange: {
      read: async () => {
        throw new Error('document_create never reads saved files')
      },
      write: (snapshot, format, signal) => h.exchange.write(snapshot, format, undefined, signal),
    },
    sandboxPolicyOf: () => undefined,
    declareWrite: async (target, actor) => {
      await h.ctx.waterfall('fs/write-intent', target, actor, () => undefined)
    },
    turnOf: () => undefined,
  }
}

/** Build one resolved tool call for the current harness and signal. */
function callOf(options: CallOptions = {}): DocumentToolCall {
  return {
    runtime: runtimeOf(),
    config: { ...DEFAULT_CONFIG, ...options.maxCreateBytes === undefined ? {} : { maxCreateBytes: options.maxCreateBytes } },
    session: h.agent.session,
    scope: h.scope,
    signal: controller.signal,
    actor: options.actor ?? ({ signal: controller.signal } as ToolRunContext),
  }
}

/** Call the creation tool directly, bypassing the not-yet-registered tool entry. */
async function create(
  input: CreateDocumentInput,
  options: CallOptions = {},
): Promise<OfficeToolResult<CreateDocumentOutput>> {
  return await createDocument(callOf(options), input)
}

/** Forward a deliberately malformed input to the tool's runtime validation. */
function rawInput(input: unknown): CreateDocumentInput {
  return input as CreateDocumentInput
}

/** Narrow a result to a refusal. */
function refusalOf(result: OfficeToolResult<CreateDocumentOutput>): OfficeToolFailure {
  if (result.status !== 'error') throw new Error(`expected a refusal, got ${JSON.stringify(result)}`)
  return result
}

/** Narrow a result to the created-document payload. */
function createdOf(result: OfficeToolResult<CreateDocumentOutput>): CreateDocumentOutput {
  if (result.status !== 'ok') throw new Error(`expected a created document, got ${JSON.stringify(result)}`)
  return result
}

/** Narrow a JSON value to a plain object. */
function objectOf(value: JsonValue | undefined): Record<string, JsonValue> {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) throw new Error('expected a JSON object')
  return value
}

/** One workbook read snapshot's data object. */
function workbookOf(snapshot: OfficeDocumentSnapshot): Record<string, JsonValue> {
  if (snapshot.kind !== 'workbook') throw new Error('expected a workbook snapshot')
  return objectOf(snapshot.data)
}

/** One document read snapshot's data object. */
function documentOf(snapshot: OfficeDocumentSnapshot): Record<string, JsonValue> {
  if (snapshot.kind !== 'document') throw new Error('expected a document snapshot')
  return objectOf(snapshot.data)
}

/** The sheet ids of a workbook snapshot in display order. */
function sheetIdsOf(snapshot: OfficeDocumentSnapshot): string[] {
  const order = workbookOf(snapshot)['sheetOrder']
  if (!Array.isArray(order)) throw new Error('expected a sheet order')
  return order.map((id) => {
    if (typeof id !== 'string') throw new Error('expected a sheet id')
    return id
  })
}

/** One sheet record of a workbook snapshot. */
function sheetOf(snapshot: OfficeDocumentSnapshot, sheetId: string): Record<string, JsonValue> {
  return objectOf(objectOf(workbookOf(snapshot)['sheets'])[sheetId])
}

/** One cell entry `{v}` or `{f}` of a workbook snapshot. */
function cellOf(
  snapshot: OfficeDocumentSnapshot,
  sheetId: string,
  row: number,
  column: number,
): Record<string, JsonValue> | undefined {
  const cellData = objectOf(sheetOf(snapshot, sheetId)['cellData'])
  const rowValue = cellData[String(row)]
  if (rowValue === undefined) return undefined
  const cellValue = objectOf(rowValue)[String(column)]
  return cellValue === undefined ? undefined : objectOf(cellValue)
}

/** One document snapshot's body data stream. */
function streamOf(snapshot: OfficeDocumentSnapshot): string {
  const stream = objectOf(documentOf(snapshot)['body'])['dataStream']
  if (typeof stream !== 'string') throw new Error('expected a document data stream')
  return stream
}

/** Sorted entry names of the workspace root. */
async function listRoot(): Promise<string[]> {
  return (await readdir(h.root)).sort()
}

/** Whether a path exists. */
async function exists(path: string): Promise<boolean> {
  return await stat(path).then(() => true, () => false)
}

/** Assert the file begins with the OOXML ZIP magic. */
async function expectZipMagic(path: string): Promise<void> {
  const bytes = await readFile(path)
  expect(Array.from(bytes.subarray(0, 2))).toEqual([0x50, 0x4b])
}

describe('document_create xlsx', () => {
  it('creates a workbook with literal values and formulas, writes it once, and opens no tab', async () => {
    const actor = { signal: controller.signal } as ToolRunContext
    const result = await create({
      path: 'budget.xlsx',
      sheets: [
        {
          name: 'Budget',
          cells: [
            { cell: 'A1', value: 'Item' },
            { cell: 'B1', value: 3 },
            { cell: 'C1', value: true },
            { cell: 'D1', formula: '=B1*2' },
            { cell: 'E1', formula: 'SUM(B1,1)' },
          ],
        },
        { name: 'Notes', cells: [{ cell: 'A1', value: 'second' }] },
      ],
    }, { actor })

    const created = createdOf(result)
    expect(created).toMatchObject({ path: 'budget.xlsx', format: 'xlsx' })

    // FR-020: creation opens no tab and records no document fact. Assert before
    // the read-back below, which itself records a document/open fact.
    expect(h.events.filter(event => event.type.startsWith('document/'))).toEqual([])

    const absolute = join(h.root, 'budget.xlsx')
    expect(created.bytes).toBe((await stat(absolute)).size)
    await expectZipMagic(absolute)
    expect(await listRoot()).toEqual(['budget.xlsx'])

    expect(h.writeIntents).toHaveLength(1)
    const intent = h.writeIntents[0]
    expect(intent?.target.displayPath.endsWith('budget.xlsx')).toBe(true)
    expect(intent?.actor).toBe(actor)

    const read = await h.server.read(h.scope, absolute, controller.signal)
    expect(read.format).toBe('xlsx')
    const ids = sheetIdsOf(read.snapshot)
    expect(ids.map(id => sheetOf(read.snapshot, id)['name'])).toEqual(['Budget', 'Notes'])
    const first = ids[0] ?? ''
    expect(cellOf(read.snapshot, first, 0, 0)?.['v']).toBe('Item')
    expect(cellOf(read.snapshot, first, 0, 1)?.['v']).toBe(3)
    expect(cellOf(read.snapshot, first, 0, 2)?.['v']).toBe(true)
    expect(cellOf(read.snapshot, first, 0, 3)?.['f']).toBe('=B1*2')
    // The optional leading `=` is normalized by the writer, so both forms read back prefixed.
    expect(cellOf(read.snapshot, first, 0, 4)?.['f']).toBe('=SUM(B1,1)')
    const second = ids[1] ?? ''
    expect(cellOf(read.snapshot, second, 0, 0)?.['v']).toBe('second')
  })

  it('returns a /-separated workspace-relative path and creates missing parents', async () => {
    const created = createdOf(await create({
      path: 'reports/q3.xlsx',
      sheets: [{ name: 'Q3', cells: [{ cell: 'A1', value: 'ok' }] }],
    }))

    expect(created.path).toBe('reports/q3.xlsx')
    expect(created.format).toBe('xlsx')
    expect(await exists(join(h.root, 'reports', 'q3.xlsx'))).toBe(true)
    expect(await listRoot()).toEqual(['reports'])
    expect(h.writeIntents).toHaveLength(1)
    expect(h.writeIntents[0]?.target.displayPath.endsWith(join('reports', 'q3.xlsx'))).toBe(true)
  })
})

describe('document_create docx', () => {
  it('creates a document with ordered paragraphs and opens no tab', async () => {
    const result = await create({ path: 'notes.docx', paragraphs: ['First paragraph', 'Second paragraph'] })

    const created = createdOf(result)
    expect(created).toMatchObject({ path: 'notes.docx', format: 'docx' })

    expect(h.events.filter(event => event.type.startsWith('document/'))).toEqual([])

    const absolute = join(h.root, 'notes.docx')
    expect(created.bytes).toBe((await stat(absolute)).size)
    await expectZipMagic(absolute)
    expect(await listRoot()).toEqual(['notes.docx'])
    expect(h.writeIntents).toHaveLength(1)

    const read = await h.server.read(h.scope, absolute, controller.signal)
    expect(read.format).toBe('docx')
    expect(streamOf(read.snapshot)).toBe('First paragraph\rSecond paragraph\r\n')
  })

  it('creates a valid empty document from an empty paragraph list', async () => {
    const created = createdOf(await create({ path: 'empty.docx', paragraphs: [] }))

    expect(created).toMatchObject({ path: 'empty.docx', format: 'docx' })
    expect(await listRoot()).toEqual(['empty.docx'])
    const read = await h.server.read(h.scope, join(h.root, 'empty.docx'), controller.signal)
    expect(read.format).toBe('docx')
    // The writer emits one empty paragraph for the empty stream, so the reader
    // reports a paragraph terminator followed by the section terminator.
    expect(streamOf(read.snapshot)).toBe('\r\n')
  })
})

describe('document_create refusals', () => {
  it('refuses an empty path', async () => {
    const refusal = refusalOf(await create({ path: '   ', sheets: [{ name: 'S' }] }))

    expect(refusal.code).toBe('invalid-request')
    expect(refusal.message).toContain('non-empty destination path')
    expect(await listRoot()).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('refuses an existing destination and leaves its bytes unchanged', async () => {
    const absolute = join(h.root, 'budget.xlsx')
    const original = new TextEncoder().encode('original bytes')
    await writeFile(absolute, original)

    const refusal = refusalOf(await create({
      path: 'budget.xlsx',
      sheets: [{ name: 'Budget', cells: [{ cell: 'A1', value: 1 }] }],
    }))

    expect(refusal.code).toBe('destination-exists')
    expect(refusal.message).toContain('never overwrites')
    expect(Array.from(await readFile(absolute))).toEqual(Array.from(original))
    expect(h.writeIntents).toEqual([])
  })

  it('refuses a directory at the destination as destination-exists', async () => {
    await mkdir(join(h.root, 'occupied.xlsx'), { recursive: true })

    const refusal = refusalOf(await create({
      path: 'occupied.xlsx',
      sheets: [{ name: 'Budget' }],
    }))

    expect(refusal.code).toBe('destination-exists')
    expect(h.writeIntents).toEqual([])
  })

  it('refuses paths outside the workspace and writes nothing', async () => {
    const outside = join(dirname(h.root), `${basename(h.root)}-escape.xlsx`)

    let refusal = refusalOf(await create({ path: '../escape.xlsx', sheets: [{ name: 'S' }] }))
    expect(refusal.code).toBe('out-of-scope')
    refusal = refusalOf(await create({ path: outside, sheets: [{ name: 'S' }] }))
    expect(refusal.code).toBe('out-of-scope')

    expect(await exists(outside)).toBe(false)
    expect(await listRoot()).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it.each(['report.pptx', 'notes.docm', 'notes.txt', 'notes'])(
    'refuses the unsupported extension %s',
    async (path) => {
      const refusal = refusalOf(await create({ path, sheets: [{ name: 'S' }] }))

      expect(refusal.code).toBe('unsupported-format')
      expect(refusal.message).toContain('.xlsx')
      expect(refusal.message).toContain('.docx')
      expect(await listRoot()).toEqual([])
      expect(h.writeIntents).toEqual([])
    },
  )

  it('refuses a payload that disagrees with the extension', async () => {
    const cases: readonly { readonly input: CreateDocumentInput; readonly fragment: string }[] = [
      { input: { path: 'disagree.xlsx', paragraphs: ['x'] }, fragment: 'paragraphs payload' },
      { input: { path: 'disagree.docx', sheets: [{ name: 'S' }] }, fragment: 'sheets payload' },
      { input: { path: 'nopayload.xlsx' }, fragment: 'requires the sheets payload' },
      { input: { path: 'nopayload.docx' }, fragment: 'requires the paragraphs payload' },
      { input: { path: 'emptysheets.xlsx', sheets: [] }, fragment: 'at least one sheet' },
    ]

    for (const { input, fragment } of cases) {
      const refusal = refusalOf(await create(input))
      expect(refusal.code).toBe('invalid-request')
      expect(refusal.message).toContain(fragment)
    }
    expect(await listRoot()).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('surfaces every snapshot builder rule as invalid-request with the builder message', async () => {
    const cases: readonly { readonly input: CreateDocumentInput; readonly message: RegExp }[] = [
      {
        input: { path: 'dup.xlsx', sheets: [{ name: 'Data' }, { name: 'data' }] },
        message: /"data" is duplicated/i,
      },
      {
        input: { path: 'long.xlsx', sheets: [{ name: 'A'.repeat(32) }] },
        message: /exceeds 31 characters/i,
      },
      {
        input: { path: 'forbidden.xlsx', sheets: [{ name: 'Bad/Name' }] },
        message: /contains a character Excel forbids/i,
      },
      {
        input: { path: 'a0.xlsx', sheets: [{ name: 'S', cells: [{ cell: 'A0', value: 1 }] }] },
        message: /A0 is not a valid A1 coordinate/i,
      },
      {
        input: { path: '1a.xlsx', sheets: [{ name: 'S', cells: [{ cell: '1A', value: 1 }] }] },
        message: /1A is not a valid A1 coordinate/i,
      },
      {
        input: { path: 'xfe.xlsx', sheets: [{ name: 'S', cells: [{ cell: 'XFE1', value: 1 }] }] },
        message: /column XFE exceeds 16384/i,
      },
      {
        input: { path: 'row.xlsx', sheets: [{ name: 'S', cells: [{ cell: 'A1048577', value: 1 }] }] },
        message: /row 1048577 exceeds 1048576/i,
      },
      {
        input: {
          path: 'duplicate.xlsx',
          sheets: [{ name: 'S', cells: [{ cell: 'B2', value: 1 }, { cell: 'b2', value: 2 }] }],
        },
        message: /has duplicate cell b2/i,
      },
      {
        input: {
          path: 'both.xlsx',
          sheets: [{ name: 'S', cells: [{ cell: 'A1', value: 1, formula: '=1' }] }],
        },
        message: /exactly one of value or formula, not both/i,
      },
      {
        input: { path: 'neither.xlsx', sheets: [{ name: 'S', cells: [{ cell: 'A1' }] }] },
        message: /must supply exactly one of value or formula/i,
      },
      {
        input: { path: 'control.docx', paragraphs: ['bad\nline'] },
        message: /contains a forbidden control character/i,
      },
    ]

    for (const { input, message } of cases) {
      const refusal = refusalOf(await create(input))
      expect(refusal.code).toBe('invalid-request')
      expect(refusal.message).toMatch(message)
    }
    expect(await listRoot()).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('propagates an unexpected producer failure instead of misclassifying it', async () => {
    const sheets = [null]

    await expect(create(rawInput({ path: 'broken.xlsx', sheets }))).rejects.toThrow(TypeError)
    expect(await listRoot()).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('refuses generated bytes above the creation cap before writing anything', async () => {
    const refusal = refusalOf(await create({
      path: 'large.xlsx',
      sheets: [{ name: 'S', cells: [{ cell: 'A1', value: 'x' }] }],
    }, { maxCreateBytes: 10 }))

    expect(refusal.code).toBe('bound-exceeded')
    expect(refusal.message).toContain('10 byte')
    expect(refusal.message).toMatch(/is \d+ bytes/)
    expect(await listRoot()).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('maps a destination probe failure before the write to write-failed', async () => {
    vi.spyOn(h.fs, 'stat').mockRejectedValueOnce(new FsError('cannot probe the destination', 'FS_IO_ERROR'))

    const refusal = refusalOf(await create({
      path: 'probe.xlsx',
      sheets: [{ name: 'S', cells: [{ cell: 'A1', value: 1 }] }],
    }))

    expect(refusal.code).toBe('write-failed')
    expect(await listRoot()).toEqual([])
    expect(h.writeIntents).toEqual([])
  })

  it('maps a lost createIfAbsent race to destination-exists and writes nothing', async () => {
    const write = vi.spyOn(h.fs, 'writeBytes')
      .mockRejectedValueOnce(new FsError('the destination appeared while creating', 'FS_NOT_OBSERVED'))

    const refusal = refusalOf(await create({
      path: 'race.xlsx',
      sheets: [{ name: 'S', cells: [{ cell: 'A1', value: 1 }] }],
    }))

    expect(refusal.code).toBe('destination-exists')
    expect(write).toHaveBeenCalledOnce()
    expect(write.mock.calls[0]?.[2]).toEqual({ kind: 'createIfAbsent' })
    expect(await listRoot()).toEqual([])
  })

  it.each([
    ['FS_IO_ERROR', 'write-failed'],
    ['FS_STALE_VERSION', 'conflict'],
  ] as const)('maps the %s write failure to %s', async (fsCode: FsErrorCode, expected) => {
    vi.spyOn(h.fs, 'writeBytes').mockRejectedValueOnce(new FsError(`destination write failed: ${fsCode}`, fsCode))

    const refusal = refusalOf(await create({
      path: 'failure.xlsx',
      sheets: [{ name: 'S', cells: [{ cell: 'A1', value: 1 }] }],
    }))

    expect(refusal.code).toBe(expected)
    expect(await listRoot()).toEqual([])
  })

  it('maps a serialization writer failure to conversion-failed', async () => {
    const write = vi.spyOn(h.exchange, 'write')
      .mockRejectedValueOnce(new OfficeExchangeError('conversion-failed', 'writer exploded'))

    const refusal = refusalOf(await create({ path: 'writer.xlsx', sheets: [{ name: 'S' }] }))

    expect(refusal.code).toBe('conversion-failed')
    expect(refusal.message).toBe('writer exploded')
    expect(write).toHaveBeenCalledOnce()
    expect(await listRoot()).toEqual([])
    expect(h.writeIntents).toEqual([])
  })
})
