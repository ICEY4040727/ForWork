/**
 * `document_read_saved`: real LocalFileSystem and LocalOfficeExchange harness
 * coverage of the bounded workbook and document summaries, the refusal table,
 * the deployment and per-call caps, construct preservation, and the
 * non-opening guarantee that a read changes no bytes and records no document
 * fact.
 *
 * Most calls go through the registered tool entry; calls that the tool schema
 * cannot express (a non-integer per-call cap, an already-aborted signal) and
 * calls that need an assembled `DocumentToolCall` use `readSavedDocument`
 * directly with the harness's real services.
 */
import { createHash } from 'node:crypto'
import { mkdir, mkdtemp, readFile, rm, stat, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, dirname, join } from 'node:path'
import { FsError, FsVersion } from '@forwork/fs'
import type { FsInfo } from '@forwork/fs'
import {
  OfficeExchangeError,
  buildDocumentSnapshot,
  buildWorkbookSnapshot,
} from '@forwork/office-exchange'
import type {
  ExchangeReadResult,
  OfficeExchangeErrorCode,
  SheetPayload,
} from '@forwork/office-exchange'
import type { ToolDefinition, ToolRunContext } from '@forwork/tools'
import type { JsonValue } from '@forwork/util-values'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { OfficeToolFailure, OfficeToolResult } from '../src/errors.ts'
import { registerDocumentTools } from '../src/index.ts'
import {
  readSavedDocument,
  reportedSize,
  savedDocumentSummary,
  savedReadTool,
  savedWorkbookSummary,
} from '../src/read-saved.ts'
import type {
  SavedCellEntry,
  SavedDocumentContent,
  SavedDocumentSummary,
  SavedWorkbookSummary,
} from '../src/read-saved.ts'
import type { DocumentToolCall, DocumentToolConfig, DocumentToolRuntime } from '../src/runtime.ts'
import { createHarness, disposeHarness } from './harness.ts'
import type { ToolTestHarness } from './harness.ts'

const DEFAULT_CONFIG: DocumentToolConfig = {
  summaryCells: 200,
  maxEditSteps: 2_000,
  maxCreateBytes: 26_214_400,
  maxReadCells: 200,
  maxReadParagraphs: 200,
  maxReadBytes: 26_214_400,
}

/** Native workbook data accepted by the shaping helper. */
type WorkbookData = Parameters<typeof savedWorkbookSummary>[0]

/** Native document data accepted by the shaping helper. */
type DocumentData = Parameters<typeof savedDocumentSummary>[0]

let h: ToolTestHarness
let controller: AbortController

beforeEach(async () => {
  h = await createHarness()
  controller = new AbortController()
})
afterEach(async () => {
  await disposeHarness(h)
})

/** Whether a JSON value is a plain object. */
function isJsonObject(value: unknown): value is Record<string, JsonValue> {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
}

/** Narrow a JSON value to a plain object. */
function objectOf(value: JsonValue | undefined): Record<string, JsonValue> {
  if (!isJsonObject(value)) throw new Error('expected a JSON object')
  return value
}

/** Whether a JSON value is an array of strings. */
function isStringArray(value: unknown): value is string[] {
  return Array.isArray(value) && value.every((item: unknown) => typeof item === 'string')
}

/** Whether a JSON value is one saved workbook cell preview entry. */
function isCellEntry(value: unknown): value is SavedCellEntry {
  if (!isJsonObject(value)) return false
  const cell = value['value']
  const formula = value['formula']
  return typeof value['sheet'] === 'string'
    && typeof value['row'] === 'number'
    && typeof value['column'] === 'number'
    && (cell === undefined || typeof cell === 'string' || typeof cell === 'number' || typeof cell === 'boolean')
    && (formula === undefined || typeof formula === 'string')
}

/** Whether a JSON value is a bounded workbook summary. */
function isWorkbookSummary(value: unknown): value is SavedWorkbookSummary {
  if (!isJsonObject(value)) return false
  const cells = value['cells']
  return isStringArray(value['sheets'])
    && typeof value['totalCells'] === 'number'
    && Array.isArray(cells)
    && cells.every(isCellEntry)
}

/** Whether a JSON value is a bounded document summary. */
function isDocumentSummary(value: unknown): value is SavedDocumentSummary {
  if (!isJsonObject(value)) return false
  return isStringArray(value['paragraphs']) && typeof value['totalParagraphs'] === 'number'
}

/** Whether a JSON value is an accepted saved-document read result. */
function isSavedDocumentContent(value: unknown): value is SavedDocumentContent {
  if (!isJsonObject(value)) return false
  const format = value['format']
  const workbook = value['workbook']
  const document = value['document']
  return typeof value['path'] === 'string'
    && (format === 'xlsx' || format === 'xlsm' || format === 'docx' || format === 'docm')
    && typeof value['bytes'] === 'number'
    && isStringArray(value['unsupported'])
    && isStringArray(value['preserved'])
    && typeof value['truncated'] === 'boolean'
    && (workbook === undefined || isWorkbookSummary(workbook))
    && (document === undefined || isDocumentSummary(document))
}

/** Assemble the real Host seams behind a `DocumentToolCall`. */
function runtimeOf(): DocumentToolRuntime {
  return {
    documents: h.server,
    commands: {
      execute: async () => {
        throw new Error('document_read_saved never dispatches commands')
      },
      currentVersion: () => 0,
      remember: () => {},
    },
    fs: h.fs,
    exchange: {
      read: (path, signal) => h.exchange.read(path, signal),
      write: (snapshot, format, signal) => h.exchange.write(snapshot, format, undefined, signal),
    },
    sandboxPolicyOf: () => undefined,
    declareWrite: async () => {},
    turnOf: () => undefined,
  }
}

/** Build one resolved tool call for the current harness. */
function callOf(
  signal: AbortSignal = controller.signal,
  config: DocumentToolConfig = DEFAULT_CONFIG,
): DocumentToolCall {
  return {
    runtime: runtimeOf(),
    config,
    session: h.agent.session,
    scope: h.scope,
    signal,
    actor: { signal } as ToolRunContext,
  }
}

/** Execute one tool call that returns a structured value. */
async function call(
  name: string,
  arguments_: Record<string, unknown>,
  signal: AbortSignal = controller.signal,
): Promise<JsonValue> {
  const result = await h.execute(name, arguments_, signal)
  expect(result.isError, result.isError ? result.error.message : undefined).toBe(false)
  return result.value ?? null
}

/** Execute one saved-file read through the registered tool entry. */
async function readThroughTool(
  path: string,
  extra: { readonly maxCells?: number; readonly maxParagraphs?: number } = {},
): Promise<Record<string, JsonValue>> {
  return objectOf(await call('document_read_saved', {
    path,
    ...extra.maxCells === undefined ? {} : { maxCells: extra.maxCells },
    ...extra.maxParagraphs === undefined ? {} : { maxParagraphs: extra.maxParagraphs },
  }))
}

/** Execute one saved-file read and require the accepted result. */
async function accepted(
  path: string,
  extra: { readonly maxCells?: number; readonly maxParagraphs?: number } = {},
): Promise<SavedDocumentContent> {
  const value = await readThroughTool(path, extra)
  expect(value['status'], JSON.stringify(value)).toBe('ok')
  if (!isSavedDocumentContent(value)) {
    throw new Error(`expected an accepted saved-file read, got ${JSON.stringify(value)}`)
  }
  return value
}

/** Execute one saved-file read and require a structured refusal. */
async function refusalOf(
  path: string,
  extra: { readonly maxCells?: number; readonly maxParagraphs?: number } = {},
): Promise<Record<string, JsonValue>> {
  const value = await readThroughTool(path, extra)
  expect(value['status'], JSON.stringify(value)).toBe('error')
  return value
}

/** Narrow a direct result to a refusal. */
function errorOf(result: OfficeToolResult<SavedDocumentContent>): OfficeToolFailure {
  if (result.status !== 'error') throw new Error(`expected a refusal, got ${JSON.stringify(result)}`)
  return result
}

/** Require and return the workbook half of an accepted result. */
function workbookOf(content: SavedDocumentContent): SavedWorkbookSummary {
  if (content.workbook === undefined) throw new Error('expected a workbook summary')
  return content.workbook
}

/** Require and return the document half of an accepted result. */
function documentOf(content: SavedDocumentContent): SavedDocumentSummary {
  if (content.document === undefined) throw new Error('expected a document summary')
  return content.document
}

/** SHA-256 of one workspace file. */
async function hashOf(path: string): Promise<string> {
  return createHash('sha256').update(await readFile(join(h.root, path))).digest('hex')
}

/** Serialize one workbook payload with the production writer and persist it. */
async function writeWorkbook(path: string, sheets: readonly SheetPayload[]): Promise<string> {
  const written = await h.exchange.write(
    buildWorkbookSnapshot({ sheets: [...sheets] }),
    'xlsx',
    undefined,
    controller.signal,
  )
  await writeFile(join(h.root, path), written.bytes)
  return path
}

/** Serialize one document payload with the production writer and persist it. */
async function writeDocument(path: string, paragraphs: readonly string[]): Promise<string> {
  const written = await h.exchange.write(
    buildDocumentSnapshot({ paragraphs: [...paragraphs] }),
    'docx',
    undefined,
    controller.signal,
  )
  await writeFile(join(h.root, path), written.bytes)
  return path
}

/** A1 coordinate for a zero-based row and column below `AA`. */
function a1(row: number, column: number): string {
  return `${String.fromCharCode(65 + column)}${row + 1}`
}

/** One 25x20 sheet of distinct non-empty cells with a formula at B2. */
function gridSheet(name: string): SheetPayload {
  const cells = []
  for (let row = 0; row < 25; row += 1) {
    for (let column = 0; column < 20; column += 1) {
      if (row === 0 && column === 0) {
        cells.push({ cell: a1(row, column), value: 'Quarter' })
      } else if (row === 1 && column === 1) {
        cells.push({ cell: a1(row, column), formula: '=SUM(B3:B6)' })
      } else {
        cells.push({ cell: a1(row, column), value: row * 20 + column })
      }
    }
  }
  return { name, cells }
}

/** Write the two-sheet 1,000-cell workbook used by the truncation tests. */
async function writeLedger(): Promise<string> {
  return await writeWorkbook('ledger.xlsx', [gridSheet('Revenue'), gridSheet('Costs')])
}

/** Write the 50-paragraph document used by the truncation tests. */
async function writeMemo(): Promise<string> {
  return await writeDocument(
    'memo.docx',
    Array.from({ length: 50 }, (_, index) => `Paragraph ${index + 1}`),
  )
}

describe('document_read_saved workbook summaries', () => {
  it('summarizes a two-sheet workbook with true totals and a bounded cell list', async () => {
    const path = await writeLedger()

    const saved = await accepted(path)

    expect(saved).toMatchObject({ path, format: 'xlsx', truncated: true })
    expect(saved.bytes).toBe((await stat(join(h.root, path))).size)
    expect(saved).not.toHaveProperty('document')
    const workbook = workbookOf(saved)
    expect(workbook.sheets).toEqual(['Revenue', 'Costs'])
    expect(workbook.totalCells).toBe(1000)
    expect(workbook.cells).toHaveLength(200)
    expect(workbook.cells[0]).toEqual({ sheet: 'Revenue', row: 1, column: 1, value: 'Quarter' })
    expect(workbook.cells[1]).toEqual({ sheet: 'Revenue', row: 1, column: 2, value: 1 })
    expect(workbook.cells[21]).toEqual({ sheet: 'Revenue', row: 2, column: 2, formula: '=SUM(B3:B6)' })
    expect(workbook.cells[199]).toEqual({ sheet: 'Revenue', row: 10, column: 20, value: 199 })
  })

  it('returns every cell when the deployment raises the cell cap', async () => {
    await disposeHarness(h)
    h = await createHarness({ maxReadCells: 1000 })
    const path = await writeLedger()

    const saved = await accepted(path)

    const workbook = workbookOf(saved)
    expect(workbook.totalCells).toBe(1000)
    expect(workbook.cells).toHaveLength(1000)
    expect(saved.truncated).toBe(false)
    expect(workbook.cells[999]).toEqual({ sheet: 'Costs', row: 25, column: 20, value: 499 })
  })

  it('lists empty sheets and reports an empty workbook without truncation', async () => {
    const path = await writeWorkbook('sparse.xlsx', [
      { name: 'Data', cells: [{ cell: 'A1', value: 'x' }] },
      { name: 'Empty' },
    ])

    const saved = await accepted(path)

    const workbook = workbookOf(saved)
    expect(workbook.sheets).toEqual(['Data', 'Empty'])
    expect(workbook.totalCells).toBe(1)
    expect(workbook.cells).toEqual([{ sheet: 'Data', row: 1, column: 1, value: 'x' }])
    expect(saved.truncated).toBe(false)

    const blank = await writeWorkbook('blank.xlsx', [{ name: 'Only' }])
    const blankWorkbook = workbookOf(await accepted(blank))
    expect(blankWorkbook.sheets).toEqual(['Only'])
    expect(blankWorkbook.totalCells).toBe(0)
    expect(blankWorkbook.cells).toEqual([])
  })

  it('reports the formula rather than the stored result for formula cells', async () => {
    const path = await h.copy('preserve-calc-chain.xlsx')

    const workbook = workbookOf(await accepted(path))

    const formulaCells = workbook.cells.filter(cell => cell.formula !== undefined)
    expect(formulaCells.length).toBeGreaterThan(0)
    for (const cell of formulaCells) expect(cell).not.toHaveProperty('value')
  })

  it('selects the format from an uppercase extension', async () => {
    const path = await writeWorkbook('UPPER.XLSX', [{ name: 'Data', cells: [{ cell: 'A1', value: 'ok' }] }])

    const saved = await accepted(path)

    expect(saved).toMatchObject({ path: 'UPPER.XLSX', format: 'xlsx' })
    expect(workbookOf(saved).cells).toEqual([{ sheet: 'Data', row: 1, column: 1, value: 'ok' }])
  })
})

describe('document_read_saved document summaries', () => {
  it('summarizes a document in paragraph order with the true total', async () => {
    const path = await writeMemo()

    const saved = await accepted(path)

    expect(saved).toMatchObject({ path, format: 'docx', truncated: false })
    expect(saved).not.toHaveProperty('workbook')
    const summary = documentOf(saved)
    expect(summary.totalParagraphs).toBe(50)
    expect(summary.paragraphs).toHaveLength(50)
    expect(summary.paragraphs[0]).toBe('Paragraph 1')
    expect(summary.paragraphs[49]).toBe('Paragraph 50')
  })

  it('summarizes an empty document as one empty paragraph', async () => {
    const path = await writeDocument('empty.docx', [])

    const saved = await accepted(path)

    expect(documentOf(saved)).toEqual({ paragraphs: [''], totalParagraphs: 1 })
    expect(saved.truncated).toBe(false)
  })

  it('honours a per-call cap below the deployment cap and keeps true totals', async () => {
    const ledger = await writeLedger()
    const memo = await writeMemo()

    const boundedWorkbook = await accepted(ledger, { maxCells: 10 })
    expect(boundedWorkbook.truncated).toBe(true)
    const workbook = workbookOf(boundedWorkbook)
    expect(workbook.totalCells).toBe(1000)
    expect(workbook.cells).toHaveLength(10)
    expect(workbook.cells[9]).toEqual({ sheet: 'Revenue', row: 1, column: 10, value: 9 })

    const boundedDocument = await accepted(memo, { maxParagraphs: 7 })
    expect(boundedDocument.truncated).toBe(true)
    const summary = documentOf(boundedDocument)
    expect(summary.totalParagraphs).toBe(50)
    expect(summary.paragraphs).toHaveLength(7)
    expect(summary.paragraphs[6]).toBe('Paragraph 7')
  })

  it('applies lowered deployment caps and refuses a per-call cap above them', async () => {
    await disposeHarness(h)
    h = await createHarness({ maxReadCells: 2, maxReadParagraphs: 3 })
    const path = await writeWorkbook('small.xlsx', [{
      name: 'S',
      cells: [{ cell: 'A1', value: 1 }, { cell: 'B1', value: 2 }, { cell: 'A2', value: 3 }, { cell: 'B2', value: 4 }],
    }])
    const memo = await writeDocument('small.docx', ['a', 'b', 'c', 'd', 'e'])

    const boundedWorkbook = await accepted(path)
    expect(boundedWorkbook.truncated).toBe(true)
    const workbook = workbookOf(boundedWorkbook)
    expect(workbook.totalCells).toBe(4)
    expect(workbook.cells).toHaveLength(2)

    const boundedDocument = await accepted(memo)
    expect(boundedDocument.truncated).toBe(true)
    const summary = documentOf(boundedDocument)
    expect(summary.totalParagraphs).toBe(5)
    expect(summary.paragraphs).toEqual(['a', 'b', 'c'])

    const aboveCells = await refusalOf(path, { maxCells: 3 })
    expect(aboveCells).toMatchObject({
      status: 'error',
      code: 'invalid-request',
      message: 'maxCells 3 exceeds the deployment cap of 2.',
    })
    const aboveParagraphs = await refusalOf(memo, { maxParagraphs: 4 })
    expect(aboveParagraphs).toMatchObject({ status: 'error', code: 'invalid-request' })
    expect(aboveParagraphs['message']).toContain('maxParagraphs 4 exceeds the deployment cap of 3.')
  })

  it('reports a preserved macro in macro-enabled workbooks and documents', async () => {
    const workbookPath = await h.copy('macro.xlsm')
    const documentPath = await h.copy('macro.docm')

    const workbookSaved = await accepted(workbookPath)
    expect(workbookSaved).toMatchObject({ path: workbookPath, format: 'xlsm' })
    expect(workbookSaved.preserved).toContain('macro')
    expect(workbookOf(workbookSaved).sheets.length).toBeGreaterThan(0)

    const documentSaved = await accepted(documentPath)
    expect(documentSaved).toMatchObject({ path: documentPath, format: 'docm' })
    expect(documentSaved.preserved).toContain('macro')
    expect(typeof documentOf(documentSaved).totalParagraphs).toBe('number')
  })
})

describe('document_read_saved summary shaping', () => {
  it('keeps true totals, skips style-only cells, and fills sheet-name defaults', () => {
    const data: WorkbookData = {
      id: 'shaping',
      name: 'Shaping',
      appVersion: '1.4.0',
      locale: 'enUS' as WorkbookData['locale'],
      styles: {},
      sheetOrder: ['first', 'missing', 'second'],
      sheets: {
        first: {
          name: 'Named',
          cellData: {
            0: {
              0: { v: 'x' },
              1: { f: '=A1', v: 99 },
              2: { s: { ff: 'Arial' } },
              3: { v: null },
            },
            2: { 5: { v: false } },
          },
        },
        second: {},
      },
    }

    const shaped = savedWorkbookSummary(data, 10)

    expect(shaped.truncated).toBe(false)
    expect(shaped.workbook.sheets).toEqual(['Named', 'second'])
    expect(shaped.workbook.totalCells).toBe(4)
    expect(shaped.workbook.cells).toEqual([
      { sheet: 'Named', row: 1, column: 1, value: 'x' },
      { sheet: 'Named', row: 1, column: 2, formula: '=A1' },
      { sheet: 'Named', row: 1, column: 4 },
      { sheet: 'Named', row: 3, column: 6, value: false },
    ])

    const bounded = savedWorkbookSummary(data, 2)
    expect(bounded.truncated).toBe(true)
    expect(bounded.workbook.totalCells).toBe(4)
    expect(bounded.workbook.cells).toHaveLength(2)
  })

  it('shapes declared, derived, absent, and empty paragraph boundaries', () => {
    const absent = savedDocumentSummary({
      id: 'absent',
      documentStyle: {},
    } satisfies DocumentData, 10)
    expect(absent).toEqual({ document: { paragraphs: [], totalParagraphs: 0 }, truncated: false })

    const derived = savedDocumentSummary({
      id: 'derived',
      documentStyle: {},
      body: { dataStream: 'one\r\ntwo\n' },
    } satisfies DocumentData, 1)
    expect(derived.document).toEqual({ paragraphs: ['one'], totalParagraphs: 2 })
    expect(derived.truncated).toBe(true)

    const emptyDeclared = savedDocumentSummary({
      id: 'empty-declared',
      documentStyle: {},
      body: { dataStream: 'x\ry\n', paragraphs: [] },
    } satisfies DocumentData, 10)
    expect(emptyDeclared.document).toEqual({ paragraphs: ['x', 'y'], totalParagraphs: 2 })
    expect(emptyDeclared.truncated).toBe(false)

    const declared = savedDocumentSummary({
      id: 'declared',
      documentStyle: {},
      body: {
        dataStream: 'A\rB\r\n',
        paragraphs: [
          { startIndex: 1, paragraphId: 'p1' },
          { startIndex: 3, paragraphId: 'p2' },
        ],
      },
    } satisfies DocumentData, 10)
    expect(declared.document).toEqual({ paragraphs: ['A', 'B'], totalParagraphs: 2 })
  })

  it('reports the observed byte size and falls back to zero', () => {
    const observed: FsInfo = { version: FsVersion('v'), type: 'file', size: 42 }
    const sizeUnreported: FsInfo = { version: FsVersion('v'), type: 'file' }
    expect(reportedSize(observed)).toBe(42)
    expect(reportedSize(sizeUnreported)).toBe(0)
  })
})

describe('document_read_saved request rules', () => {
  it('refuses a blank path and malformed cap overrides', async () => {
    const blank = await readThroughTool('   ')
    expect(blank).toMatchObject({ status: 'error', code: 'invalid-request' })
    expect(blank['message']).toContain('non-empty file path')

    const path = await h.copy('roundtrip.xlsx')

    const zero = await refusalOf(path, { maxCells: 0 })
    expect(zero).toMatchObject({ status: 'error', code: 'invalid-request' })
    expect(zero['message']).toContain('maxCells must be a positive integer')

    const negative = await refusalOf(path, { maxParagraphs: -1 })
    expect(negative).toMatchObject({ status: 'error', code: 'invalid-request' })
    expect(negative['message']).toContain('maxParagraphs must be a positive integer')

    const above = await refusalOf(path, { maxCells: 201 })
    expect(above).toMatchObject({
      status: 'error',
      code: 'invalid-request',
      message: 'maxCells 201 exceeds the deployment cap of 200.',
    })

    const aboveParagraphs = await refusalOf(path, { maxParagraphs: 201 })
    expect(aboveParagraphs).toMatchObject({
      status: 'error',
      code: 'invalid-request',
      message: 'maxParagraphs 201 exceeds the deployment cap of 200.',
    })
  })

  it('refuses a non-integer cap before touching the filesystem', async () => {
    const cells = errorOf(await readSavedDocument(callOf(), { path: 'absent.xlsx', maxCells: 1.5 }))
    expect(cells.code).toBe('invalid-request')
    expect(cells.message).toContain('maxCells must be a positive integer; received 1.5.')

    const paragraphs = errorOf(await readSavedDocument(callOf(), {
      path: 'absent.xlsx',
      maxParagraphs: 2.5,
    }))
    expect(paragraphs.code).toBe('invalid-request')
    expect(paragraphs.message).toContain('maxParagraphs must be a positive integer; received 2.5.')
  })

  it('refuses a file above the deployment byte cap before parsing it', async () => {
    await disposeHarness(h)
    h = await createHarness({ maxReadBytes: 1 })
    await writeFile(join(h.root, 'garbage.xlsx'), 'not a zip archive')
    const read = vi.spyOn(h.exchange, 'read')

    const refusal = await refusalOf('garbage.xlsx')

    expect(refusal).toMatchObject({ status: 'error', code: 'bound-exceeded' })
    expect(refusal['message']).toContain('1 byte read limit')
    expect(read).not.toHaveBeenCalled()
  })
})

describe('document_read_saved refusals', () => {
  it('refuses a path that names no file', async () => {
    const refusal = await refusalOf('absent.xlsx')

    expect(refusal).toMatchObject({ status: 'error', code: 'document-missing' })
    expect(refusal['message']).toContain('absent.xlsx')
  })

  it('refuses relative and absolute paths outside the workspace', async () => {
    const outside = join(dirname(h.root), `${basename(h.root)}-escape.xlsx`)

    let refusal = await refusalOf('../escape.xlsx')
    expect(refusal).toMatchObject({ status: 'error', code: 'out-of-scope' })
    refusal = await refusalOf(outside)
    expect(refusal).toMatchObject({ status: 'error', code: 'out-of-scope' })
  })

  it('refuses a symlink inside the workspace that points outside', async (context) => {
    const outside = await mkdtemp(join(tmpdir(), 'tool-office-read-saved-'))
    try {
      await writeFile(join(outside, 'secret.xlsx'), 'x')
      try {
        await symlink(outside, join(h.root, 'escape'), process.platform === 'win32' ? 'junction' : 'dir')
      } catch (cause) {
        context.skip(`the filesystem refused to create a symlink: ${String(cause)}`)
        return
      }

      const refusal = await refusalOf('escape/secret.xlsx')

      expect(refusal).toMatchObject({ status: 'error', code: 'out-of-scope' })
    } finally {
      await rm(outside, { recursive: true, force: true })
    }
  })

  it('refuses legacy and PowerPoint extensions with actionable messages', async () => {
    const legacyXls = await h.copy('legacy.xls')

    const xls = await refusalOf(legacyXls)
    expect(xls).toMatchObject({ status: 'error', code: 'unsupported-format' })
    expect(xls['message']).toContain('legacy .xls file')
    expect(xls['message']).toContain('document_convert')

    const doc = await refusalOf('legacy.doc')
    expect(doc).toMatchObject({ status: 'error', code: 'unsupported-format' })
    expect(doc['message']).toContain('legacy .doc file')

    const deck = await refusalOf('deck.pptx')
    expect(deck).toMatchObject({ status: 'error', code: 'unsupported-format' })
    expect(deck['message']).toContain('reads only .xlsx, .xlsm, .docx, and .docm')
  })

  it('refuses unknown extensions and extensionless names', async () => {
    for (const path of ['notes.txt', 'README']) {
      const refusal = await refusalOf(path)
      expect(refusal).toMatchObject({ status: 'error', code: 'unsupported-format' })
      expect(refusal['message']).toContain('is not one of them')
    }
  })

  it('refuses a directory that carries a supported extension', async () => {
    await mkdir(join(h.root, 'folder.docx'))

    const refusal = await refusalOf('folder.docx')

    expect(refusal).toMatchObject({ status: 'error', code: 'invalid-request' })
    expect(refusal['message']).toContain('is a directory, not a regular file')
  })

  it('maps an unreadable package to malformed-document', async () => {
    await writeFile(join(h.root, 'garbage.xlsx'), new Uint8Array([1, 2, 3, 4]))

    const refusal = await refusalOf('garbage.xlsx')

    expect(refusal).toMatchObject({ status: 'error', code: 'malformed-document' })
  })

  it('maps a package whose content disagrees with its extension to malformed-document', async () => {
    await h.copy('roundtrip.docx')
    await writeFile(join(h.root, 'mismatch.xlsx'), await readFile(join(h.root, 'roundtrip.docx')))

    const refusal = await refusalOf('mismatch.xlsx')

    expect(refusal).toMatchObject({ status: 'error', code: 'malformed-document' })
  })

  it('refuses a package whose parsed kind disagrees with its extension', async () => {
    const path = await h.copy('roundtrip.docx')
    const conflicting: ExchangeReadResult = {
      format: 'docx',
      snapshot: buildWorkbookSnapshot({ sheets: [{ name: 'Sheet1' }] }),
      unsupported: [],
    }
    vi.spyOn(h.exchange, 'read').mockResolvedValueOnce(conflicting)

    const refusal = await refusalOf(path)

    expect(refusal).toMatchObject({ status: 'error', code: 'malformed-document' })
    expect(refusal['message']).toContain('holds a workbook')
  })

  it.each([
    ['conversion-failed', 'malformed-document'],
    ['too-large', 'bound-exceeded'],
    ['unsupported-format', 'unsupported-format'],
    ['unsupported-feature', 'unsupported-feature'],
    ['not-implemented', 'unavailable'],
    ['out-of-scope', 'out-of-scope'],
  ] as const)('maps the %s Exchange read failure to %s', async (
    exchangeCode: OfficeExchangeErrorCode,
    expected: string,
  ) => {
    const path = await h.copy('roundtrip.xlsx')
    const read = vi.spyOn(h.exchange, 'read')
    read.mockRejectedValueOnce(new OfficeExchangeError(exchangeCode, `read failed: ${exchangeCode}`))

    const refusal = await refusalOf(path)

    expect(refusal).toMatchObject({
      status: 'error',
      code: expected,
      message: `read failed: ${exchangeCode}`,
    })
  })

  it('maps a metadata failure and rethrows unclassified failures', async () => {
    const path = await h.copy('roundtrip.xlsx')
    vi.spyOn(h.fs, 'stat').mockRejectedValueOnce(new FsError('metadata probe failed', 'FS_IO_ERROR'))

    const refusal = await refusalOf(path)
    expect(refusal).toMatchObject({ status: 'error', code: 'write-failed', message: 'metadata probe failed' })

    vi.spyOn(h.fs, 'resolve').mockRejectedValueOnce(new Error('resolve exploded'))
    await expect(readSavedDocument(callOf(), { path })).rejects.toThrow('resolve exploded')
  })

  it('rethrows an unclassified Exchange read failure', async () => {
    const path = await h.copy('roundtrip.xlsx')
    vi.spyOn(h.exchange, 'read').mockRejectedValueOnce(new Error('exchange exploded'))

    await expect(readSavedDocument(callOf(), { path })).rejects.toThrow('exchange exploded')
  })

  it('rethrows the caller reason when the signal is already aborted', async () => {
    const path = await h.copy('roundtrip.xlsx')
    const aborted = new AbortController()
    const reason = new Error('caller cancelled')
    aborted.abort(reason)
    const read = vi.spyOn(h.exchange, 'read')

    await expect(readSavedDocument(callOf(aborted.signal), { path })).rejects.toBe(reason)
    expect(read).not.toHaveBeenCalled()
  })
})

describe('document_read_saved construct reporting', () => {
  it('sorts and deduplicates both construct lists', async () => {
    const path = await h.copy('roundtrip.xlsx')
    const original = h.exchange.read.bind(h.exchange)
    vi.spyOn(h.exchange, 'read').mockImplementationOnce(async (target, signal) => {
      const result = await original(target, signal)
      return {
        ...result,
        unsupported: [{ kind: 'macro' }, { kind: 'chart', detail: 'Chart 1' }, { kind: 'macro' }],
        preserved: ['theme', 'macro', 'theme'],
      }
    })

    const saved = await accepted(path)

    expect(saved.unsupported).toEqual(['chart', 'macro'])
    expect(saved.preserved).toEqual(['macro', 'theme'])
  })

  it('reports an absent preserved classification as an empty list', async () => {
    const path = await h.copy('roundtrip.xlsx')
    const original = h.exchange.read.bind(h.exchange)
    vi.spyOn(h.exchange, 'read').mockImplementationOnce(async (target, signal) => {
      const result = await original(target, signal)
      return { format: result.format, snapshot: result.snapshot, unsupported: result.unsupported }
    })

    const saved = await accepted(path)

    expect(saved.preserved).toEqual([])
  })
})

describe('document_read_saved non-opening read', () => {
  it('reads twice without opening, commanding, saving, converting, or writing', async () => {
    const path = await h.copy('roundtrip.xlsx')
    const before = await hashOf(path)
    const remoteRead = vi.spyOn(h.server, 'read')
    const dispatch = vi.spyOn(h.server, 'dispatchCommand')
    const save = vi.spyOn(h.server, 'save')
    const convertLegacy = vi.spyOn(h.server, 'convertLegacy')

    const first = await accepted(path)
    const second = await accepted(path)

    expect(second).toEqual(first)
    expect(first.bytes).toBe((await stat(join(h.root, path))).size)
    expect(await hashOf(path)).toBe(before)
    expect(remoteRead).not.toHaveBeenCalled()
    expect(dispatch).not.toHaveBeenCalled()
    expect(save).not.toHaveBeenCalled()
    expect(convertLegacy).not.toHaveBeenCalled()
    expect(h.events.filter(event => event.type.startsWith('document/'))).toEqual([])
    expect(h.writeIntents).toEqual([])
    expect(h.executions).toHaveLength(2)
    expect(h.executions.map(exec => exec.name)).toEqual(['document_read_saved', 'document_read_saved'])
  })
})

describe('document_read_saved tool surface', () => {
  it('builds the seventh definition with its schema, pass-through, and renderer', async () => {
    const received: unknown[] = []
    const definition = savedReadTool(async (input) => {
      received.push(input)
      return { status: 'ok' }
    })

    expect(definition.name).toBe('document_read_saved')
    expect(definition.description).toContain('Read a saved Office file')
    expect(definition.parameters).toMatchObject({
      type: 'object',
      required: ['path'],
      properties: {
        path: { type: 'string', description: expect.stringContaining('.xlsx, .xlsm, .docx, or .docm') as string },
        maxCells: { type: 'integer' },
        maxParagraphs: { type: 'integer' },
      },
    })
    expect(definition.output.schema).toEqual({})

    await definition.execute(
      { path: 'saved.xlsx', maxCells: 5, maxParagraphs: 6 },
      {} as ToolRunContext,
    )
    await definition.execute({ path: 'saved.docx' }, {} as ToolRunContext)
    expect(received).toEqual([
      { path: 'saved.xlsx', maxCells: 5, maxParagraphs: 6 },
      { path: 'saved.docx' },
    ])
    expect(definition.output.render({}, { status: 'ok' })).toEqual([
      { type: 'text', text: '{"status":"ok"}' },
    ])
  })

  it('registers seven tools and leaves the six existing definitions byte-identical', () => {
    const registered: ToolDefinition[] = []
    registerDocumentTools(
      { register: (definition) => { registered.push(definition) } },
      runtimeOf(),
      DEFAULT_CONFIG,
    )

    expect(registered.map(definition => definition.name)).toEqual([
      'document_read',
      'document_edit_cells',
      'document_edit_paragraph',
      'document_convert',
      'document_create',
      'document_export_pdf',
      'document_read_saved',
    ])
    const digest = createHash('sha256')
      .update(JSON.stringify(registered.slice(0, 6)))
      .digest('hex')
    expect(digest).toBe('cc45bfe47a711187ed3956ab2eb64655481dc2480c71d67c13f2c4e5db4dec99')
  })
})
