/**
 * Creation snapshot builders: the validation matrix and build → write → read
 * round trips. `create.ts` carries the entity rules; the round trips prove the
 * snapshots serialize through the real local Exchange and come back with the
 * sheet/cell/paragraph content requested.
 */
import { mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { ICellData, IDocumentData, IWorkbookData } from '@univerjs/core'
import { Context } from '@forwork/cordis'
import { afterEach, beforeEach, expect, it } from 'vitest'
import LocalOfficeExchange from '../src/index.ts'
import {
  SnapshotBuildError,
  buildDocumentSnapshot,
  buildWorkbookSnapshot,
  type CellPayload,
  type DocumentPayload,
  type WorkbookPayload,
} from '../src/create.ts'

let ctx: Context

beforeEach(() => {
  ctx = new Context()
})

afterEach(async () => {
  await ctx.fiber.dispose()
})

function workbookOf(snapshot: ReturnType<typeof buildWorkbookSnapshot>): IWorkbookData {
  if (snapshot.kind !== 'workbook') throw new Error('expected a workbook snapshot')
  return snapshot.data
}

function documentOf(snapshot: ReturnType<typeof buildDocumentSnapshot>): IDocumentData {
  if (snapshot.kind !== 'document') throw new Error('expected a document snapshot')
  return snapshot.data
}

function cellEntry(workbook: IWorkbookData, sheetId: string, row: number, column: number): ICellData | undefined {
  return workbook.sheets[sheetId]?.cellData?.[row]?.[column]
}

/** Assert a builder call throws `SnapshotBuildError` with a message fragment. */
function expectInvalid(callback: () => unknown, message: string | RegExp): void {
  expect(callback).toThrow(SnapshotBuildError)
  expect(callback).toThrow(message)
}

/** Forward a deliberately malformed payload to a builder's runtime validation. */
function rawWorkbook(payload: unknown): WorkbookPayload {
  return payload as WorkbookPayload
}

/** Forward a deliberately malformed payload to a builder's runtime validation. */
function rawDocument(payload: unknown): DocumentPayload {
  return payload as DocumentPayload
}

const FORBIDDEN_NAME_CHARACTERS = ['[', ']', ':', '*', '?', '/', '\\'] as const

it('refuses a workbook without sheets', () => {
  expectInvalid(() => buildWorkbookSnapshot({ sheets: [] }), /at least one sheet/i)
  expectInvalid(
    () => buildWorkbookSnapshot(rawWorkbook({ sheets: undefined })),
    /at least one sheet/i,
  )
})

it('refuses duplicate sheet names case-insensitively', () => {
  expectInvalid(
    () => buildWorkbookSnapshot({ sheets: [{ name: 'Data' }, { name: 'data' }] }),
    /"data" is duplicated/i,
  )
  expectInvalid(
    () => buildWorkbookSnapshot({ sheets: [{ name: 'Data' }, { name: 'Data' }] }),
    /"Data" is duplicated/i,
  )
})

it('refuses an empty or non-string sheet name', () => {
  expectInvalid(() => buildWorkbookSnapshot({ sheets: [{ name: '' }] }), /at least 1 character/i)
  expectInvalid(
    () => buildWorkbookSnapshot(rawWorkbook({ sheets: [{ name: 7 }] })),
    /at least 1 character/i,
  )
})

it('refuses a sheet name longer than 31 characters', () => {
  expectInvalid(
    () => buildWorkbookSnapshot({ sheets: [{ name: 'A'.repeat(32) }] }),
    /exceeds 31 characters/i,
  )
})

it('refuses every sheet name character Excel forbids', () => {
  for (const character of FORBIDDEN_NAME_CHARACTERS) {
    expectInvalid(
      () => buildWorkbookSnapshot({ sheets: [{ name: `In${character}valid` }] }),
      /contains a character Excel forbids/i,
    )
  }
})

it('accepts a 31-character sheet name', () => {
  const snapshot = buildWorkbookSnapshot({ sheets: [{ name: 'A'.repeat(31) }] })
  expect(workbookOf(snapshot).sheets['sheet-1']?.name).toBe('A'.repeat(31))
})

it('builds a workbook snapshot with deterministic ids, order, and empty defaults', () => {
  const snapshot = buildWorkbookSnapshot({
    sheets: [
      { name: 'First', cells: [{ cell: 'a1', value: 'x' }] },
      { name: 'Second' },
    ],
  })
  const workbook = workbookOf(snapshot)
  expect(workbook.id).toBe('office-exchange-created')
  expect(workbook.name).toBe('')
  expect(workbook.appVersion).toBe('1.4.0')
  expect(workbook.locale).toBe('enUS')
  expect(workbook.styles).toEqual({})
  expect(workbook.sheetOrder).toEqual(['sheet-1', 'sheet-2'])
  expect(workbook.sheets['sheet-1']?.id).toBe('sheet-1')
  expect(workbook.sheets['sheet-1']?.name).toBe('First')
  expect(workbook.sheets['sheet-2']?.id).toBe('sheet-2')
  expect(workbook.sheets['sheet-2']?.name).toBe('Second')
  expect(cellEntry(workbook, 'sheet-1', 0, 0)?.v).toBe('x')
})

it('maps A1 cells to zero-based cell entries with literal values', () => {
  const cells: CellPayload[] = [
    { cell: 'A1', value: 'start' },
    { cell: 'B2', value: 42 },
    { cell: 'C3', value: true },
    { cell: 'D1048576', value: 'bottom' },
    { cell: 'XFD1', value: 'rightmost' },
  ]
  const workbook = workbookOf(buildWorkbookSnapshot({ sheets: [{ name: 'Grid', cells }] }))
  const grid = workbook.sheets['sheet-1']?.cellData ?? {}
  expect(cellEntry(workbook, 'sheet-1', 0, 0)?.v).toBe('start')
  expect(cellEntry(workbook, 'sheet-1', 1, 1)?.v).toBe(42)
  expect(cellEntry(workbook, 'sheet-1', 2, 2)?.v).toBe(true)
  expect(cellEntry(workbook, 'sheet-1', 1048575, 3)?.v).toBe('bottom')
  expect(cellEntry(workbook, 'sheet-1', 0, 16383)?.v).toBe('rightmost')
  expect(Object.keys(grid)).toHaveLength(4)
})

it('stores formulas as { f } and keeps a leading equals sign', () => {
  const workbook = workbookOf(buildWorkbookSnapshot({
    sheets: [{ name: 'Calc', cells: [
      { cell: 'A1', formula: '=SUM(B2,8)' },
      { cell: 'A2', formula: 'SUM(B2,8)' },
    ] }],
  }))
  expect(cellEntry(workbook, 'sheet-1', 0, 0)).toEqual({ f: '=SUM(B2,8)' })
  expect(cellEntry(workbook, 'sheet-1', 1, 0)).toEqual({ f: 'SUM(B2,8)' })
})

it('refuses a malformed A1 coordinate', () => {
  for (const coordinate of ['', 'A', 'A0', 'A1B', '1A', 'AA', 'ABC', 'A10000000']) {
    expectInvalid(
      () => buildWorkbookSnapshot({ sheets: [{ name: 'Sheet1', cells: [{ cell: coordinate, value: 1 }] }] }),
      `${coordinate} is not a valid A1 coordinate`,
    )
  }
})

it('refuses a non-string cell coordinate', () => {
  expectInvalid(
    () => buildWorkbookSnapshot(rawWorkbook({
      sheets: [{ name: 'Sheet1', cells: [{ cell: 7, value: 1 }] }],
    })),
    'Cell 7 is not a valid A1 coordinate',
  )
})

it('refuses a coordinate whose column exceeds 16384', () => {
  expectInvalid(
    () => buildWorkbookSnapshot({ sheets: [{ name: 'Sheet1', cells: [{ cell: 'XFE1', value: 1 }] }] }),
    /column XFE exceeds 16384/i,
  )
})

it('refuses a coordinate whose row exceeds 1048576', () => {
  expectInvalid(
    () => buildWorkbookSnapshot({ sheets: [{ name: 'Sheet1', cells: [{ cell: 'A1048577', value: 1 }] }] }),
    /row 1048577 exceeds 1048576/i,
  )
})

it('refuses duplicate coordinates within a sheet, case-insensitively', () => {
  expectInvalid(
    () => buildWorkbookSnapshot({
      sheets: [{
        name: 'Sheet1',
        cells: [{ cell: 'B2', value: 1 }, { cell: 'b2', value: 2 }],
      }],
    }),
    /sheet "Sheet1" has duplicate cell b2/i,
  )
})

it('refuses a cell carrying both a value and a formula', () => {
  expectInvalid(
    () => buildWorkbookSnapshot({
      sheets: [{ name: 'Sheet1', cells: [{ cell: 'A1', value: 1, formula: '=SUM(1,2)' }] }],
    }),
    /cell A1 must supply exactly one of value or formula, not both/i,
  )
})

it('refuses a cell carrying neither a value nor a formula', () => {
  expectInvalid(
    () => buildWorkbookSnapshot({
      sheets: [{ name: 'Sheet1', cells: [{ cell: 'A1' }] }],
    }),
    /cell A1 must supply exactly one of value or formula/i,
  )
})

it('builds a document snapshot with the expected stream mapping', () => {
  const snapshot = buildDocumentSnapshot({ paragraphs: ['Hello', 'world'] })
  const document = documentOf(snapshot)
  expect(document.id).toBe('office-exchange-created')
  expect(document.documentStyle).toEqual({})
  expect(document.body?.dataStream).toBe('Hello\rworld\r\n')
})

it('builds a valid empty document from an empty paragraph list', () => {
  const document = documentOf(buildDocumentSnapshot({ paragraphs: [] }))
  expect(document.body?.dataStream).toBe('\n')
})

it('refuses a paragraph containing a carriage return', () => {
  expectInvalid(
    () => buildDocumentSnapshot({ paragraphs: ['line one', 'bad\rline'] }),
    /paragraph 2 "bad line" contains a forbidden control character/i,
  )
})

it('refuses a paragraph containing a line feed', () => {
  expectInvalid(
    () => buildDocumentSnapshot({ paragraphs: ['bad\nline'] }),
    /paragraph 1 "bad line" contains a forbidden control character/i,
  )
})

it('refuses a paragraph containing the literal \\x1A control character', () => {
  const paragraphs = ['table\u001Amarker']
  expectInvalid(
    () => buildDocumentSnapshot({ paragraphs }),
    /paragraph 1 "table marker" contains a forbidden control character/i,
  )
})

it('refuses a non-string paragraph and a missing paragraphs array', () => {
  expectInvalid(
    () => buildDocumentSnapshot(rawDocument({ paragraphs: ['ok', 7] })),
    /paragraph 2 contains a forbidden control character/i,
  )
  expectInvalid(
    () => buildDocumentSnapshot(rawDocument({ paragraphs: undefined })),
    /requires a paragraphs array/i,
  )
})

it('round-trips a workbook through the local Exchange writer and reader', async () => {
  await ctx.plugin(LocalOfficeExchange)
  const exchange = ctx.officeExchange
  const snapshot = buildWorkbookSnapshot({
    sheets: [
      {
        name: 'Sheet1',
        cells: [
          { cell: 'A1', value: 'Item' },
          { cell: 'B2', value: 42 },
          { cell: 'B3', formula: '=SUM(B2,8)' },
          { cell: 'D5', value: true },
        ],
      },
      { name: 'Data', cells: [{ cell: 'C1', value: 'kept' }] },
    ],
  })
  const written = await exchange.write(snapshot, 'xlsx')
  expect(written.bytes.byteLength).toBeGreaterThan(0)
  expect(written.bytes[0]).toBe(0x50)
  expect(written.bytes[1]).toBe(0x4b)

  const directory = await mkdtemp(join(tmpdir(), 'dsh-office-exchange-create-'))
  try {
    const path = join(directory, 'created.xlsx')
    await writeFile(path, written.bytes)
    const result = await exchange.read(path)
    expect(result.format).toBe('xlsx')
    const workbook = result.snapshot.kind === 'workbook' ? result.snapshot.data : undefined
    if (workbook === undefined) throw new Error('expected a workbook snapshot')
    expect(workbook.sheetOrder).toEqual(['sheet-1', 'sheet-2'])
    expect(workbook.sheets['sheet-1']?.name).toBe('Sheet1')
    expect(workbook.sheets['sheet-2']?.name).toBe('Data')
    expect(cellEntry(workbook, 'sheet-1', 0, 0)?.v).toBe('Item')
    expect(cellEntry(workbook, 'sheet-1', 1, 1)?.v).toBe(42)
    expect(cellEntry(workbook, 'sheet-1', 2, 1)?.f).toBe('=SUM(B2,8)')
    expect(cellEntry(workbook, 'sheet-1', 4, 3)?.v).toBe(true)
    expect(cellEntry(workbook, 'sheet-2', 0, 2)?.v).toBe('kept')
  } finally {
    await rm(directory, { recursive: true, force: true })
  }
})

it('round-trips a document with ordered paragraphs through the local Exchange', async () => {
  await ctx.plugin(LocalOfficeExchange)
  const exchange = ctx.officeExchange
  const snapshot = buildDocumentSnapshot({ paragraphs: ['One', 'Two', 'Three'] })
  const written = await exchange.write(snapshot, 'docx')
  expect(written.bytes.byteLength).toBeGreaterThan(0)
  expect(written.bytes[0]).toBe(0x50)
  expect(written.bytes[1]).toBe(0x4b)

  const directory = await mkdtemp(join(tmpdir(), 'dsh-office-exchange-create-'))
  try {
    const path = join(directory, 'created.docx')
    await writeFile(path, written.bytes)
    const result = await exchange.read(path)
    expect(result.format).toBe('docx')
    const document = result.snapshot.kind === 'document' ? result.snapshot.data : undefined
    if (document === undefined) throw new Error('expected a document snapshot')
    expect(document.body?.dataStream).toBe('One\rTwo\rThree\r\n')
  } finally {
    await rm(directory, { recursive: true, force: true })
  }
})

it('round-trips an empty document as a valid empty document', async () => {
  await ctx.plugin(LocalOfficeExchange)
  const exchange = ctx.officeExchange
  const written = await exchange.write(buildDocumentSnapshot({ paragraphs: [] }), 'docx')
  expect(written.bytes[0]).toBe(0x50)
  expect(written.bytes[1]).toBe(0x4b)

  const directory = await mkdtemp(join(tmpdir(), 'dsh-office-exchange-create-'))
  try {
    const path = join(directory, 'empty.docx')
    await writeFile(path, written.bytes)
    const result = await exchange.read(path)
    expect(result.format).toBe('docx')
    const document = result.snapshot.kind === 'document' ? result.snapshot.data : undefined
    if (document === undefined) throw new Error('expected a document snapshot')
    expect(document.body?.dataStream).toBeDefined()
    expect(document.body?.dataStream?.length ?? 0).toBeLessThanOrEqual(2)
  } finally {
    await rm(directory, { recursive: true, force: true })
  }
})
