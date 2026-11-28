/**
 * Snapshot builders for document creation. These pure functions validate a
 * compact creation payload and turn it into the workbook/document snapshot the
 * Exchange writers serialize. They never touch a file or a service: the calling
 * tool owns path resolution, persistence, and the refusal mapping.
 *
 * Every validation failure throws {@link SnapshotBuildError} with a stable,
 * model-usable message that names the offending value and the rule it violated;
 * the tool maps that error to `invalid-request`.
 * @module @forwork/office-exchange/create
 */

import type { ICellData, IDocumentData, IWorkbookData, LocaleType } from '@univerjs/core'
import type { UnitSnapshot } from './snapshots.ts'

/** An A1 cell payload for one sheet. */
export interface CellPayload {
  /** A1 coordinate, case-insensitive, e.g. `B3`. */
  readonly cell: string
  /** Literal cell value. Exactly one of this or {@link formula}. */
  readonly value?: string | number | boolean
  /** Formula text; a leading `=` is optional. Exactly one of this or {@link value}. */
  readonly formula?: string
}

/** One named sheet with its cell payloads. */
export interface SheetPayload {
  /** Sheet name, 1–31 characters without `[ ] : * ? / \`. */
  readonly name: string
  /** Cell payloads; duplicate coordinates are rejected. */
  readonly cells?: CellPayload[]
}

/** The workbook creation payload. At least one sheet is required. */
export interface WorkbookPayload {
  /** Sheets in display order; ids minted deterministically. */
  readonly sheets: SheetPayload[]
}

/** The document creation payload. May be empty (a valid empty document). */
export interface DocumentPayload {
  /** Paragraph text in order; no `\r`, `\n`, or `\x1A` allowed. */
  readonly paragraphs: string[]
}

/**
 * A creation-payload validation failure. The tool maps this to
 * `invalid-request`; the message names the offending sheet name, cell
 * coordinate, or paragraph and the violated rule so a model can fix it.
 */
export class SnapshotBuildError extends Error {
  /** Discriminant used by the tool mapper. */
  override readonly name = 'SnapshotBuildError'
}

/** Univer runtime identity stamped into created snapshots. */
const CREATED_ID = 'office-exchange-created'
const CREATED_APP_VERSION = '1.4.0'
/** The locale recorded for documents this package reads and creates. */
const LOCALE_EN_US = 'enUS' as LocaleType
/** Excel grid limits the builder enforces instead of leaking raw ExcelJS errors. */
const MAX_COLUMN = 16_384
const MAX_ROW = 1_048_576
const NAME_MIN_LENGTH = 1
const NAME_MAX_LENGTH = 31
const FORBIDDEN_NAME_CHARACTERS = /[[\]*?/:\\]/
/** A1 coordinate: 1–3 letters then 1–7 digits, never a leading row zero. */
const COORDINATE = /^([A-Za-z]{1,3})([1-9][0-9]{0,6})$/u
/** A paragraph may not contain `\r`, `\n`, or the `\x1A` table marker. */
const FORBIDDEN_PARAGRAPH_CHARACTERS = /[\r\n\x1A]/u
/** Column letters run A..XFD (1..16384); each position is base-26. */
const LETTERS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'

/**
 * Build a workbook snapshot from a creation payload.
 *
 * Sheet ids are deterministic (`sheet-1`, `sheet-2`, …) in payload order, and
 * both the id and the name are stored so the writer's `name ?? id` never loses
 * a display name. Literal cells map to `{ v }` and formulas to `{ f }` at
 * `cellData[row - 1][columnIndex]`, zero-based.
 * @param payload - Validated workbook payload (at least one sheet).
 * @returns The corresponding workbook unit snapshot.
 * @throws {SnapshotBuildError} When the payload violates a creation rule.
 */
export function buildWorkbookSnapshot(payload: WorkbookPayload): UnitSnapshot {
  validateWorkbookPayload(payload)
  const sheetOrder: string[] = []
  const sheets: IWorkbookData['sheets'] = {}
  payload.sheets.forEach((sheetPayload, index) => {
    const id = `sheet-${index + 1}`
    sheetOrder.push(id)
    sheets[id] = {
      id,
      name: sheetPayload.name,
      cellData: cellsOf(sheetPayload),
    }
  })
  return {
    kind: 'workbook',
    data: {
      id: CREATED_ID,
      name: '',
      appVersion: CREATED_APP_VERSION,
      locale: LOCALE_EN_US,
      styles: {},
      sheetOrder,
      sheets,
    },
  }
}

/**
 * Build a document snapshot from a creation payload.
 *
 * `dataStream = paragraphs.map(p => p + '\r').join('') + '\n'`; an empty list
 * produces `'\n'`, a valid empty document. `\r` ends a paragraph and `\n` ends
 * the section.
 * @param payload - Validated document payload.
 * @returns The corresponding document unit snapshot.
 * @throws {SnapshotBuildError} When a paragraph carries a control character.
 */
export function buildDocumentSnapshot(payload: DocumentPayload): UnitSnapshot {
  validateParagraphs(payload.paragraphs)
  const dataStream = payload.paragraphs.map(paragraph => `${paragraph}\r`).join('') + '\n'
  return {
    kind: 'document',
    data: {
      id: CREATED_ID,
      documentStyle: {},
      body: { dataStream },
    } satisfies IDocumentData,
  }
}

/**
 * Validate the workbook payload against every creation rule.
 * @param payload - The payload to validate.
 * @throws {SnapshotBuildError} When any sheet or cell rule is violated.
 */
function validateWorkbookPayload(payload: WorkbookPayload): void {
  const sheets = payload.sheets
  if (Array.isArray(sheets) === false || sheets.length === 0) {
    throw new SnapshotBuildError('A workbook requires at least one sheet')
  }
  const seenNames = new Set<string>()
  for (const sheet of sheets) {
    if (typeof sheet.name !== 'string' || sheet.name.length < NAME_MIN_LENGTH) {
      throw new SnapshotBuildError('Sheet name must be at least 1 character long')
    }
    if (sheet.name.length > NAME_MAX_LENGTH) {
      throw new SnapshotBuildError(`Sheet name "${sheet.name}" exceeds ${NAME_MAX_LENGTH} characters`)
    }
    if (FORBIDDEN_NAME_CHARACTERS.test(sheet.name)) {
      throw new SnapshotBuildError(
        `Sheet name "${sheet.name}" contains a character Excel forbids ([ ] : * ? / \\)`,
      )
    }
    const foldedName = sheet.name.toLowerCase()
    if (seenNames.has(foldedName)) {
      throw new SnapshotBuildError(`Sheet name "${sheet.name}" is duplicated within the workbook`)
    }
    seenNames.add(foldedName)
  }
}

/**
 * Map a sheet's cell payloads into the Univer cell matrix, rejecting duplicates.
 * @param sheet - The sheet payload whose cells map to `{v}`/`{f}` entries.
 * @returns The zero-based cell matrix keyed by row then column index.
 * @throws {SnapshotBuildError} When a cell rule is violated.
 */
function cellsOf(sheet: SheetPayload): Record<number, Record<number, ICellData>> {
  const cellData: Record<number, Record<number, ICellData>> = {}
  const seen = new Set<string>()
  for (const cell of sheet.cells ?? []) {
    const coordinate = parseCoordinate(cell)
    const key = `${coordinate.row}:${coordinate.column}`
    if (seen.has(key)) {
      throw new SnapshotBuildError(`Sheet "${sheet.name}" has duplicate cell ${cell.cell}`)
    }
    seen.add(key)
    let row = cellData[coordinate.row]
    if (row === undefined) {
      row = {}
      cellData[coordinate.row] = row
    }
    row[coordinate.column] = cellFormula(cell)
  }
  return cellData
}

/**
 * Resolve the `{v}`/`{f}` cell payload for one A1 coordinate. Exactly one of
 * value and formula must be present.
 * @param cell - The cell payload carrying the coordinate and its content.
 * @returns Either `{ v }` for a literal or `{ f }` for a formula.
 * @throws {SnapshotBuildError} When the payload carries neither or both.
 */
function cellFormula(cell: CellPayload): ICellData {
  const hasValue = cell.value !== undefined
  const hasFormula = cell.formula !== undefined
  if (hasValue && hasFormula) {
    throw new SnapshotBuildError(`Cell ${cell.cell} must supply exactly one of value or formula, not both`)
  }
  if (!hasValue && !hasFormula) {
    throw new SnapshotBuildError(`Cell ${cell.cell} must supply exactly one of value or formula`)
  }
  if (hasFormula) return { f: cell.formula }
  return { v: cell.value }
}

/**
 * Parse and bound-check an A1 coordinate into zero-based indices. The regex
 * admits only 1–3 letters followed by a non-zero number, so `A0` and
 * `A10000000` never pass; the explicit bounds close the Excel grid limits.
 * @param cell - The payload whose `cell` coordinate is parsed.
 * @returns The zero-based row and column.
 * @throws {SnapshotBuildError} When the coordinate is malformed or out of range.
 */
function parseCoordinate(cell: CellPayload): { row: number; column: number } {
  const coordinate = cell.cell
  const match = typeof coordinate === 'string' ? COORDINATE.exec(coordinate) : undefined
  const letters = match?.[1]
  const rowDigits = match?.[2]
  if (letters === undefined || rowDigits === undefined) {
    throw new SnapshotBuildError(`Cell ${coordinate} is not a valid A1 coordinate`)
  }
  let column = 0
  for (const letter of letters) {
    column = column * 26 + (LETTERS.indexOf(letter.toUpperCase()) + 1)
  }
  const row = Number(rowDigits)
  if (column > MAX_COLUMN) {
    throw new SnapshotBuildError(`Cell ${coordinate} is outside the workbook: column ${letters} exceeds ${MAX_COLUMN}`)
  }
  if (row > MAX_ROW) {
    throw new SnapshotBuildError(`Cell ${coordinate} is outside the workbook: row ${row} exceeds ${MAX_ROW}`)
  }
  return { row: row - 1, column: column - 1 }
}

/**
 * Validate every paragraph against the stream-control characters.
 * @param paragraphs - The document payload's paragraph list.
 * @throws {SnapshotBuildError} When the list is absent or an entry carries a
 * forbidden control character (`\r`, `\n`, or `\x1A`).
 */
function validateParagraphs(paragraphs: readonly string[]): void {
  if (Array.isArray(paragraphs) === false) {
    throw new SnapshotBuildError('A document requires a paragraphs array')
  }
  paragraphs.forEach((paragraph, index) => {
    if (typeof paragraph !== 'string' || FORBIDDEN_PARAGRAPH_CHARACTERS.test(paragraph)) {
      const marker = typeof paragraph === 'string'
        ? paragraph.replace(FORBIDDEN_PARAGRAPH_CHARACTERS, ' ').trim()
        : ''
      throw new SnapshotBuildError(
        `Paragraph ${index + 1}${marker.length === 0 ? '' : ` "${marker}"`} contains a forbidden control character (\\r, \\n, or \\x1A)`,
      )
    }
  })
}
