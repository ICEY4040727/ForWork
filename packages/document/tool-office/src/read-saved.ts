/**
 * `document_read_saved`: read a saved `.xlsx`, `.xlsm`, `.docx`, or `.docm`
 * file by workspace path without opening it. The Exchange read seam returns the
 * native unit snapshot; this module shapes it into a bounded summary of sheet
 * names, cell entries, or paragraphs, reports the construct classes a later
 * edit could not preserve, and refuses missing, out-of-scope, unsupported,
 * malformed, and oversized inputs. The source is never written and no editor
 * tab or Session document fact is created.
 * @module @forwork/tool-office/read-saved
 */

import type { FsInfo } from '@forwork/fs'
import { formatOf } from '@forwork/office-exchange'
import type { EditableOfficeFormat, ExchangeReadResult, UnitSnapshot } from '@forwork/office-exchange'
import { defineTool } from '@forwork/tools'
import type { ToolDefinition, ToolRunContext } from '@forwork/tools'
import type { JsonValue } from '@forwork/util-values'
import { confineToolPath, workspaceRelativePath } from './documents.ts'
import { failure, mapFsFailure, mapReadFailure } from './errors.ts'
import type { OfficeToolResult } from './errors.ts'
import type { DocumentToolCall } from './runtime.ts'

/** Native workbook data carried by the Exchange read seam. */
type WorkbookData = Extract<UnitSnapshot, { readonly kind: 'workbook' }>['data']

/** Native document data carried by the Exchange read seam. */
type DocumentData = Extract<UnitSnapshot, { readonly kind: 'document' }>['data']

/** One saved-file read request as validated by the tool schema. */
export interface SavedDocumentReadRequest {
  /** Workspace-relative path ending in `.xlsx`, `.xlsm`, `.docx`, or `.docm`. */
  readonly path: string
  /** Optional cell cap for this call, no greater than the deployment cap. */
  readonly maxCells?: number
  /** Optional paragraph cap for this call, no greater than the deployment cap. */
  readonly maxParagraphs?: number
}

/** One non-empty cell in a bounded workbook preview. */
export interface SavedCellEntry {
  /** Sheet name the cell belongs to. */
  readonly sheet: string
  /** One-based row index. */
  readonly row: number
  /** One-based column index (`A` = 1). */
  readonly column: number
  /** Stored literal; omitted when the cell carries a formula. */
  readonly value?: string | number | boolean
  /** Formula text; reported whenever the cell carries one. */
  readonly formula?: string
}

/** Bounded workbook summary with true totals. */
export interface SavedWorkbookSummary {
  /** Sheet names in workbook order, including empty sheets. */
  readonly sheets: readonly string[]
  /** Cells carrying a value or formula across the complete workbook. */
  readonly totalCells: number
  /** Bounded cell entries in sheet, row, column order. */
  readonly cells: readonly SavedCellEntry[]
}

/** Bounded document summary with true totals. */
export interface SavedDocumentSummary {
  /** Paragraph text in document order; an empty document reports one empty paragraph. */
  readonly paragraphs: readonly string[]
  /** Paragraphs in the complete document. */
  readonly totalParagraphs: number
}

/** Accepted result of one saved-file read. */
export interface SavedDocumentContent {
  /** Workspace-relative path of the read file, with `/` separators. */
  readonly path: string
  /** Format selected by the path extension. */
  readonly format: EditableOfficeFormat
  /** Size the filesystem reported before the read; `0` when it reported none. */
  readonly bytes: number
  /** Workbook summary; present for `.xlsx`/`.xlsm` only. */
  readonly workbook?: SavedWorkbookSummary
  /** Document summary; present for `.docx`/`.docm` only. */
  readonly document?: SavedDocumentSummary
  /** Unique construct-kind names a later edit could not preserve, ascending. */
  readonly unsupported: readonly string[]
  /** Unique construct-kind names carried through unchanged, ascending. */
  readonly preserved: readonly string[]
  /** Whether the bounded list stopped short of its true total. */
  readonly truncated: boolean
}

/** One bounded workbook summary and its truncation marker. */
interface WorkbookShaping {
  /** Sheet names, true cell count, and the bounded entries. */
  readonly workbook: SavedWorkbookSummary
  /** Whether the cell list stopped short of {@link SavedWorkbookSummary.totalCells}. */
  readonly truncated: boolean
}

/** One bounded document summary and its truncation marker. */
interface DocumentShaping {
  /** Paragraph text and the true paragraph count. */
  readonly document: SavedDocumentSummary
  /** Whether the paragraph list stopped short of {@link SavedDocumentSummary.totalParagraphs}. */
  readonly truncated: boolean
}

/**
 * The size the filesystem reported, or `0` when it reported none.
 * @param info - filesystem metadata from the stat seam.
 * @returns the recorded byte size, or `0` when the metadata omitted it.
 */
export function reportedSize(info: FsInfo): number {
  return info.size ?? 0
}

/** Numeric keys of a native matrix in ascending order, paired with their values. */
function indexEntries<T>(record: Readonly<Record<number, T>>): Array<readonly [number, T]> {
  return Object.entries(record as Readonly<Record<string, T>>)
    .map(([key, value]) => [Number(key), value] as const)
    .sort(([left], [right]) => left - right)
}

/** Unique strings in ascending order. */
function sortedUnique(values: readonly string[]): string[] {
  return [...new Set(values)].sort()
}

/**
 * Shape one native workbook snapshot into a bounded summary.
 *
 * Every non-empty cell counts toward the true total; only the first
 * `maxCells` in sheet, row, column order are listed. A cell carrying both a
 * formula and a stored literal reports the formula alone.
 * @param data - workbook snapshot from the Exchange read.
 * @param maxCells - effective cell cap for this call.
 * @returns the bounded summary and whether it omitted cells.
 */
export function savedWorkbookSummary(data: WorkbookData, maxCells: number): WorkbookShaping {
  const sheets: string[] = []
  const cells: SavedCellEntry[] = []
  let totalCells = 0
  for (const sheetId of data.sheetOrder) {
    const sheet = data.sheets[sheetId]
    if (sheet === undefined) continue
    const name = sheet.name ?? sheetId
    sheets.push(name)
    const cellData = sheet.cellData
    if (cellData === undefined) continue
    for (const [row, rowCells] of indexEntries(cellData)) {
      for (const [column, cell] of indexEntries(rowCells)) {
        const formula = typeof cell.f === 'string' ? cell.f : undefined
        // `Nullable<CellValue>` also admits `void`; keep JSON scalars and `null`.
        const raw = cell.v
        const value = raw === null
          || typeof raw === 'string'
          || typeof raw === 'number'
          || typeof raw === 'boolean'
          ? raw
          : undefined
        const position = { sheet: name, row: row + 1, column: column + 1 }
        if (formula !== undefined) {
          totalCells += 1
          if (cells.length < maxCells) cells.push({ ...position, formula })
          continue
        }
        if (value === undefined) continue
        totalCells += 1
        if (cells.length < maxCells) cells.push(value === null ? position : { ...position, value })
      }
    }
  }
  return { workbook: { sheets, totalCells, cells }, truncated: cells.length < totalCells }
}

/** Derive paragraph text boundaries when the snapshot declares no paragraphs. */
function derivedParagraphs(stream: string): string[] {
  const paragraphs: string[] = []
  let start = 0
  for (let offset = 0; offset <= stream.length; offset += 1) {
    const character = stream[offset]
    if (offset < stream.length && character !== '\r' && character !== '\n') continue
    if (offset > start) paragraphs.push(stream.slice(start, offset))
    start = offset + 1
  }
  return paragraphs
}

/** Characters that delimit the content region before a paragraph break. */
const PARAGRAPH_BOUNDARIES = '\r\n\x0f\x1c'

/** Locate the first stream character of the paragraph ending at `startIndex`. */
function paragraphContentStart(stream: string, startIndex: number): number {
  let start = startIndex
  while (start > 0 && !PARAGRAPH_BOUNDARIES.includes(stream.charAt(start - 1))) start -= 1
  return start
}

/** Slice declared paragraphs at their break offsets, one entry per paragraph. */
function paragraphTexts(paragraphs: readonly { readonly startIndex: number }[], stream: string): string[] {
  return paragraphs.map(paragraph => stream
    .slice(paragraphContentStart(stream, paragraph.startIndex), paragraph.startIndex)
    .replace(/[\r\n]+$/u, ''))
}

/**
 * Shape one native document snapshot into a bounded paragraph summary.
 *
 * Declared paragraph break offsets delimit the text; a snapshot without them
 * falls back to splitting the data stream on CR/LF. Only the first
 * `maxParagraphs` are listed while the total stays true.
 * @param data - document snapshot from the Exchange read.
 * @param maxParagraphs - effective paragraph cap for this call.
 * @returns the bounded summary and whether it omitted paragraphs.
 */
export function savedDocumentSummary(data: DocumentData, maxParagraphs: number): DocumentShaping {
  const body = data.body
  if (body === undefined) return { document: { paragraphs: [], totalParagraphs: 0 }, truncated: false }
  const declared = body.paragraphs
  const texts = declared === undefined || declared.length === 0
    ? derivedParagraphs(body.dataStream)
    : paragraphTexts(declared, body.dataStream)
  const paragraphs = texts.slice(0, maxParagraphs)
  return {
    document: { paragraphs, totalParagraphs: texts.length },
    truncated: paragraphs.length < texts.length,
  }
}

/**
 * Read one saved Office file and summarize it without opening it.
 *
 * The extension selects the expected format before any filesystem work; the
 * path is confined to the Session workspace and its metadata is observed
 * before the Exchange parses the bytes. A path that names no file, a
 * non-regular file, an oversized source, an unsupported extension, and a
 * package whose content disagrees with its extension each have one stable
 * refusal code.
 * @param call - runtime, Session, signal, identity, and caps.
 * @param input - path and optional per-call caps.
 * @returns the detected format, byte size, bounded summary, construct classes,
 * and truncation marker, or a structured refusal.
 */
export async function readSavedDocument(
  call: DocumentToolCall,
  input: SavedDocumentReadRequest,
): Promise<OfficeToolResult<SavedDocumentContent>> {
  if (input.path.trim().length === 0) {
    return failure('invalid-request', 'document_read_saved requires a non-empty file path.')
  }
  if (input.maxCells !== undefined) {
    if (!Number.isSafeInteger(input.maxCells) || input.maxCells < 1) {
      return failure('invalid-request', `maxCells must be a positive integer; received ${String(input.maxCells)}.`)
    }
    if (input.maxCells > call.config.maxReadCells) {
      return failure(
        'invalid-request',
        `maxCells ${input.maxCells} exceeds the deployment cap of ${call.config.maxReadCells}.`,
      )
    }
  }
  if (input.maxParagraphs !== undefined) {
    if (!Number.isSafeInteger(input.maxParagraphs) || input.maxParagraphs < 1) {
      return failure(
        'invalid-request',
        `maxParagraphs must be a positive integer; received ${String(input.maxParagraphs)}.`,
      )
    }
    if (input.maxParagraphs > call.config.maxReadParagraphs) {
      return failure(
        'invalid-request',
        `maxParagraphs ${input.maxParagraphs} exceeds the deployment cap of ${call.config.maxReadParagraphs}.`,
      )
    }
  }
  const maxCells = input.maxCells ?? call.config.maxReadCells
  const maxParagraphs = input.maxParagraphs ?? call.config.maxReadParagraphs

  const format = formatOf(input.path)
  if (format !== 'xlsx' && format !== 'xlsm' && format !== 'docx' && format !== 'docm') {
    if (format === 'doc' || format === 'xls') {
      return failure(
        'unsupported-format',
        `"${input.path}" is a legacy .${format} file; document_convert can create an editable copy, which document_read_saved reads.`,
      )
    }
    return failure(
      'unsupported-format',
      `document_read_saved reads only .xlsx, .xlsm, .docx, and .docm files; "${input.path}" is not one of them.`,
    )
  }

  let absolute: string
  try {
    absolute = await confineToolPath(input.path, call.scope.workspaceRoot)
  } catch (cause) {
    return mapReadFailure(cause)
  }
  call.signal.throwIfAborted()

  let info: FsInfo | undefined
  try {
    const target = await call.runtime.fs.resolve(absolute, { cwd: call.scope.workspaceRoot, signal: call.signal })
    info = await call.runtime.fs.stat(target, call.signal)
  } catch (cause) {
    return mapFsFailure(cause)
  }
  if (info === undefined) {
    return failure('document-missing', `No file exists at "${input.path}"; document_read_saved reads saved files only.`)
  }
  if (info.type !== 'file') {
    return failure(
      'invalid-request',
      `"${input.path}" is a ${info.type}, not a regular file; document_read_saved reads saved files only.`,
    )
  }
  const bytes = reportedSize(info)
  if (bytes > call.config.maxReadBytes) {
    return failure(
      'bound-exceeded',
      `The file reports ${bytes} bytes, above the ${call.config.maxReadBytes} byte read limit.`,
    )
  }

  let result: ExchangeReadResult
  try {
    result = await call.runtime.exchange.read(absolute, call.signal)
  } catch (cause) {
    return mapReadFailure(cause)
  }
  const expectedKind = format === 'xlsx' || format === 'xlsm' ? 'workbook' : 'document'
  if (result.snapshot.kind !== expectedKind) {
    return failure(
      'malformed-document',
      `"${input.path}" has a .${format} extension, but its package holds a ${result.snapshot.kind}; the content does not match the extension.`,
    )
  }

  const path = workspaceRelativePath(call.scope.workspaceRoot, absolute)
  const unsupported = sortedUnique(result.unsupported.map(feature => feature.kind))
  const preserved = sortedUnique(result.preserved ?? [])
  if (result.snapshot.kind === 'workbook') {
    const shaped = savedWorkbookSummary(result.snapshot.data, maxCells)
    return {
      status: 'ok',
      path,
      format,
      bytes,
      workbook: shaped.workbook,
      unsupported,
      preserved,
      truncated: shaped.truncated,
    }
  }
  const shaped = savedDocumentSummary(result.snapshot.data, maxParagraphs)
  return {
    status: 'ok',
    path,
    format,
    bytes,
    document: shaped.document,
    unsupported,
    preserved,
    truncated: shaped.truncated,
  }
}

const DESCRIPTION =
  'Read a saved Office file in the workspace by path without opening it. Supports `.xlsx`/`.xlsm` workbooks and `.docx`/`.docm` documents. Returns the detected format, the source byte size, and a bounded summary: sheet names, the total non-empty cell count, and cells with their row, column, and literal value or formula; or paragraph text in document order with the total paragraph count. The summary stops at the cell or paragraph cap and sets `truncated` when it does, while totals stay accurate. The result also lists the construct classes an edit-and-save could not preserve (`unsupported`) and those carried through unchanged (`preserved`), so warn the user before editing. The file is never modified and no editor tab opens; use `document_read` only for a document that is already open.'

const OUTPUT = {
  schema: { type: 'json' } as const,
  render: (_args: unknown, value: JsonValue) => [{ type: 'text' as const, text: JSON.stringify(value) }],
}

/**
 * Build the `document_read_saved` definition.
 * @param execute - the tool body receiving validated arguments and the caller execution.
 * @returns a registry-ready tool definition.
 */
export function savedReadTool(
  execute: (input: SavedDocumentReadRequest, exec: ToolRunContext) => Promise<JsonValue>,
): ToolDefinition {
  return defineTool({
    name: 'document_read_saved',
    description: DESCRIPTION,
    parameters: {
      path: {
        type: 'string',
        required: true,
        description: 'Workspace-relative path ending in .xlsx, .xlsm, .docx, or .docm; the extension selects the expected format',
      },
      maxCells: {
        type: 'integer',
        description: 'Optional cell cap for this call, no greater than the deployment cap; defaults to the deployment cap',
      },
      maxParagraphs: {
        type: 'integer',
        description: 'Optional paragraph cap for this call, no greater than the deployment cap; defaults to the deployment cap',
      },
    },
    output: OUTPUT,
    async execute(args, exec) {
      return await execute({
        path: args.path,
        ...args.maxCells === undefined ? {} : { maxCells: args.maxCells },
        ...args.maxParagraphs === undefined ? {} : { maxParagraphs: args.maxParagraphs },
      }, exec)
    },
  })
}
