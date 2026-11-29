/**
 * Office document tools: `document_read`, `document_edit_cells`,
 * `document_edit_paragraph`, `document_convert`, `document_create`,
 * `document_export_pdf`, and `document_read_saved`.
 *
 * The tools are Host-owned. An edit validates the Session, the workspace root,
 * and the caller's version, then dispatches one correlated command to the live
 * editor; the editor applies the operation and the Host performs the single
 * version-guarded save. Without a live editor the call refuses instead of
 * editing a detached copy. Creation regenerates bytes from a compact payload
 * and writes them through the Host filesystem seam without ever opening a tab.
 * A saved read shapes the Exchange snapshot of a file on disk without opening
 * it. Export renders a saved file to PDF beside its source or at a requested
 * destination and writes only the converter's bytes.
 * @module @forwork/tool-office
 */

import type {} from '@forwork/agent'
import type { Context } from '@forwork/cordis'
import type {} from '@forwork/fs'
import z from '@forwork/schemastery'
import type { DocumentCommandRequest, OfficeCommandOutcome, SheetPayload } from '@forwork/office-exchange'
import type {} from '@forwork/office-to-pdf'
import type {} from '@forwork/sandbox-policy'
import { defineTool } from '@forwork/tools'
import type { ToolDefinition, ToolRunContext } from '@forwork/tools'
import type { JsonValue } from '@forwork/util-values'
import { convertDocument } from './convert.ts'
import type { ConvertOutput } from './convert.ts'
import { createDocument } from './create.ts'
import type { CreateDocumentOutput } from './create.ts'
import { editCells } from './edit-cells.ts'
import type { SheetEditInput } from './edit-cells.ts'
import { editParagraphs } from './edit-paragraph.ts'
import type { ParagraphEditInput } from './edit-paragraph.ts'
import type { EditOutput } from './edit.ts'
import { exportDocumentPdf } from './export.ts'
import type { ExportPdfOutput } from './export.ts'
import { failure } from './errors.ts'
import type { OfficeToolResult } from './errors.ts'
import { readDocument } from './read.ts'
import type { DocumentReadOutput } from './read.ts'
import { readSavedDocument, savedReadTool } from './read-saved.ts'
import type { SavedDocumentContent } from './read-saved.ts'
import type { DocumentToolCall, DocumentToolConfig, DocumentToolRuntime, RenderPdfPort } from './runtime.ts'

/** Cordis plugin name used by loader diagnostics. */
export const name = 'tool-office'

/** Services required by the Office document tools. */
export const inject = ['agents', 'tools', 'officeDocument', 'fs']

/** Deployment caps for the Office document tools. */
export interface Config {
  /** Largest cell preview a structure read lists; omitted uses 200. */
  summaryCells?: number
  /** Largest single edit operation; omitted uses 2000. */
  maxEditSteps?: number
  /** Largest regenerated file a creation call may write; omitted uses 25 MiB. */
  maxCreateBytes?: number
  /** Largest cell list a saved-file read returns; omitted uses 200. */
  maxReadCells?: number
  /** Largest paragraph list a saved-file read returns; omitted uses 200. */
  maxReadParagraphs?: number
  /** Largest saved file a read may parse, in bytes; omitted uses 25 MiB. */
  maxReadBytes?: number
}

/** Validated caps applied to every tool call. */
export const Config: z<Config> = z.object({
  summaryCells: z.natural().min(1).default(200),
  maxEditSteps: z.natural().min(1).default(2_000),
  maxCreateBytes: z.natural().min(1).default(26_214_400),
  maxReadCells: z.natural().min(1).default(200),
  maxReadParagraphs: z.natural().min(1).default(200),
  maxReadBytes: z.natural().min(1).default(26_214_400),
})

/** Accepted output of any document tool. */
export type DocumentToolOutput =
  | DocumentReadOutput
  | EditOutput<SheetEditInput>
  | EditOutput<ParagraphEditInput>
  | ConvertOutput
  | CreateDocumentOutput
  | ExportPdfOutput
  | SavedDocumentContent

/** One invocation after the tool schema validated its arguments. */
export type DocumentToolInvocation =
  | { readonly name: 'document_read'; readonly documentId: string }
  | {
    readonly name: 'document_edit_cells'
    readonly documentId: string
    readonly fromVersion: number
    readonly operations: readonly SheetEditInput[]
  }
  | {
    readonly name: 'document_edit_paragraph'
    readonly documentId: string
    readonly fromVersion: number
    readonly operations: readonly ParagraphEditInput[]
  }
  | { readonly name: 'document_convert'; readonly path: string }
  | {
    readonly name: 'document_create'
    readonly path: string
    readonly sheets?: readonly SheetPayload[]
    readonly paragraphs?: readonly string[]
  }
  | {
    readonly name: 'document_export_pdf'
    readonly source: string
    readonly destination?: string
    readonly overwrite?: boolean
  }
  | {
    readonly name: 'document_read_saved'
    readonly path: string
    readonly maxCells?: number
    readonly maxParagraphs?: number
  }

/**
 * The execution identity a document tool needs: the calling agent, its
 * cancellation, and the execution object the write-intent waterfall fires as
 * the actor.
 */
export type DocumentToolExecutionContext = ToolRunContext

/** The document id convention shared with the editor's draft identity. */
const DOCUMENT_ID_HELP = 'Session-scoped document id in the form "<sessionId>:<path>", as returned by document_read.'

const CELL_OPERATION_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  properties: {
    sheetId: { type: 'string', required: true, description: 'Sheet id from document_read.' },
    row: { type: 'integer', required: true, description: 'Zero-based row index.' },
    column: { type: 'integer', required: true, description: 'Zero-based column index.' },
    value: { type: 'json', description: 'New JSON cell value; omit when setting a formula.' },
    formula: { type: 'string', description: 'New formula text; omit when setting a value.' },
  },
} as const

const ROW_OPERATION_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  properties: {
    kind: { type: 'string', required: true, const: 'row', description: 'Step kind.' },
    sheetId: { type: 'string', required: true, description: 'Sheet id from document_read.' },
    row: { type: 'integer', required: true, description: 'Zero-based index of the first affected row.' },
    count: { type: 'integer', required: true, description: 'Positive number of rows to insert or delete.' },
    action: {
      type: 'string',
      required: true,
      enum: ['insert', 'delete'],
      description: 'Insert before row, or delete rows starting at row.',
    },
  },
} as const

const COLUMN_OPERATION_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  properties: {
    kind: { type: 'string', required: true, const: 'column', description: 'Step kind.' },
    sheetId: { type: 'string', required: true, description: 'Sheet id from document_read.' },
    column: { type: 'integer', required: true, description: 'Zero-based index of the first affected column.' },
    count: { type: 'integer', required: true, description: 'Positive number of columns to insert or delete.' },
    action: {
      type: 'string',
      required: true,
      enum: ['insert', 'delete'],
      description: 'Insert before column, or delete columns starting at column.',
    },
  },
} as const

const STYLE_OPERATION_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  properties: {
    kind: { type: 'string', required: true, const: 'style', description: 'Step kind.' },
    sheetId: { type: 'string', required: true, description: 'Sheet id from document_read.' },
    startRow: { type: 'integer', required: true, description: 'Zero-based first row of the range, inclusive.' },
    startColumn: { type: 'integer', required: true, description: 'Zero-based first column of the range, inclusive.' },
    endRow: { type: 'integer', required: true, description: 'Zero-based last row of the range, inclusive.' },
    endColumn: { type: 'integer', required: true, description: 'Zero-based last column of the range, inclusive.' },
    style: {
      type: 'json',
      required: true,
      description: 'JSON style object applied to every cell in the range; null clears the style.',
    },
  },
} as const

const OPERATION_SCHEMA = {
  oneOf: [CELL_OPERATION_SCHEMA, ROW_OPERATION_SCHEMA, COLUMN_OPERATION_SCHEMA, STYLE_OPERATION_SCHEMA],
} as const

const PARAGRAPH_OPERATION_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  properties: {
    index: { type: 'integer', required: true, description: 'Zero-based paragraph index from document_read.' },
    text: { type: 'string', required: true, description: 'Paragraph text after the edit.' },
  },
} as const

const CREATE_CELL_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  properties: {
    cell: { type: 'string', required: true, description: 'A1 coordinate, e.g. B2.' },
    value: {
      oneOf: [{ type: 'string' }, { type: 'number' }, { type: 'boolean' }],
      description: 'Literal cell value; omit when setting a formula.',
    },
    formula: { type: 'string', description: 'Formula text; a leading = is optional.' },
  },
} as const

const CREATE_SHEET_SCHEMA = {
  type: 'object',
  additionalProperties: false,
  properties: {
    name: {
      type: 'string',
      required: true,
      description: 'Sheet name, 1-31 characters and unique within the workbook.',
    },
    cells: {
      type: 'array',
      description: 'Cells to write; omitted creates an empty sheet.',
      items: CREATE_CELL_SCHEMA,
    },
  },
} as const

const DOCUMENT_ID_PARAMETER = {
  type: 'string',
  required: true,
  description: DOCUMENT_ID_HELP,
} as const

const FROM_VERSION_PARAMETER = {
  type: 'integer',
  required: true,
  description: 'Document content version returned by document_read or the previous edit.',
} as const

const OUTPUT = {
  schema: { type: 'json' } as const,
  render: (_args: unknown, value: JsonValue) => [{ type: 'text' as const, text: JSON.stringify(value) }],
}

/**
 * Execute one document tool invocation for a calling Session.
 * @param invocation - validated tool name and arguments.
 * @param runtime - Host services consumed by the operation.
 * @param config - deployment caps.
 * @param exec - caller identity and cancellation.
 * @returns the structured result or refusal.
 * @throws when no calling agent exists or the Session has no workspace root.
 */
export async function executeDocumentTool(
  invocation: DocumentToolInvocation,
  runtime: DocumentToolRuntime,
  config: DocumentToolConfig,
  exec: DocumentToolExecutionContext,
): Promise<OfficeToolResult<DocumentToolOutput>> {
  const session = exec.agent?.session
  if (session === undefined) throw new Error('Office document tools require a calling agent')
  const workspaceRoot = session.header.cwd
  if (workspaceRoot === undefined) {
    return failure('out-of-scope', 'The Session has no workspace root, so no document path can be authorized.')
  }
  const call: DocumentToolCall = {
    runtime,
    config,
    session,
    scope: { sessionId: session.id, workspaceRoot },
    signal: exec.signal,
    actor: exec,
  }
  switch (invocation.name) {
    case 'document_read':
      return await readDocument(call, invocation.documentId)
    case 'document_edit_cells':
      return await editCells(call, {
        documentId: invocation.documentId,
        fromVersion: invocation.fromVersion,
        operations: invocation.operations,
      })
    case 'document_edit_paragraph':
      return await editParagraphs(call, {
        documentId: invocation.documentId,
        fromVersion: invocation.fromVersion,
        operations: invocation.operations,
      })
    case 'document_convert':
      return await convertDocument(call, invocation.path)
    case 'document_create':
      return await createDocument(call, invocation)
    case 'document_export_pdf':
      return await exportDocumentPdf(call, invocation)
    case 'document_read_saved':
      return await readSavedDocument(call, invocation)
  }
}

/** Execute one invocation and materialize its result as lossless JSON. */
async function runTool(
  invocation: DocumentToolInvocation,
  runtime: DocumentToolRuntime,
  config: DocumentToolConfig,
  exec: DocumentToolExecutionContext,
): Promise<JsonValue> {
  const text = JSON.stringify(await executeDocumentTool(invocation, runtime, config, exec))
  return JSON.parse(text) as JsonValue
}

/**
 * Register the Office document tools on a tool registry.
 * @param tools - tool registry receiving the definitions.
 * @param runtime - Host services consumed by every definition.
 * @param config - deployment caps.
 * @returns the registered definitions, in registration order.
 */
export function registerDocumentTools(
  tools: { register(definition: ToolDefinition): void },
  runtime: DocumentToolRuntime,
  config: DocumentToolConfig,
): ToolDefinition[] {
  const definitions: ToolDefinition[] = [
    defineTool({
      name: 'document_read',
      description: 'Read the structure of an open Office document: sheets, cells, formulas, paragraphs, and tables.',
      parameters: { documentId: DOCUMENT_ID_PARAMETER },
      output: OUTPUT,
      async execute(args, exec) {
        return await runTool({ name: 'document_read', documentId: args.documentId }, runtime, config, exec)
      },
    }),
    defineTool({
      name: 'document_edit_cells',
      description:
        'Replace cell values or formulas, insert or delete rows or columns, or style a range in an open spreadsheet, then save the result immediately.',
      parameters: {
        documentId: DOCUMENT_ID_PARAMETER,
        fromVersion: FROM_VERSION_PARAMETER,
        operations: {
          type: 'array',
          required: true,
          description: 'Sheet edits in order.',
          items: OPERATION_SCHEMA,
        },
      },
      output: OUTPUT,
      async execute(args, exec) {
        return await runTool({
          name: 'document_edit_cells',
          documentId: args.documentId,
          fromVersion: args.fromVersion,
          operations: args.operations,
        }, runtime, config, exec)
      },
    }),
    defineTool({
      name: 'document_edit_paragraph',
      description: 'Replace paragraphs in an open text document, then save the result immediately.',
      parameters: {
        documentId: DOCUMENT_ID_PARAMETER,
        fromVersion: FROM_VERSION_PARAMETER,
        operations: {
          type: 'array',
          required: true,
          description: 'Paragraph replacements in order.',
          items: PARAGRAPH_OPERATION_SCHEMA,
        },
      },
      output: OUTPUT,
      async execute(args, exec) {
        return await runTool({
          name: 'document_edit_paragraph',
          documentId: args.documentId,
          fromVersion: args.fromVersion,
          operations: args.operations,
        }, runtime, config, exec)
      },
    }),
    defineTool({
      name: 'document_convert',
      description: 'Convert a legacy .doc or .xls file to an editable .docx or .xlsx copy inside the workspace.',
      parameters: {
        path: {
          type: 'string',
          required: true,
          description: 'Workspace-relative or absolute path of the legacy file.',
        },
      },
      output: OUTPUT,
      async execute(args, exec) {
        return await runTool({ name: 'document_convert', path: args.path }, runtime, config, exec)
      },
    }),
    defineTool({
      name: 'document_create',
      description:
        'Create a new Office file in the workspace. Supports .xlsx workbooks (named sheets whose cells hold literal values or formulas) and .docx documents (ordered paragraphs). Never overwrites an existing file. Returns the workspace-relative path, the format, and the byte size. The file is written to disk only; it is not opened in the editor.',
      parameters: {
        path: {
          type: 'string',
          required: true,
          description: 'Workspace-relative target path ending in .xlsx or .docx; the extension selects the format.',
        },
        sheets: {
          type: 'array',
          description: 'Workbook content; required for .xlsx, rejected for .docx.',
          items: CREATE_SHEET_SCHEMA,
        },
        paragraphs: {
          type: 'array',
          description: 'Document content in order; required for .docx, rejected for .xlsx.',
          items: { type: 'string' },
        },
      },
      output: OUTPUT,
      async execute(args, exec) {
        return await runTool({
          name: 'document_create',
          path: args.path,
          ...(args.sheets === undefined ? {} : { sheets: args.sheets }),
          ...(args.paragraphs === undefined ? {} : { paragraphs: args.paragraphs }),
        }, runtime, config, exec)
      },
    }),
    defineTool({
      name: 'document_export_pdf',
      description:
        'Export a saved Office file from the workspace to PDF. Supports the same formats the local converter opens, including legacy .doc, .xls, and .ppt. By default the PDF is written beside the source with the same base name; an explicit destination may be given. Refuses an existing destination unless overwrite is requested. Converts the file as saved on disk — unsaved editor changes are not included. The source file is never modified. Reports the destination path, the PDF byte size, and any font families the converter could not provide.',
      parameters: {
        source: {
          type: 'string',
          required: true,
          description: 'Workspace-relative path of the saved Office file (doc, docx, docm, xls, xlsx, xlsm, ppt, pptx).',
        },
        destination: {
          type: 'string',
          description: 'Optional workspace-relative .pdf path; defaults to the source name with .pdf beside the source.',
        },
        overwrite: {
          type: 'boolean',
          description: 'Replace an existing destination file; default false.',
        },
      },
      output: OUTPUT,
      async execute(args, exec) {
        return await runTool({
          name: 'document_export_pdf',
          source: args.source,
          ...(args.destination === undefined ? {} : { destination: args.destination }),
          ...(args.overwrite === undefined ? {} : { overwrite: args.overwrite }),
        }, runtime, config, exec)
      },
    }),
    savedReadTool(async (args, exec) => await runTool({
      name: 'document_read_saved',
      path: args.path,
      ...(args.maxCells === undefined ? {} : { maxCells: args.maxCells }),
      ...(args.maxParagraphs === undefined ? {} : { maxParagraphs: args.maxParagraphs }),
    }, runtime, config, exec)),
  ]
  for (const definition of definitions) tools.register(definition)
  return definitions
}

/** Build the Host runtime backed by `ctx.officeDocument` and its command broker. */
function runtimeOf(ctx: Context): DocumentToolRuntime {
  const documents = ctx.get('officeDocument')
  if (documents === undefined) {
    throw new Error('tool-office: officeDocument is absent: mount @forwork/office-exchange')
  }
  const exchange = ctx.get('officeExchange')
  if (exchange === undefined) {
    throw new Error('tool-office: officeExchange is absent: mount @forwork/office-exchange')
  }
  const broker = ctx.get('officeCommandBroker')
  const renderer = ctx.get('officeToPdf')
  const renderPdf: RenderPdfPort | undefined = renderer === undefined
    ? undefined
    : (scope, path, priority, signal) => renderer.render(scope, path, priority, signal)
  return {
    documents,
    commands: {
      execute: (request: DocumentCommandRequest, signal: AbortSignal): Promise<OfficeCommandOutcome> =>
        documents.dispatchCommand(request, signal),
      currentVersion: documentId => broker?.versionOf(documentId) ?? 0,
      remember: (documentId, version) => { broker?.remember(documentId, version) },
    },
    fs: ctx.fs,
    exchange: {
      read: (path, signal) => exchange.read(path, signal),
      write: (snapshot, format, signal) => exchange.write(snapshot, format, undefined, signal),
    },
    ...renderPdf === undefined ? {} : { renderPdf },
    sandboxPolicyOf: session => ctx.get('sandboxPolicy')?.resolve({ session }),
    declareWrite: async (target, actor) => {
      await ctx.waterfall('fs/write-intent', target, actor, () => undefined)
    },
    turnOf: (session) => {
      const boundary = ctx.agents.turnBoundaryOf(session)
      return boundary.openTurnStartSeq === null ? undefined : boundary.lastTurn
    },
  }
}

/**
 * Resolve deployment caps and reject values schemastery did not normalize.
 * @param config - optional caps supplied by the composition.
 * @returns complete validated caps.
 * @throws when a cap is not a positive safe integer.
 */
export function resolveToolConfig(config: Config): DocumentToolConfig {
  const summaryCells = config.summaryCells ?? 200
  const maxEditSteps = config.maxEditSteps ?? 2_000
  const maxCreateBytes = config.maxCreateBytes ?? 26_214_400
  const maxReadCells = config.maxReadCells ?? 200
  const maxReadParagraphs = config.maxReadParagraphs ?? 200
  const maxReadBytes = config.maxReadBytes ?? 26_214_400
  if (!Number.isSafeInteger(summaryCells) || summaryCells < 1) {
    throw new Error('tool-office: summaryCells must be a positive integer')
  }
  if (!Number.isSafeInteger(maxEditSteps) || maxEditSteps < 1) {
    throw new Error('tool-office: maxEditSteps must be a positive integer')
  }
  if (!Number.isSafeInteger(maxCreateBytes) || maxCreateBytes < 1) {
    throw new Error('tool-office: maxCreateBytes must be a positive integer')
  }
  if (!Number.isSafeInteger(maxReadCells) || maxReadCells < 1) {
    throw new Error('tool-office: maxReadCells must be a positive integer')
  }
  if (!Number.isSafeInteger(maxReadParagraphs) || maxReadParagraphs < 1) {
    throw new Error('tool-office: maxReadParagraphs must be a positive integer')
  }
  if (!Number.isSafeInteger(maxReadBytes) || maxReadBytes < 1) {
    throw new Error('tool-office: maxReadBytes must be a positive integer')
  }
  return { summaryCells, maxEditSteps, maxCreateBytes, maxReadCells, maxReadParagraphs, maxReadBytes }
}

/**
 * Register the Office document tools on the Host context.
 * @param ctx - Host context carrying the tool registry and `officeDocument`.
 * @param config - deployment caps; omitted fields keep their defaults.
 */
export function apply(ctx: Context, config: Config): void {
  registerDocumentTools(ctx.tools, runtimeOf(ctx), resolveToolConfig(config))
}
