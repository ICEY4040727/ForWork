/**
 * `document_export_pdf`: render one saved Office file to PDF inside the
 * Session's workspace root, writing the converter's bytes beside the source or
 * to an explicit `.pdf` destination. The source is read only; the destination
 * write is version-guarded and atomic, so no partial PDF can exist.
 * @module @forwork/tool-office/export
 */

import { basename, dirname, extname, join } from 'node:path'
import type { FsInfo, FsTarget, FsWriteIntent } from '@forwork/fs'
import { formatOf } from '@forwork/office-exchange'
import type { RenderedDocumentBytes } from '@forwork/office-to-pdf'
import { confineToolPath, workspaceRelativePath } from './documents.ts'
import { failure, mapFailure, mapFsFailure, mapRenderFailure } from './errors.ts'
import type { OfficeToolResult } from './errors.ts'
import type { DocumentToolCall } from './runtime.ts'

/** Arguments of one PDF export call. */
export interface ExportPdfInput {
  /** Workspace-relative path of the saved Office file to convert. */
  readonly source: string
  /** Optional workspace-relative `.pdf` destination; defaults beside the source. */
  readonly destination?: string
  /** Replace an existing destination; defaults to `false`. */
  readonly overwrite?: boolean
}

/** Accepted result of one PDF export. */
export interface ExportPdfOutput {
  /** Workspace-relative path of the converted source. */
  readonly source: string
  /** Workspace-relative PDF path that was written. */
  readonly path: string
  /** Size of the written PDF in bytes. */
  readonly bytes: number
  /** Font families the converter could not provide. */
  readonly missingFonts: readonly string[]
}

/** The converter-supported extensions named in an unsupported-format refusal. */
const ACCEPTED_EXTENSIONS = '.doc, .docx, .docm, .xls, .xlsx, .xlsm, .ppt, .pptx'

/** An explicit destination must itself name a PDF, case-insensitively. */
const PDF_EXTENSION = /\.pdf$/iu

/**
 * Export one saved Office file to PDF.
 *
 * The source is confined to the workspace, its extension is checked against
 * the converter's accepted set before any conversion, and the destination
 * defaults to the same directory and base name with `.pdf`. An explicit
 * destination must end in `.pdf` and have an existing parent directory; an
 * existing destination is refused unless `overwrite` is true, in which case
 * the write is guarded by the observed version.
 * @param call - runtime, Session, signal, caps, and write actor.
 * @param input - source, optional destination, and overwrite flag.
 * @returns the destination, PDF size, and missing fonts, or a structured refusal.
 */
export async function exportDocumentPdf(
  call: DocumentToolCall,
  input: ExportPdfInput,
): Promise<OfficeToolResult<ExportPdfOutput>> {
  const { runtime, scope, signal } = call
  const workspaceRoot = scope.workspaceRoot
  const renderPdf = runtime.renderPdf
  if (renderPdf === undefined) {
    return failure('unavailable', 'PDF conversion is unavailable in this deployment; mount @forwork/office-to-pdf.')
  }
  if (input.source.trim().length === 0) {
    return failure('invalid-request', 'PDF export requires a non-empty source path.')
  }

  let sourceAbs: string
  try {
    sourceAbs = await confineToolPath(input.source, workspaceRoot)
  } catch (cause) {
    return mapFailure(cause)
  }
  if (formatOf(sourceAbs) === undefined) {
    return failure(
      'unsupported-format',
      `"${input.source}" is not a supported Office file; PDF export accepts ${ACCEPTED_EXTENSIONS}.`,
    )
  }

  try {
    const sourceTarget = await runtime.fs.resolve(sourceAbs, { cwd: workspaceRoot, signal })
    const sourceInfo = await runtime.fs.stat(sourceTarget, signal)
    if (sourceInfo === undefined) {
      return failure('document-missing', `No file exists at "${workspaceRelativePath(workspaceRoot, sourceAbs)}".`)
    }
    if (sourceInfo.type !== 'file') {
      return failure('invalid-request', `"${workspaceRelativePath(workspaceRoot, sourceAbs)}" is not a regular file.`)
    }
  } catch (cause) {
    return mapFsFailure(cause)
  }

  let destinationAbs: string
  if (input.destination === undefined) {
    destinationAbs = join(dirname(sourceAbs), `${basename(sourceAbs, extname(sourceAbs))}.pdf`)
  } else {
    if (input.destination.trim().length === 0) {
      return failure('invalid-request', 'The destination must be a non-empty .pdf path.')
    }
    try {
      destinationAbs = await confineToolPath(input.destination, workspaceRoot)
    } catch (cause) {
      return mapFailure(cause)
    }
    if (!PDF_EXTENSION.test(destinationAbs)) {
      return failure('invalid-request', `The destination "${input.destination}" must end in .pdf.`)
    }
  }

  let destinationTarget: FsTarget
  let destinationInfo: FsInfo | undefined
  try {
    const parent = dirname(destinationAbs)
    const parentTarget = await runtime.fs.resolve(parent, { cwd: workspaceRoot, signal })
    const parentInfo = await runtime.fs.stat(parentTarget, signal)
    if (parentInfo === undefined || parentInfo.type !== 'directory') {
      return failure(
        'invalid-request',
        `The destination directory "${workspaceRelativePath(workspaceRoot, parent)}" does not exist.`,
      )
    }
    destinationTarget = await runtime.fs.resolve(destinationAbs, { cwd: workspaceRoot, signal })
    destinationInfo = await runtime.fs.stat(destinationTarget, signal)
    if (destinationInfo !== undefined && destinationInfo.type !== 'file') {
      return failure(
        'invalid-request',
        `The destination "${workspaceRelativePath(workspaceRoot, destinationAbs)}" is not a regular file.`,
      )
    }
  } catch (cause) {
    return mapFsFailure(cause)
  }
  const overwrite = input.overwrite === true
  if (!overwrite && destinationInfo !== undefined) {
    return failure(
      'destination-exists',
      `"${workspaceRelativePath(workspaceRoot, destinationAbs)}" already exists; pass overwrite: true to replace it.`,
    )
  }
  const intent: FsWriteIntent = overwrite && destinationInfo !== undefined
    ? { kind: 'replaceIfVersion', version: destinationInfo.version }
    : { kind: 'createIfAbsent' }

  let rendered: RenderedDocumentBytes
  try {
    rendered = await renderPdf(scope, sourceAbs, 'foreground', signal)
  } catch (cause) {
    return mapRenderFailure(cause)
  }

  try {
    await runtime.declareWrite(destinationTarget, call.actor)
    await runtime.fs.writeBytes(destinationTarget, rendered.data, intent, signal, runtime.sandboxPolicyOf(call.session))
  } catch (cause) {
    return mapFsFailure(cause)
  }

  return {
    status: 'ok',
    source: workspaceRelativePath(workspaceRoot, sourceAbs),
    path: workspaceRelativePath(workspaceRoot, destinationAbs),
    bytes: rendered.data.byteLength,
    missingFonts: [...rendered.missingFonts],
  }
}
