/**
 * Structured model-facing failures for the Office document tools.
 *
 * A refusal is an ordinary result value, not a thrown error, so the model can
 * branch on the stable `code` and retry with a fresh read or save. Unexpected
 * failures still throw and reach the executor as ordinary tool errors.
 * @module @forwork/tool-office/errors
 */

import { FsError } from '@forwork/fs'
import { OfficeExchangeError } from '@forwork/office-exchange'
import type { OfficeExchangeErrorCode, UnsupportedFeature } from '@forwork/office-exchange'
import type { OfficeToPdfErrorCode } from '@forwork/office-to-pdf'
import { RemoteError } from '@forwork/typert-protocol'

/** Stable refusal codes the model branches on. */
export type OfficeToolErrorCode =
  | 'conflict'
  | 'unsupported-feature'
  | 'out-of-scope'
  | 'document-missing'
  | 'document-not-open'
  | 'pending-edits'
  | 'bound-exceeded'
  | 'timeout'
  | 'invalid-request'
  | 'conversion-failed'
  | 'destination-exists'
  | 'unsupported-format'
  | 'malformed-document'
  | 'source-changed'
  | 'output-too-large'
  | 'unavailable'
  | 'write-failed'

/** One refused document operation. */
export interface OfficeToolFailure {
  /** Marks a refused operation. */
  readonly status: 'error'
  /** Stable classification for the model. */
  readonly code: OfficeToolErrorCode
  /** Actionable explanation of the refusal. */
  readonly message: string
  /** Live document version, when the refusal reported one. */
  readonly currentVersion?: number
  /** Features an edit or save would drop, when the refusal named them. */
  readonly features?: readonly UnsupportedFeature[]
}

/** One accepted document operation. */
export type OfficeToolSuccess<T> = { readonly status: 'ok' } & T

/** The declared result of every Office document tool. */
export type OfficeToolResult<T> = OfficeToolSuccess<T> | OfficeToolFailure

/** A refusal raised inside a tool step and converted to an {@link OfficeToolFailure}. */
export class OfficeToolResultError extends Error {
  /**
   * @param code - stable refusal classification.
   * @param message - actionable explanation of the refusal.
   */
  constructor(
    readonly code: OfficeToolErrorCode,
    message: string,
  ) {
    super(message)
    this.name = 'OfficeToolResultError'
  }
}

/**
 * Build one refusal value.
 * @param code - stable refusal classification.
 * @param message - actionable explanation.
 * @param extras - optional live version or named features.
 * @returns the model-facing refusal.
 */
export function failure(
  code: OfficeToolErrorCode,
  message: string,
  extras: { readonly currentVersion?: number; readonly features?: readonly UnsupportedFeature[] } = {},
): OfficeToolFailure {
  return {
    status: 'error',
    code,
    message,
    ...extras.currentVersion === undefined ? {} : { currentVersion: extras.currentVersion },
    ...extras.features === undefined ? {} : { features: extras.features },
  }
}

/**
 * Convert a thrown Remote or Exchange failure into a model-facing refusal.
 *
 * Callers check cancellation first: an aborted call rejects with the caller's
 * reason so the executor owns cancellation semantics.
 * @param cause - the thrown failure.
 * @returns the matching refusal.
 * @throws the original cause when it carries no stable document classification.
 */
export function mapFailure(cause: unknown): OfficeToolFailure {
  if (cause instanceof OfficeToolResultError) return failure(cause.code, cause.message)
  if (cause instanceof RemoteError) {
    switch (cause.code) {
      case 'office-document/conflict':
        return failure('conflict', cause.message)
      case 'office-document/unsupported-feature':
      case 'office-document/unsupported-format':
        return failure('unsupported-feature', cause.message)
      case 'office-document/out-of-scope':
        return failure('out-of-scope', cause.message)
      case 'office-document/not-found':
        return failure('document-missing', cause.message)
      case 'office-document/bound-exceeded':
        return failure('bound-exceeded', cause.message)
      case 'office-document/conversion-failed':
        return failure('conversion-failed', cause.message)
      case 'gateway/cancelled':
        throw cause
      case 'gateway/internal':
      case 'gateway/bad-request':
        return failure('conversion-failed', cause.message)
    }
  }
  if (cause instanceof OfficeExchangeError) {
    switch (cause.code) {
      case 'unsupported-feature':
      case 'unsupported-format':
        return failure('unsupported-feature', cause.message)
      case 'too-large':
        return failure('bound-exceeded', cause.message)
      case 'out-of-scope':
        return failure('out-of-scope', cause.message)
      case 'conversion-failed':
      case 'not-implemented':
        return failure('conversion-failed', cause.message)
    }
  }
  throw cause
}

/**
 * Refusal codes for the saved-file read, keyed by the Exchange code it reports.
 *
 * A malformed package is the read-side face of a failed conversion: the file
 * cannot become an editable snapshot, so the model is told to inspect or
 * convert it rather than treat the content as editable.
 */
const READ_FAILURE_CODES: Record<OfficeExchangeErrorCode, OfficeToolErrorCode> = {
  'conversion-failed': 'malformed-document',
  'too-large': 'bound-exceeded',
  'unsupported-format': 'unsupported-format',
  'unsupported-feature': 'unsupported-feature',
  'not-implemented': 'unavailable',
  'out-of-scope': 'out-of-scope',
}

/**
 * Convert a thrown Exchange read failure into a saved-read refusal.
 *
 * Only typed {@link OfficeExchangeError} values are classified; cancellation
 * and any unexpected provider failure are rethrown so the executor keeps
 * ownership of them.
 * @param cause - the thrown Exchange failure.
 * @returns the matching refusal.
 * @throws the original cause when it is not an Exchange failure.
 */
export function mapReadFailure(cause: unknown): OfficeToolFailure {
  if (!(cause instanceof OfficeExchangeError)) throw cause
  return failure(READ_FAILURE_CODES[cause.code], cause.message)
}

/**
 * Convert a filesystem write failure into the creation/export refusal table.
 *
 * Only typed {@link FsError} values are classified; cancellation, unknown
 * provider errors, and any non-filesystem failure are rethrown so the executor
 * keeps ownership of them.
 * @param cause - the thrown filesystem failure.
 * @returns the matching refusal.
 * @throws the original cause when it carries no mapped filesystem code.
 */
export function mapFsFailure(cause: unknown): OfficeToolFailure {
  if (!(cause instanceof FsError)) throw cause
  switch (cause.code) {
    case 'FS_NOT_OBSERVED':
      return failure('destination-exists', cause.message)
    case 'FS_STALE_VERSION':
      return failure('conflict', cause.message)
    case 'FS_SANDBOX_DENIED':
    case 'FS_PERMISSION_DENIED':
      return failure('out-of-scope', cause.message)
    case 'FS_NOT_FOUND':
    case 'FS_NOT_DIRECTORY':
      return failure('invalid-request', cause.message)
    case 'FS_IO_ERROR':
      return failure('write-failed', cause.message)
    default:
      throw cause
  }
}

/**
 * Convert a PDF render failure into the export refusal table.
 *
 * `workspace-file/not-found` means the source vanished; a
 * `document-render/failed` carries the converter reason in its details.
 * Cancellation and any unclassified Remote failure are rethrown so the
 * executor owns cancellation and unexpected transport errors.
 * @param cause - the thrown render failure.
 * @returns the matching refusal.
 * @throws the original cause for cancellation or an unmapped Remote failure.
 */
export function mapRenderFailure(cause: unknown): OfficeToolFailure {
  if (!(cause instanceof RemoteError)) throw cause
  switch (cause.code) {
    case 'workspace-file/not-found':
      return failure('document-missing', cause.message)
    case 'document-render/failed': {
      const reason = (cause.details as { readonly reason: OfficeToPdfErrorCode }).reason
      switch (reason) {
        case 'unavailable':
          return failure('unavailable', cause.message)
        case 'unsupported-format':
          return failure('unsupported-format', cause.message)
        case 'source-changed':
          return failure('source-changed', cause.message)
        case 'input-too-large':
          return failure('bound-exceeded', cause.message)
        case 'output-too-large':
          return failure('output-too-large', cause.message)
        case 'invalid-document':
        case 'invalid-output':
          return failure('conversion-failed', cause.message)
        case 'timeout':
          return failure('timeout', cause.message)
        default:
          throw cause
      }
    }
    default:
      throw cause
  }
}

/**
 * Run one tool step and turn a classified failure into a refusal value.
 * @param run - the step to execute.
 * @returns the step's result or the refusal it threw.
 */
export async function guarded<T>(run: () => Promise<OfficeToolResult<T>>): Promise<OfficeToolResult<T>> {
  try {
    return await run()
  } catch (cause) {
    return mapFailure(cause)
  }
}
