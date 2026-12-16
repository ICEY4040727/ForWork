/**
 * Narrow seams the Office document tools consume. Production wiring backs the
 * document port with `ctx.officeDocument` and the command executor with its
 * Host-only `dispatchCommand`; tests supply fakes without a renderer.
 * @module @forwork/tool-office/runtime
 */

import type { WorkspaceFileScope } from '@forwork/api-workspace-files'
import type { FileSystem, FsBytesWriteOutcome, FsInfo, FsTarget, FsWriteIntent } from '@forwork/fs'
import type {
  DocumentCommandRequest,
  DocumentSaveAttribution,
  ExchangeReadResult,
  OfficeCommandOutcome,
  OfficeDocumentReadResult,
  OfficeDocumentSaveResult,
  OfficeDocumentSnapshot,
  OfficeFormat,
  OfficeWriteResult,
  UnitSnapshot,
} from '@forwork/office-exchange'
import type { OfficeToPdfPriority, RenderedDocumentBytes } from '@forwork/office-to-pdf'
import type { DocumentId, Session } from '@forwork/session'
import type { ToolRunContext } from '@forwork/tools'

/** File reads, saves, and legacy conversion over the `officeDocument` Remote. */
export interface OfficeDocumentPort {
  /**
   * Read an editable file and its current filesystem version.
   * @param scope - Session identity and workspace root.
   * @param path - confined path.
   * @param signal - caller cancellation.
   * @returns detected format, snapshot, unsupported features, and file version.
   */
  read(scope: WorkspaceFileScope, path: string, signal: AbortSignal): Promise<OfficeDocumentReadResult>

  /**
   * Replace the file only at the observed version.
   * @param scope - Session identity and workspace root.
   * @param path - confined path.
   * @param snapshot - content to serialize.
   * @param format - target editable format.
   * @param expectedVersion - version returned by {@link read}.
   * @param attribution - the agent that caused the save and its open turn.
   * @param signal - caller cancellation.
   * @returns the version the guarded write published.
   */
  save(
    scope: WorkspaceFileScope,
    path: string,
    snapshot: OfficeDocumentSnapshot,
    format: OfficeFormat,
    expectedVersion: string,
    attribution: DocumentSaveAttribution,
    signal: AbortSignal,
  ): Promise<OfficeDocumentSaveResult>

  /**
   * Convert a legacy binary file inside the workspace.
   * @param scope - Session identity and workspace root.
   * @param path - confined legacy path.
   * @param signal - caller cancellation.
   * @returns the converted editable path.
   */
  convertLegacy(scope: WorkspaceFileScope, path: string, signal: AbortSignal): Promise<string>
}

/** Correlated command transport to the live editor. */
export interface DocumentCommandExecutor {
  /**
   * Append one `document/command` request and await the editor's answer.
   * @param request - Session, document, operation, and expected version.
   * @param signal - caller cancellation.
   * @returns the editor's result or `timeout`.
   */
  execute(request: DocumentCommandRequest, signal: AbortSignal): Promise<OfficeCommandOutcome>

  /**
   * Read the last content version the Host observed for one document.
   * @param documentId - stable identity of the document.
   * @returns the observed version, or `0` before any command observed one.
   */
  currentVersion(documentId: DocumentId): number

  /**
   * Record the content version the document now holds.
   * @param documentId - stable identity of the document.
   * @param version - non-negative version observed from the editor.
   */
  remember(documentId: DocumentId, version: number): void
}

/** The subset of the `fs` service the creation and export capabilities use. */
export interface DocumentFileSystemPort {
  /**
   * Resolve a path into this backend's stable target identity.
   * @param path - absolute or workspace-relative path.
   * @param opts - optional cwd base and cancellation.
   * @returns the resolved target.
   */
  resolve(path: string, opts?: { cwd?: string; signal?: AbortSignal }): Promise<FsTarget>

  /**
   * Observe a target's metadata, or `undefined` when it is absent.
   * @param target - resolved target.
   * @param signal - cancels the metadata round-trip.
   * @returns metadata only, never content.
   */
  stat(target: FsTarget, signal?: AbortSignal): Promise<FsInfo | undefined>

  /**
   * Atomically create or replace raw bytes under a write intent.
   * @param target - resolved destination.
   * @param bytes - complete file content, byte for byte.
   * @param expected - write guard; omit for an unconditional write.
   * @param signal - aborts before atomic publication.
   * @param sandboxPolicy - per-call sandbox fence, when the backend enforces one.
   * @returns the publication outcome and its new version.
   */
  writeBytes(
    target: FsTarget,
    bytes: Uint8Array,
    expected?: FsWriteIntent,
    signal?: AbortSignal,
    sandboxPolicy?: Parameters<FileSystem['writeBytes']>[4],
  ): Promise<FsBytesWriteOutcome>

  /**
   * Return the canonical absolute path subprocesses and capture seams open.
   * @param target - resolved target.
   * @returns the path in the backend's execution world.
   */
  processPath(target: FsTarget): string
}

/** Path-based Exchange seam used by `document_create` and `document_read_saved`. */
export interface OfficeExchangePort {
  /**
   * Read a saved editable file into its unit snapshot without opening it.
   * @param path - `.xlsx`, `.xlsm`, `.docx`, or `.docm` file path.
   * @param signal - optional cancellation.
   * @returns the detected format, parsed snapshot, unsupported features, and preserved construct classes.
   */
  read(path: string, signal?: AbortSignal): Promise<ExchangeReadResult>

  /**
   * Serialize a snapshot back to Office bytes without a source sidecar.
   * @param snapshot - content to serialize.
   * @param format - target Office format.
   * @param signal - optional cancellation.
   * @returns the encoded bytes and what the save carried or changed.
   */
  write(snapshot: UnitSnapshot, format: OfficeFormat, signal?: AbortSignal): Promise<OfficeWriteResult>
}

/** Workspace-confined PDF render seam used by `document_export_pdf`. */
export type RenderPdfPort = (
  scope: WorkspaceFileScope,
  path: string,
  priority: OfficeToPdfPriority,
  signal: AbortSignal,
) => Promise<RenderedDocumentBytes>

/** Host services the document tools consume. */
export interface DocumentToolRuntime {
  /** File read, save, and conversion surface. */
  readonly documents: OfficeDocumentPort
  /** Live editor command transport and version observations. */
  readonly commands: DocumentCommandExecutor
  /** Filesystem seam for paths, metadata, and guarded binary writes. */
  readonly fs: DocumentFileSystemPort
  /** Saved-file reader and source-less snapshot writer. */
  readonly exchange: OfficeExchangePort
  /** PDF renderer, absent when this deployment mounts no conversion service. */
  readonly renderPdf?: RenderPdfPort
  /**
   * Resolve the calling Session's sandbox policy for the upcoming write.
   *
   * Mirrors the `officeDocument` save path: a composition without a policy
   * service leaves the filesystem backend its own default.
   * @param session - Session whose mode and workspace root fence the write.
   * @returns the per-call policy, or `undefined` when no policy service is mounted.
   */
  sandboxPolicyOf(session: Session): Parameters<FileSystem['writeBytes']>[4]
  /**
   * Announce an upcoming write so per-turn deliverables capture it.
   *
   * Fires the `fs/write-intent` waterfall exactly as the fs service does, with
   * a default next that returns `undefined`; the returned intent is ignored
   * because creation and export own their write guards.
   * @param target - resolved destination about to be written.
   * @param actor - the tool execution identity the capture keys off.
   */
  declareWrite(target: FsTarget, actor: ToolRunContext): Promise<void>
  /**
   * The open turn of a Session, when one is running.
   * @param session - Session whose durable turn boundary is read.
   * @returns the turn number, or `undefined` between turns.
   */
  turnOf(session: Session): number | undefined
}

/** Deployment caps applied to one tool call. */
export interface DocumentToolConfig {
  /** Largest cell preview a read summary may list. */
  readonly summaryCells: number
  /** Largest single edit operation. */
  readonly maxEditSteps: number
  /** Largest regenerated file the creation tool may write, in bytes. */
  readonly maxCreateBytes: number
  /** Largest cell list a saved-file read may return. */
  readonly maxReadCells: number
  /** Largest paragraph list a saved-file read may return. */
  readonly maxReadParagraphs: number
  /** Largest saved file the read tool may parse, in bytes. */
  readonly maxReadBytes: number
}

/** One resolved tool call: runtime, caller Session, signal, identity, and caps. */
export interface DocumentToolCall {
  /** Host services consumed by the operation. */
  readonly runtime: DocumentToolRuntime
  /** Deployment caps. */
  readonly config: DocumentToolConfig
  /** Calling Session that records the command and the resulting edit. */
  readonly session: Session
  /** Session identity and workspace root for the Remote calls. */
  readonly scope: WorkspaceFileScope
  /** Caller cancellation. */
  readonly signal: AbortSignal
  /**
   * The tool execution object the executor passes to pre-execute hooks.
   * Fired as the `fs/write-intent` actor so workspace-changes attributes the
   * destination to this call and its turn.
   */
  readonly actor: ToolRunContext
}
