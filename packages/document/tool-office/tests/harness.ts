/**
 * Real Host composition for the Office document tools, with a fake live editor
 * and a controllable PDF renderer, plus records of write intents and tool
 * executions for attribution assertions.
 */
import { copyFile, mkdtemp, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { Context } from '@forwork/cordis'
import type { Agent } from '@forwork/agent'
import { mountAgentLoopTestDependencies, mountAgentLoopTestHarness } from '@forwork/agent-loop-testkit'
import type { WorkspaceFileScope } from '@forwork/api-workspace-files'
import type { FileSystem, FsTarget } from '@forwork/fs'
import { LocalFileSystem } from '@forwork/fs-local'
import { ToolCallId } from '@forwork/llm'
import { SessionId } from '@forwork/session'
import type { SessionEvent } from '@forwork/session'
import { executeToolFixture } from '@forwork/tool-testkit'
import type { ToolExecution, ToolExecutionInput, ToolExecutionResult } from '@forwork/tools'
import LocalOfficeExchange, { OfficeDocumentRemote } from '@forwork/office-exchange'
import type { OfficeExchange } from '@forwork/office-exchange'
import { OfficeToPdfGeneration } from '@forwork/office-to-pdf'
import type { OfficeToPdfErrorCode, OfficeToPdfPriority, RenderedDocumentBytes } from '@forwork/office-to-pdf'
import { RemoteError } from '@forwork/typert-protocol'
import * as ToolOffice from '../src/index.ts'

const FIXTURES = fileURLToPath(new URL('../../office-exchange/tests/fixtures/', import.meta.url))

/** Default bytes the fake renderer returns: a minimal well-formed PDF. */
const FAKE_PDF = new TextEncoder().encode('%PDF-1.4\n%%EOF\n')

/** One staged outcome of the fake PDF renderer, consumed in call order. */
export type FakeRenderOutcome =
  | { readonly kind: 'success'; readonly data?: Uint8Array; readonly missingFonts?: readonly string[] }
  | { readonly kind: 'failed'; readonly reason: OfficeToPdfErrorCode }
  | { readonly kind: 'missing'; readonly path: string }
  | { readonly kind: 'cancelled' }

/** One recorded call into the fake PDF renderer. */
export interface RenderCall {
  /** Session identity and workspace root the renderer was asked to read. */
  readonly scope: WorkspaceFileScope
  /** Path the renderer was asked to convert. */
  readonly path: string
  /** Foreground/background priority passed by the tool. */
  readonly priority: OfficeToPdfPriority
  /** Cancellation signal passed by the tool. */
  readonly signal: AbortSignal
}

/** One fired `fs/write-intent` waterfall, with the actor the tool supplied. */
export interface WriteIntentRecord {
  /** Destination the tool announced. */
  readonly target: FsTarget
  /** Tool execution object announced as the actor. */
  readonly actor: object | undefined
}

/** Controllable stand-in for `ctx.officeToPdf`; outcomes are consumed in order. */
export class FakeRenderPort {
  /** Every render the tools attempted, in call order. */
  readonly calls: RenderCall[] = []
  private readonly outcomes: FakeRenderOutcome[] = []

  /**
   * Queue a successful render.
   * @param options - PDF bytes (default {@link FAKE_PDF}) and missing font families.
   */
  succeed(options: { readonly data?: Uint8Array; readonly missingFonts?: readonly string[] } = {}): void {
    this.outcomes.push({ kind: 'success', ...options })
  }

  /**
   * Queue one classified converter failure carried by `document-render/failed`.
   * @param reason - converter reason the Host surfaces in the Remote details.
   */
  fail(reason: OfficeToPdfErrorCode): void {
    this.outcomes.push({ kind: 'failed', reason })
  }

  /**
   * Queue a source that vanished before rendering (`workspace-file/not-found`).
   * @param path - path the Remote reports as missing.
   */
  missing(path = 'missing.docx'): void {
    this.outcomes.push({ kind: 'missing', path })
  }

  /** Queue caller cancellation (`gateway/cancelled`). */
  cancel(): void {
    this.outcomes.push({ kind: 'cancelled' })
  }

  /** The service face mounted as `ctx.officeToPdf`; a call without a staged outcome succeeds. */
  readonly service = {
    render: async (
      scope: WorkspaceFileScope,
      path: string,
      priority: OfficeToPdfPriority,
      signal: AbortSignal,
    ): Promise<RenderedDocumentBytes> => {
      this.calls.push({ scope, path, priority, signal })
      const outcome = this.outcomes.shift() ?? { kind: 'success' as const }
      switch (outcome.kind) {
        case 'success': {
          const data = outcome.data ?? FAKE_PDF
          return {
            absolutePath: path,
            version: 'fake-version',
            bytes: data.byteLength,
            offset: 0,
            data,
            eof: true,
            missingFonts: [...outcome.missingFonts ?? []],
            generation: OfficeToPdfGeneration('fake'),
          }
        }
        case 'failed':
          throw new RemoteError('document-render/failed', 'Office conversion failed.', { reason: outcome.reason })
        case 'missing':
          throw new RemoteError('workspace-file/not-found', `no entry at "${outcome.path}"`, { path: outcome.path })
        case 'cancelled':
          throw new RemoteError('gateway/cancelled', 'The document preview was cancelled.', {})
      }
    },
  }
}

/** One mounted Host composition and its calling agent. */
export interface ToolTestHarness {
  /** Owning Host context. */
  readonly ctx: Context
  /** Workspace root all paths resolve against. */
  readonly root: string
  /** Calling agent whose Session owns the tools. */
  readonly agent: Agent
  /** Session identity and workspace root for the Remote calls. */
  readonly scope: WorkspaceFileScope
  /** The real `officeDocument` service, spied by each test. */
  readonly server: OfficeDocumentRemote
  /** The real local filesystem service backing the workspace. */
  readonly fs: FileSystem
  /** The real local Office Exchange provider and its source-less write seam. */
  readonly exchange: OfficeExchange
  /** Controllable PDF renderer mounted as `officeToPdf`, when enabled. */
  readonly pdf: FakeRenderPort
  /** Every `fs/write-intent` the tools fired, in order. */
  readonly writeIntents: WriteIntentRecord[]
  /** Every execution object seen by `tools/pre-execute`, in order. */
  readonly executions: ToolExecution[]
  /** Every event appended to the calling Session after the harness was built. */
  readonly events: SessionEvent[]
  /** Copy one fixture into the workspace root and return its file name. */
  copy(name: string): Promise<string>
  /** Create one more production Agent, optionally without a workspace root. */
  createAgent(id: SessionId, cwd?: string): Promise<Agent>
  /** Execute one tool call through the real pipeline. */
  execute(name: string, arguments_: Record<string, unknown>, signal: AbortSignal, agent?: Agent): Promise<ToolExecutionResult>
}

/**
 * Mount files and sessions, Office Exchange, its Remote, and the document tools.
 * @param config - tool caps, the command timeout, and whether to mount the fake renderer.
 * @returns the composition, cleaned up by {@link disposeHarness}.
 */
export async function createHarness(
  config: {
    summaryCells?: number
    maxEditSteps?: number
    maxCreateBytes?: number
    maxReadCells?: number
    maxReadParagraphs?: number
    maxReadBytes?: number
    commandTimeoutMs?: number
    renderPdf?: boolean
  } = {},
): Promise<ToolTestHarness> {
  const { commandTimeoutMs = 25, renderPdf = true, ...toolConfig } = config
  const root = await mkdtemp(join(tmpdir(), 'dsh-tool-office-'))
  const ctx = new Context()
  const pdf = new FakeRenderPort()
  const writeIntents: WriteIntentRecord[] = []
  const executions: ToolExecution[] = []
  ctx.on('fs/write-intent', async (target, actor, next) => {
    writeIntents.push({ target, actor })
    return await next()
  }, { prepend: true })
  ctx.on('tools/pre-execute', async (exec, next) => {
    executions.push(exec)
    return await next()
  })
  await ctx.plugin(LocalFileSystem, { cwd: root })
  await mountAgentLoopTestDependencies(ctx)
  await ctx.plugin(LocalOfficeExchange, { commandTimeoutMs })
  if (renderPdf) ctx.provide('officeToPdf', pdf.service as never)
  await ctx.plugin(ToolOffice, toolConfig)
  const loop = await mountAgentLoopTestHarness(ctx)
  const agent = await loop.create(SessionId('tool-office-test'), {}, { cwd: root })
  const scope = { sessionId: agent.session.id, workspaceRoot: root }
  const events: SessionEvent[] = []
  ctx.on('session/event', (session, event) => {
    if (session === agent.session) events.push(event)
  })
  return {
    ctx,
    root,
    agent,
    scope,
    server: ctx.officeDocument,
    fs: ctx.fs,
    exchange: ctx.officeExchange,
    pdf,
    writeIntents,
    executions,
    events,
    async copy(name) {
      await copyFile(join(FIXTURES, name), join(root, name))
      return name
    },
    async createAgent(id, cwd) {
      return await loop.create(id, {}, cwd === undefined ? {} : { cwd })
    },
    async execute(name, arguments_, signal, caller = agent) {
      const input: ToolExecutionInput = {
        callId: ToolCallId(`call-${name}`),
        name,
        arguments: arguments_,
        signal,
        agent: caller,
      }
      return await executeToolFixture(ctx, input)
    },
  }
}

/**
 * Dispose one harness composition and remove its workspace.
 * @param harness - composition returned by {@link createHarness}.
 */
export async function disposeHarness(harness: ToolTestHarness): Promise<void> {
  await harness.ctx.fiber.dispose()
  await rm(harness.root, { recursive: true, force: true })
}

/** The Session-scoped document id for one workspace-relative path. */
export function documentIdFor(harness: ToolTestHarness, path: string): string {
  return `${harness.agent.session.id}:${path}`
}
