// @vitest-environment jsdom
/**
 * The office tab type's registration, close veto, and mounted panel states.
 *
 * The registry is real, because "registered" means what it says a type claims;
 * the slot and locale faces are recorders, because what matters here is what
 * was handed to them and that every registration is gone after dispose. The
 * body renders with a fake Remote and adapter so no Univer code loads.
 */
import { afterEach, beforeEach, describe, expect, it, onTestFinished, vi } from 'vitest'
import type { Mock } from 'vitest'
import { cleanup, fireEvent, render, waitFor, type RenderResult } from '@testing-library/react'
import { Context } from '@forwork/cordis'
import { brandString } from '@forwork/brand'
import type { SessionId } from '@forwork/session/types'
import { SessionSeq } from '@forwork/session/types'
import type { DocumentId } from '@forwork/session/src/document-events.ts'
import type { WorkspaceFileStat } from '@forwork/api-workspace-files/types'
import type { TabId } from '@forwork/client-ui-dockkit'
import type { SidebarRightOpenTab } from '@forwork/client-ui-sidebar-right/client'
import { createSnapshotStore } from '@forwork/client-store'
import { MutableSessionEventSource } from '@forwork/api-session-controller/client'
import type { SessionListState, SessionSummary } from '@forwork/api-session-controller/client'
import type { DocumentProjectionView } from '@forwork/session-document/client'
import type { RemoteResult } from '@forwork/typert-protocol'
import { RemoteError } from '@forwork/typert-protocol'
import type {
  OfficeDocumentReadResult,
  OfficeDocumentSaveResult,
  OfficeDocumentSnapshot,
  PreservedConstructKind,
} from '@forwork/office-exchange/types'
import { SidebarRightTabRegistry } from '@forwork/client-ui-sidebar-right/src/client/tab-registry.ts'
import { createMockAdapter } from '../src/client/adapter.ts'
import type { OfficeMountInput } from '../src/client/adapter.ts'
import type { OfficeTabChangeSnapshot } from '../src/client/changes.ts'
import { OFFICE_ID, OFFICE_KIND } from '../src/client/definition.ts'
import { apply, inject } from '../src/client/index.ts'
import { LegacyNotice } from '../src/client/LegacyNotice.tsx'
import { OfficeHeader } from '../src/client/OfficeHeader.tsx'
import { OfficePanel } from '../src/client/OfficePanel.tsx'
import type { OfficePanelProps } from '../src/client/OfficePanel.tsx'
import type { OfficeCommandTarget } from '../src/client/command-bridge.ts'
import type { OfficePanelInjected } from '../src/client/face.ts'
import { OfficeTitle } from '../src/client/OfficeTitle.tsx'
import type { OfficeTitleProps } from '../src/client/OfficeTitle.tsx'
import { createOfficeRestore } from '../src/client/restore.ts'
import type { OfficeRestoreState } from '../src/client/restore.ts'
import type { OfficeDocumentRemote } from '../src/client/useOfficeDocument.ts'
import { de, en, es, fr, ja, pt, ru, zh, type OfficeEditorKey } from '../src/client/locales.ts'
import { stubMeasuredSurface } from './panel.tsx'

const ADDRESS = 'dsh-resource://file/session/s-1/work/budget.xlsx'
const SESSION_ID = brandString<SessionId>('s-1')
const TAB_ID = brandString<TabId>('tab-1')
const SIGNAL = new AbortController().signal

beforeEach(stubMeasuredSurface)

afterEach(cleanup)

const snapshot: OfficeDocumentSnapshot = { kind: 'workbook', data: { id: 'book' } }

/** The read result with the preserved-class report the Exchange read carries. */
interface PreservedReadResult extends OfficeDocumentReadResult {
  readonly preserved?: readonly PreservedConstructKind[]
}

function readResult(version: string, overrides: Partial<PreservedReadResult> = {}): PreservedReadResult {
  return { format: 'xlsx', snapshot, unsupported: [], version, ...overrides }
}

/** Every preserved construct class in the corpus, in report order. */
const PRESERVED_KINDS: readonly PreservedConstructKind[] = [
  'macro', 'chart', 'pivot-table', 'excel-table', 'defined-names', 'calc-chain', 'comment',
  'embedded-object', 'drawing', 'shape', 'theme', 'font-table', 'web-settings', 'custom-xml',
  'external-link', 'field', 'bookmark', 'content-control', 'document-properties',
]

function success<T>(value: T): RemoteResult<T> {
  return { ok: true, value }
}

function failure<T>(code: 'office-document/conflict' | 'office-document/out-of-scope'): RemoteResult<T> {
  return { ok: false, error: new RemoteError(code, code, { path: '/work/budget.xlsx' }) }
}

/**
 * Wait until the body mounts the editor surface, which alone enables the save
 * controls; a click before the mount would hand `save` no live snapshot and be
 * refused instead of reaching the Remote.
 * @param view - the rendered panel.
 * @param selector - the save control to enable; the header save by default.
 */
async function enableSave(view: RenderResult, selector = '[data-office-save]'): Promise<void> {
  await waitFor(() => {
    expect(view.container.querySelector(selector)?.hasAttribute('disabled')).toBe(false)
  })
}

function fakeRemote(options: { factFailure?: boolean; rebindFailure?: boolean } = {}): {
  read: ReturnType<typeof vi.fn>
  convert: ReturnType<typeof vi.fn>
  save: ReturnType<typeof vi.fn>
  writeDraft: ReturnType<typeof vi.fn>
  readDraft: ReturnType<typeof vi.fn>
  clearDraft: ReturnType<typeof vi.fn>
  complete: ReturnType<typeof vi.fn>
  closeDocument: ReturnType<typeof vi.fn>
  markDocumentMissing: ReturnType<typeof vi.fn>
  rebindDocument: ReturnType<typeof vi.fn>
  face: OfficeDocumentRemote & {
    completeCommand: ReturnType<typeof vi.fn>
    closeDocument: ReturnType<typeof vi.fn>
    markDocumentMissing: ReturnType<typeof vi.fn>
    rebindDocument: ReturnType<typeof vi.fn>
  }
} {
  const read = vi.fn(async (): Promise<RemoteResult<OfficeDocumentReadResult>> => success(readResult('v1')))
  const convert = vi.fn(async (): Promise<RemoteResult<string>> => success('/work/report.docx'))
  const save = vi.fn(async (): Promise<RemoteResult<OfficeDocumentSaveResult>> => success({ version: 'v2' }))
  const writeDraft = vi.fn(async (): Promise<RemoteResult<{ savedAt: string }>> => success({ savedAt: 't' }))
  const readDraft = vi.fn(async (): Promise<RemoteResult<null>> => success(null))
  const clearDraft = vi.fn(async (): Promise<RemoteResult<void>> => success(undefined))
  const complete = vi.fn(async () => undefined)
  const fact = (): RemoteResult<void> => options.factFailure === true
    ? failure<undefined>('office-document/out-of-scope')
    : success(undefined)
  const closeDocument = vi.fn(async (): Promise<RemoteResult<void>> => fact())
  const markDocumentMissing = vi.fn(async (): Promise<RemoteResult<void>> => fact())
  const rebindDocument = vi.fn(async (): Promise<RemoteResult<void>> => options.rebindFailure === true
    ? failure<undefined>('office-document/out-of-scope')
    : success(undefined))
  return {
    read,
    convert,
    save,
    writeDraft,
    readDraft,
    clearDraft,
    complete,
    closeDocument,
    markDocumentMissing,
    rebindDocument,
    face: {
      read,
      convertLegacy: convert,
      save,
      writeDraft,
      readDraft,
      clearDraft,
      completeCommand: complete,
      closeDocument,
      markDocumentMissing,
      rebindDocument,
    },
  }
}

/** Draft Remote methods for panels whose behavior under test does not touch drafts. */
function idleDrafts(): Pick<OfficeDocumentRemote, 'writeDraft' | 'readDraft' | 'clearDraft'> {
  return {
    writeDraft: vi.fn(),
    readDraft: vi.fn(async () => success(null)),
    clearDraft: vi.fn(async () => success(undefined)),
  }
}

interface Recorded {
  name: string
  key?: string
  id?: string
  locale?: string
  component: unknown
  /** Either seat returns its own injected face; the body's is read through {@link panelFace}. */
  inject?: (sessionId: unknown) => object
}

interface Boot {
  tabs: SidebarRightTabRegistry
  registered: Recorded[]
  dictionaries: Map<string, unknown>
  closeHandler: ((sessionId: unknown, tab: { id: TabId; title: string; contentId: string }) => void) | undefined
  fiber: ReturnType<Context['plugin']>
  commands: MutableSessionEventSource
  completeCommand: ReturnType<typeof vi.fn>
  rebindDocument: ReturnType<typeof vi.fn>
  sessionsList: ReturnType<typeof createSnapshotStore<SessionListState>>
  openResourceIn: ReturnType<typeof vi.fn>
  warn: Mock<(message: string) => void>
}

async function boot(options: { factFailure?: boolean; rebindFailure?: boolean } = {}): Promise<Boot> {
  const ctx = new Context()
  const warn = vi.fn<(message: string) => void>()
  ctx.logger.warn = warn
  const tabs = new SidebarRightTabRegistry(ctx)
  const registered: Recorded[] = []
  const slots = {
    inject: vi.fn((_name: string, register: () => () => void) => register()),
    register: vi.fn((options: Omit<Recorded, 'component'>, component: unknown) => {
      const entry: Recorded = { ...options, component }
      registered.push(entry)
      return () => { registered.splice(registered.indexOf(entry), 1) }
    }),
  }
  const dictionaries = new Map<string, unknown>()
  const locale = {
    register: vi.fn((ns: string, dicts: unknown) => {
      dictionaries.set(ns, dicts)
      return () => { dictionaries.delete(ns) }
    }),
  }
  let closeHandler: Boot['closeHandler']
  const openResourceIn = vi.fn()
  const sidebarRight = {
    openTabs: createSnapshotStore<readonly SidebarRightOpenTab[]>([]),
    openResourceIn,
    registerCloseHandler: vi.fn((_kind: string, handler: NonNullable<Boot['closeHandler']>) => {
      closeHandler = handler
      return () => { closeHandler = undefined }
    }),
  }
  const remote = fakeRemote(options)
  const commands = new MutableSessionEventSource()
  const sessionsList = createSnapshotStore<SessionListState>({
    ids: [], byId: {}, phase: 'ready', projectionsBySession: {},
  })
  ctx.provide('sidebarRightTabs', tabs as never)
  ctx.provide('slots', slots as never)
  ctx.provide('locale', locale as never)
  ctx.provide('sessions', { list: sessionsList, binding: vi.fn(() => ({ eventSource: commands })) } as never)
  ctx.provide('sidebarRight', sidebarRight as never)
  ctx.provide('remote', { officeDocument: remote.face } as never)
  ctx.provide('remote.officeDocument', remote.face as never)
  const fiber = ctx.plugin({ inject: [...inject], apply })
  onTestFinished(async () => { await fiber.dispose() })
  await fiber.await()
  return {
    tabs, registered, dictionaries, closeHandler, fiber, commands, completeCommand: remote.complete,
    rebindDocument: remote.rebindDocument, sessionsList, openResourceIn, warn,
  }
}

/** The face the office body registration injected for the fixture Session. */
function panelFace(registered: readonly Recorded[]): OfficePanelInjected {
  const entry = registered.find(candidate => candidate.name === 'sidebar.right.pane.tab')
  if (entry?.inject === undefined) throw new Error('office panel is not registered')
  return entry.inject(SESSION_ID) as OfficePanelInjected
}

interface PanelOptions {
  readonly value?: WorkspaceFileStat
  readonly title?: string
  readonly observedVersion?: string
  readonly dirty?: boolean
  readonly warned?: boolean
  readonly remote?: OfficeDocumentRemote
  readonly mount?: OfficePanelInjected['mountEditor']
  readonly onMarkDirty?: OfficePanelInjected['markTabDirty']
  readonly onDismissWarning?: OfficePanelInjected['dismissCloseWarning']
  readonly onClose?: () => void
}

function panelProps(options: PanelOptions = {}): OfficePanelProps {
  const adapter = createMockAdapter()
  const changes: OfficeTabChangeSnapshot = options.dirty === true || options.warned === true
    ? { [TAB_ID]: { dirty: options.dirty === true, warned: options.warned === true } }
    : {}
  return {
    useTabInfo: () => ({
      tab: {
        id: TAB_ID,
        contentId: ADDRESS,
        title: options.title ?? 'budget.xlsx',
        signal: SIGNAL,
        actions: { close: options.onClose ?? vi.fn(), openResource: vi.fn() },
      },
    }),
    useProjection: () => undefined,
    useRestore: (selector: (value: OfficeRestoreState) => unknown) => selector({ restored: [], missing: {} }),
    useResource: () => ({
      status: options.value === undefined ? 'loading' : 'live',
      value: options.value,
      failure: undefined,
    }),
    remote: options.remote ?? fakeRemote().face,
    mountEditor: options.mount ?? ((container, input) => adapter.mount(container, input)),
    attachCommandBridge: vi.fn(() => () => {}),
    markTabDirty: options.onMarkDirty ?? vi.fn(),
    dismissCloseWarning: options.onDismissWarning ?? vi.fn(),
    registerDraftFlush: vi.fn(() => () => {}),
    bindDocument: vi.fn(),
    documentIdAt: () => undefined,
    trackDocument: vi.fn(),
    forgetDocument: vi.fn(),
    observeFile: vi.fn(),
    markMissing: vi.fn(),
    rememberLegacySource: vi.fn(),
    dismissLegacyNotice: vi.fn(),
    restore: createOfficeRestore(),
    dismissRestoreNotice: vi.fn(),
    useSidebarTabs: (selector: (value: readonly SidebarRightOpenTab[]) => unknown) => selector([]),
    useLegacyNotice: (selector: (value: Record<string, never>) => unknown) => selector({}),
    useDocumentLocations: (selector: (value: Record<string, string>) => unknown) => selector({}),
    useOfficeTab: (selector: (value: OfficeTabChangeSnapshot) => unknown) => selector(changes),
    t: (key: OfficeEditorKey) => en[key],
  } as OfficePanelProps
}

describe('ui-office-editor apply', () => {
  it('registers the office type, its dictionaries, and the body, preview notice, title, and header seats under its id', async () => {
    const { tabs, registered, dictionaries } = await boot()
    const definition = tabs.get(OFFICE_KIND)
    expect(definition?.id).toBe(OFFICE_ID)
    expect(definition?.patterns).toEqual(['*.docx', '*.docm', '*.xlsx', '*.xlsm', '*.doc', '*.xls', '*.ppt'])
    expect(definition?.priority).toBe('builtin')
    expect(definition?.keepMounted).toBe(true)
    expect(dictionaries.get('officeEditor')).toEqual({ zh, en, ja, es, fr, de, ru, pt })
    expect(registered.map(entry => [entry.name, entry.key, entry.locale, entry.component])).toEqual([
      ['sidebar.right.pane.tab', OFFICE_ID, 'officeEditor', OfficePanel],
      ['sidebar.right.tab.document.office.notice', undefined, 'officeEditor', LegacyNotice],
      ['sidebar.right.pane.tab.title', OFFICE_ID, undefined, OfficeTitle],
      ['sidebar.right.pane.header', OFFICE_ID, 'officeEditor', OfficeHeader],
    ])
  })

  it('settles a Session document command through the officeDocument Remote', async () => {
    const { registered, commands, completeCommand } = await boot()
    const face = panelFace(registered)
    expect(face).toBeDefined()
    const apply = vi.fn(() => ({ status: 'applied' as const }))
    const target: OfficeCommandTarget = {
      documentId: 'document-1',
      version: () => 2,
      isOpen: () => true,
      isDirty: () => false,
      apply,
      snapshot: () => snapshot,
    }
    const detach = face.attachCommandBridge(SESSION_ID, target)
    commands.append({
      type: 'event',
      event: {
        type: 'document/command',
        seq: SessionSeq(1),
        time: 1,
        data: {
          requestId: 'r-1',
          documentId: brandString<DocumentId>('document-1'),
          operation: { kind: 'read' },
          fromVersion: 2,
        },
      },
    })
    expect(apply).not.toHaveBeenCalled()
    expect(completeCommand).toHaveBeenCalledWith(SESSION_ID, 'r-1', {
      status: 'read',
      snapshot,
      contentVersion: 2,
    })
    detach()
  })

  it('restores an active Session with no Office tab through the Session list', async () => {
    const { sessionsList, openResourceIn } = await boot()
    const documentId = brandString<DocumentId>(`${SESSION_ID}:work/report.docx`)
    const projection: DocumentProjectionView = {
      order: [documentId],
      documents: {
        [documentId]: {
          documentId, path: 'work/report.docx', format: 'docx', contentVersion: 0, status: 'open', unsupported: [],
        },
      },
    }
    const summary: SessionSummary = {
      id: SESSION_ID,
      displayTitle: 'Main',
      running: false,
      blank: false,
      updatedAt: 0,
      retainedBy: { mainView: 1 },
    }
    sessionsList.set({
      ids: [SESSION_ID],
      byId: { [SESSION_ID]: summary },
      phase: 'ready',
      projectionsBySession: {
        [SESSION_ID]: { values: { document: projection }, state: 'ready', error: null },
      },
    })

    expect(openResourceIn).toHaveBeenCalledWith(SESSION_ID, 'dsh-resource://file/session/s-1/work/report.docx')
  })

  it('records a document move observed through the tab file feed', async () => {
    const { registered, rebindDocument } = await boot()
    const face = panelFace(registered)
    const documentId = `${SESSION_ID}:work/budget.xlsx`
    face.trackDocument(SESSION_ID, documentId, 'work/budget.xlsx')
    face.observeFile(SESSION_ID, documentId, 'work/budget.xlsx', 'v1')
    face.observeFile(SESSION_ID, documentId, 'work/budget.xlsx', undefined)
    face.observeFile(SESSION_ID, documentId, 'work/renamed.xlsx', 'v1')

    await waitFor(() => {
      expect(rebindDocument).toHaveBeenCalledWith(SESSION_ID, documentId, 'work/renamed.xlsx')
    })
  })

  it('logs a refused move record without blocking the tab', async () => {
    const { registered, rebindDocument, warn } = await boot({ rebindFailure: true })
    const face = panelFace(registered)
    const documentId = `${SESSION_ID}:work/budget.xlsx`
    face.trackDocument(SESSION_ID, documentId, 'work/budget.xlsx')
    face.observeFile(SESSION_ID, documentId, 'work/budget.xlsx', 'v1')
    face.observeFile(SESSION_ID, documentId, 'work/budget.xlsx', undefined)
    face.observeFile(SESSION_ID, documentId, 'work/renamed.xlsx', 'v1')

    await waitFor(() => {
      expect(rebindDocument).toHaveBeenCalledOnce()
      expect(warn).toHaveBeenCalledWith(expect.stringContaining('could not record the move'))
    })
  })

  it('takes every registration back when the plugin is disposed', async () => {    const { tabs, registered, dictionaries, fiber } = await boot()
    await fiber.dispose()
    expect(tabs.get(OFFICE_KIND)).toBeUndefined()
    expect(registered).toEqual([])
    expect(dictionaries.size).toBe(0)
  })

  it('vetoes a dirty tab close and flags the panel prompt', async () => {
    const { registered, closeHandler } = await boot()
    const face = panelFace(registered)
    expect(face).toBeDefined()
    await face.remote.read(SESSION_ID, 'work/budget.xlsx')
    await face.remote.convertLegacy(SESSION_ID, 'work/legacy.doc')
    await face.remote.save(SESSION_ID, 'work/budget.xlsx', snapshot, 'xlsx', 'v1', { actor: 'user' })
    await face.remote.writeDraft(SESSION_ID, 'doc-1', 'work/budget.xlsx', 'v1', snapshot)
    await face.remote.readDraft(SESSION_ID, 'doc-1')
    await face.remote.clearDraft(SESSION_ID, 'doc-1')
    face.markTabDirty(TAB_ID, true)
    let warnedAtFlush: boolean | undefined
    const flush = vi.fn(() => { warnedAtFlush = face.hooks.officeTab.getSnapshot()[TAB_ID]?.warned })
    face.registerDraftFlush(TAB_ID, flush)
    expect(() => closeHandler?.(SESSION_ID, { id: TAB_ID, title: 'budget.xlsx', contentId: ADDRESS }))
      .toThrow('unsaved changes')
    expect(flush).toHaveBeenCalledOnce()
    expect(warnedAtFlush).toBe(false)
    expect(face.hooks.officeTab.getSnapshot()[TAB_ID]).toEqual({ dirty: true, warned: true })
    face.dismissCloseWarning(TAB_ID)
    expect(face.hooks.officeTab.getSnapshot()[TAB_ID]).toEqual({ dirty: true, warned: false })
    face.markTabDirty(TAB_ID, false)
    face.rememberLegacySource(ADDRESS, 'work/legacy.doc')
    expect(() => closeHandler?.(SESSION_ID, { id: TAB_ID, title: 'budget.xlsx', contentId: ADDRESS })).not.toThrow()
    expect(face.hooks.legacyNotice.getSnapshot()).toEqual({})
  })

  it('records a missing document fact without a warning', async () => {
    const { registered, warn } = await boot()
    const face = panelFace(registered)
    face.markMissing(SESSION_ID, `${SESSION_ID}:work/budget.xlsx`)
    await Promise.resolve()
    await Promise.resolve()
    expect(warn).not.toHaveBeenCalled()
  })

  it('logs a refused close or missing fact without blocking the tab', async () => {
    const { registered, closeHandler, warn } = await boot({ factFailure: true })
    const face = panelFace(registered)
    expect(() => closeHandler?.(SESSION_ID, { id: TAB_ID, title: 'budget.xlsx', contentId: ADDRESS })).not.toThrow()
    face.markMissing(SESSION_ID, `${SESSION_ID}:work/budget.xlsx`)
    await Promise.resolve()
    await Promise.resolve()
    expect(warn).toHaveBeenCalledTimes(2)
  })
})

describe('OfficePanel', () => {
  it('shows the loading line before the read settles', () => {
    const remote: OfficeDocumentRemote = {
      read: () => new Promise(() => {}),
      convertLegacy: vi.fn(),
      save: vi.fn(),
      ...idleDrafts(),
    }
    const view = render(<OfficePanel {...panelProps({ remote })} />)
    expect(view.getByText(en.loading)).toBeDefined()
  })

  it('reports a failed read with its localized reason', async () => {
    const remote: OfficeDocumentRemote = {
      read: async () => failure('office-document/out-of-scope'),
      convertLegacy: vi.fn(),
      save: vi.fn(),
      ...idleDrafts(),
    }
    const view = render(<OfficePanel {...panelProps({ remote, value: { absolutePath: '/work/budget.xlsx', version: 'v1' } })} />)
    expect(await view.findByText(en['error.outOfScope'])).toBeDefined()
  })

  it('mounts the adapter after a successful read and saves the live snapshot', async () => {
    const remote = fakeRemote()
    const adapter = createMockAdapter()
    const markDirty = vi.fn()
    const view = render(<OfficePanel {...panelProps({
      value: { absolutePath: '/work/budget.xlsx', version: 'v1' },
      remote: remote.face,
      mount: (container, input) => adapter.mount(container, input),
      onMarkDirty: markDirty,
    })} />)
    await waitFor(() => { expect(adapter.mounts).toHaveLength(1) })
    expect(adapter.mounts[0]?.kind).toBe('workbook')
    expect(adapter.mounts[0]?.snapshot).toBe(snapshot)
    adapter.setDirty(true)
    expect(markDirty).toHaveBeenCalledWith(TAB_ID, true)
    fireEvent.click(view.getByText(en.save))
    await waitFor(() => { expect(remote.save).toHaveBeenCalledOnce() })
    expect(remote.save.mock.calls[0]?.[4]).toBe('v1')
    await waitFor(() => { expect(markDirty).toHaveBeenCalledWith(TAB_ID, false) })
  })

  it('keeps save enabled when a read reports whole-file regeneration losses', async () => {
    const remote = fakeRemote()
    remote.read.mockResolvedValueOnce(success(readResult('v1', {
      unsupported: [{ kind: 'macro' }, { kind: 'chart', detail: 'Sheet1' }],
    })))
    const view = render(<OfficePanel {...panelProps({
      value: { absolutePath: '/work/budget.xlsx', version: 'v1' },
      remote: remote.face,
    })} />)
    await waitFor(() => { expect(remote.save).not.toHaveBeenCalled() })
    await enableSave(view)
    const save = view.container.querySelector('[data-office-save]')
    expect(save?.hasAttribute('disabled')).toBe(false)
    fireEvent.click(view.getByText(en.save))
    await waitFor(() => { expect(remote.save).toHaveBeenCalledOnce() })
  })

  it('keeps the save control enabled for a document or workbook loss a read reported', async () => {
    const remote = fakeRemote()
    remote.read.mockResolvedValueOnce(success(readResult('v1', {
      unsupported: [{ kind: 'drawing', detail: 'table-1' }, { kind: 'comment' }],
    })))
    const view = render(<OfficePanel {...panelProps({
      value: { absolutePath: '/work/budget.xlsx', version: 'v1' },
      remote: remote.face,
    })} />)
    await waitFor(() => { expect(remote.save).not.toHaveBeenCalled() })
    await enableSave(view)
    const save = view.container.querySelector('[data-office-save]')
    expect(save?.hasAttribute('disabled')).toBe(false)
    fireEvent.click(view.getByText(en.save))
    await waitFor(() => { expect(remote.save).toHaveBeenCalledOnce() })
  })

  it.each(PRESERVED_KINDS)(
    'marks preserved %s content with localized copy and keeps save enabled (SC-013)',
    async (kind) => {
      const remote = fakeRemote()
      remote.read.mockResolvedValueOnce(success(readResult('v1', { preserved: [kind] })))
      const view = render(<OfficePanel {...panelProps({
        value: { absolutePath: '/work/budget.xlsx', version: 'v1' },
        remote: remote.face,
      })} />)
      const marker = await waitFor(() => {
        const found = view.container.querySelector(`[data-office-preserved-feature="${kind}"]`)
        expect(found).not.toBeNull()
        return found!
      })
      const label = marker.textContent ?? ''
      expect(label).not.toBe('')
      expect(label).not.toBe(kind)
      expect(Object.values(en)).toContain(label)
      await enableSave(view)
      const save = view.container.querySelector('[data-office-save]')
      expect(save?.hasAttribute('disabled')).toBe(false)
    },
  )

  it('prompts instead of reloading when the file changes while dirty', async () => {
    const remote = fakeRemote()
    const adapter = createMockAdapter()
    const mountEditor: OfficePanelInjected['mountEditor'] = (container, input) => adapter.mount(container, input)
    const markDirty = vi.fn()
    const view = render(<OfficePanel {...panelProps({
      value: { absolutePath: '/work/budget.xlsx', version: 'v1' },
      observedVersion: 'v1',
      remote: remote.face,
      mount: mountEditor,
      onMarkDirty: markDirty,
    })} />)
    await waitFor(() => { expect(adapter.mounts).toHaveLength(1) })
    view.rerender(<OfficePanel {...panelProps({
      value: { absolutePath: '/work/budget.xlsx', version: 'v2' },
      observedVersion: 'v2',
      dirty: true,
      remote: remote.face,
      mount: mountEditor,
      onMarkDirty: markDirty,
    })} />)
    expect(await view.findByText(en.externalChange)).toBeDefined()
    expect(remote.read).toHaveBeenCalledOnce()
    fireEvent.click(view.getByText(en.keepEditing))
    expect(view.queryByText(en.externalChange)).toBeNull()
    view.rerender(<OfficePanel {...panelProps({
      value: { absolutePath: '/work/budget.xlsx', version: 'v3' },
      observedVersion: 'v3',
      dirty: true,
      remote: remote.face,
      mount: mountEditor,
      onMarkDirty: markDirty,
    })} />)
    fireEvent.click(await view.findByText(en.reload))
    await waitFor(() => { expect(remote.read).toHaveBeenCalledTimes(2) })
  })

  it('offers the save-or-discard prompt after a vetoed close', async () => {
    const remote = fakeRemote()
    const close = vi.fn()
    const dismiss = vi.fn()
    const markDirty = vi.fn()
    const view = render(<OfficePanel {...panelProps({
      value: { absolutePath: '/work/budget.xlsx', version: 'v1' },
      dirty: true,
      warned: true,
      remote: remote.face,
      onClose: close,
      onDismissWarning: dismiss,
      onMarkDirty: markDirty,
    })} />)
    expect(await view.findByText(en.closeWarning)).toBeDefined()
    fireEvent.click(view.getByText(en.cancel))
    expect(dismiss).toHaveBeenCalledWith(TAB_ID)
    fireEvent.click(view.getByText(en.discardAndClose))
    expect(markDirty).toHaveBeenCalledWith(TAB_ID, false)
    expect(dismiss).toHaveBeenCalledTimes(2)
    expect(close).toHaveBeenCalledOnce()
  })

  it('saves before closing from the close prompt', async () => {
    const remote = fakeRemote()
    const close = vi.fn()
    const view = render(<OfficePanel {...panelProps({
      value: { absolutePath: '/work/budget.xlsx', version: 'v1' },
      dirty: true,
      warned: true,
      remote: remote.face,
      onClose: close,
    })} />)
    await enableSave(view, '[data-office-save-close]')
    fireEvent.click(await view.findByText(en.saveAndClose))
    await waitFor(() => { expect(close).toHaveBeenCalledOnce() })
  })

  it('shows a save conflict and offers reload', async () => {
    const remote = fakeRemote()
    remote.save.mockResolvedValueOnce(failure('office-document/conflict'))
    const view = render(<OfficePanel {...panelProps({
      value: { absolutePath: '/work/budget.xlsx', version: 'v1' },
      remote: remote.face,
    })} />)
    await enableSave(view)
    fireEvent.click(await view.findByText(en.save))
    expect(await view.findByText(en['error.conflict'])).toBeDefined()
    fireEvent.click(view.getByText(en.reload))
    await waitFor(() => { expect(remote.read).toHaveBeenCalledTimes(2) })
  })

  it('shows a non-conflict save failure', async () => {
    const remote = fakeRemote()
    remote.save.mockResolvedValueOnce(failure('office-document/out-of-scope'))
    const view = render(<OfficePanel {...panelProps({
      value: { absolutePath: '/work/budget.xlsx', version: 'v1' },
      remote: remote.face,
    })} />)
    await enableSave(view)
    fireEvent.click(await view.findByText(en.save))
    expect(await view.findByText(en['error.outOfScope'])).toBeDefined()
  })

  it('reports a runtime that cannot start', async () => {
    const view = render(<OfficePanel {...panelProps({
      value: { absolutePath: '/work/budget.xlsx', version: 'v1' },
      mount: async (_container: HTMLElement, _input: OfficeMountInput) => { throw new Error('no canvas') },
    })} />)
    expect(await view.findByText(en.editorUnavailable)).toBeDefined()
  })

  it('disposes a runtime that resolves after the body unmounts', async () => {
    let resolve: (handle: Awaited<ReturnType<OfficePanelInjected['mountEditor']>>) => void = () => {}
    const dispose = vi.fn()
    const mount = vi.fn(() => new Promise<Awaited<ReturnType<OfficePanelInjected['mountEditor']>>>((done) => {
      resolve = done
    }))
    const view = render(<OfficePanel {...panelProps({
      value: { absolutePath: '/work/budget.xlsx', version: 'v1' },
      mount,
    })} />)
    await waitFor(() => { expect(mount).toHaveBeenCalledOnce() })
    view.unmount()
    resolve({
      dispose,
      getSnapshot: () => snapshot,
      apply: vi.fn(),
      undo: vi.fn(),
      redo: vi.fn(),
      isDirty: () => false,
      clearDirty: vi.fn(),
    })
    await waitFor(() => { expect(dispose).toHaveBeenCalledOnce() })
  })

  it('ignores a runtime failure that arrives after the body unmounts', async () => {
    let reject: (reason: unknown) => void = () => {}
    const mount = vi.fn(() => new Promise<Awaited<ReturnType<OfficePanelInjected['mountEditor']>>>((_done, fail) => {
      reject = fail
    }))
    const view = render(<OfficePanel {...panelProps({
      value: { absolutePath: '/work/budget.xlsx', version: 'v1' },
      mount,
    })} />)
    await waitFor(() => { expect(mount).toHaveBeenCalledOnce() })
    view.unmount()
    reject(new Error('late'))
    await Promise.resolve()
    await Promise.resolve()
  })

  it('disposes the runtime and clears dirty state when the body unmounts', async () => {
    const adapter = createMockAdapter()
    const markDirty = vi.fn()
    const view = render(<OfficePanel {...panelProps({
      value: { absolutePath: '/work/budget.xlsx', version: 'v1' },
      mount: (container, input) => adapter.mount(container, input),
      onMarkDirty: markDirty,
    })} />)
    await waitFor(() => { expect(adapter.mounts).toHaveLength(1) })
    view.unmount()
    expect(markDirty).toHaveBeenCalledWith(TAB_ID, false)
  })
})

describe('OfficeTitle', () => {
  it('renders the file type sheet before the captured tab title', () => {
    const props = { useTabInfo: () => ({ tab: { title: 'budget.xlsx' } }) } as OfficeTitleProps
    const view = render(<OfficeTitle {...props} />)
    expect(view.getByText('budget.xlsx')).toBeDefined()
  })
})
