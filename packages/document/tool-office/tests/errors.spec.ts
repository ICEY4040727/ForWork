/** Stable failure mapping, guarded execution, and document identity resolution. */
import { mkdir, mkdtemp, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { FsError } from '@forwork/fs'
import { OfficeExchangeError } from '@forwork/office-exchange'
import { SessionId } from '@forwork/session'
import { RemoteError } from '@forwork/typert-protocol'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import {
  confinePath,
  confineToolPath,
  documentIdFor,
  documentTarget,
} from '../src/documents.ts'
import {
  failure,
  guarded,
  mapFailure,
  mapFsFailure,
  mapRenderFailure,
  OfficeToolResultError,
} from '../src/errors.ts'

const SESSION = SessionId('session-1')
let root: string

beforeEach(async () => {
  root = await mkdtemp(join(tmpdir(), 'dsh-tool-office-paths-'))
})
afterEach(async () => {
  await rm(root, { recursive: true, force: true })
})

describe('failure mapping', () => {
  it('keeps a tool refusal and its optional detail', () => {
    expect(mapFailure(new OfficeToolResultError('pending-edits', 'save first'))).toEqual({
      status: 'error',
      code: 'pending-edits',
      message: 'save first',
    })
    expect(failure('conflict', 'stale', { currentVersion: 2 })).toEqual({
      status: 'error',
      code: 'conflict',
      message: 'stale',
      currentVersion: 2,
    })
    expect(failure('unsupported-feature', 'macro', { features: [{ kind: 'macro' }] })).toMatchObject({
      features: [{ kind: 'macro' }],
    })
  })

  it.each([
    ['office-document/conflict', 'conflict'],
    ['office-document/unsupported-feature', 'unsupported-feature'],
    ['office-document/unsupported-format', 'unsupported-feature'],
    ['office-document/out-of-scope', 'out-of-scope'],
    ['office-document/not-found', 'document-missing'],
    ['office-document/bound-exceeded', 'bound-exceeded'],
    ['office-document/conversion-failed', 'conversion-failed'],
  ] as const)('maps Remote %s to %s', (remote, code) => {
    expect(mapFailure(new RemoteError(remote, 'remote failure', { path: 'x' })).code).toBe(code)
  })

  it.each([
    ['gateway/internal', 'conversion-failed'],
    ['gateway/bad-request', 'conversion-failed'],
  ] as const)('maps Remote %s to %s', (remote, code) => {
    expect(mapFailure(new RemoteError(remote, 'remote failure', {})).code).toBe(code)
  })

  it('rethrows a cancelled Remote call so the executor owns cancellation', () => {
    const cause = new RemoteError('gateway/cancelled', 'cancelled', {})
    expect(() => mapFailure(cause)).toThrow(cause)
  })

  it.each([
    ['unsupported-feature', 'unsupported-feature'],
    ['unsupported-format', 'unsupported-feature'],
    ['too-large', 'bound-exceeded'],
    ['out-of-scope', 'out-of-scope'],
    ['conversion-failed', 'conversion-failed'],
    ['not-implemented', 'conversion-failed'],
  ] as const)('maps Exchange %s to %s', (exchange, code) => {
    expect(mapFailure(new OfficeExchangeError(exchange, 'exchange failure')).code).toBe(code)
  })

  it('rethrows an unclassified failure', () => {
    const cause = new Error('unexpected')
    expect(() => mapFailure(cause)).toThrow(cause)
  })

  it('returns a refused step through guarded', async () => {
    await expect(guarded(async () => { throw new OfficeToolResultError('timeout', 'no answer') })).resolves.toEqual({
      status: 'error',
      code: 'timeout',
      message: 'no answer',
    })
    await expect(guarded(async () => ({ status: 'ok' as const, value: 1 }))).resolves.toEqual({ status: 'ok', value: 1 })
  })
})

describe('filesystem failure mapping', () => {
  it.each([
    ['FS_NOT_OBSERVED', 'destination-exists'],
    ['FS_STALE_VERSION', 'conflict'],
    ['FS_SANDBOX_DENIED', 'out-of-scope'],
    ['FS_PERMISSION_DENIED', 'out-of-scope'],
    ['FS_NOT_FOUND', 'invalid-request'],
    ['FS_NOT_DIRECTORY', 'invalid-request'],
    ['FS_IO_ERROR', 'write-failed'],
  ] as const)('maps fs %s to %s', (fsCode, code) => {
    expect(mapFsFailure(new FsError('fs failure', fsCode))).toEqual({
      status: 'error',
      code,
      message: 'fs failure',
    })
  })

  it('rethrows an unmapped filesystem code', () => {
    const cause = new FsError('too large', 'FS_TOO_LARGE')
    expect(() => mapFsFailure(cause)).toThrow(cause)
  })

  it('rethrows a non-filesystem failure', () => {
    const cause = new Error('unexpected')
    expect(() => mapFsFailure(cause)).toThrow(cause)
  })
})

describe('render failure mapping', () => {
  it.each([
    ['unavailable', 'unavailable'],
    ['unsupported-format', 'unsupported-format'],
    ['source-changed', 'source-changed'],
    ['input-too-large', 'bound-exceeded'],
    ['output-too-large', 'output-too-large'],
    ['invalid-document', 'conversion-failed'],
    ['invalid-output', 'conversion-failed'],
    ['timeout', 'timeout'],
  ] as const)('maps document-render/failed %s to %s', (reason, code) => {
    expect(mapRenderFailure(new RemoteError('document-render/failed', 'render failed', { reason }))).toEqual({
      status: 'error',
      code,
      message: 'render failed',
    })
  })

  it('maps a vanished source to document-missing', () => {
    expect(mapRenderFailure(new RemoteError('workspace-file/not-found', 'no entry', { path: 'a.docx' }))).toEqual({
      status: 'error',
      code: 'document-missing',
      message: 'no entry',
    })
  })

  it.each(['failed', 'busy'] as const)('rethrows an unmapped render reason %s', (reason) => {
    const cause = new RemoteError('document-render/failed', 'render failed', { reason })
    expect(() => mapRenderFailure(cause)).toThrow(cause)
  })

  it('rethrows a cancelled render so the executor owns cancellation', () => {
    const cause = new RemoteError('gateway/cancelled', 'cancelled', {})
    expect(() => mapRenderFailure(cause)).toThrow(cause)
  })

  it('rethrows an unclassified Remote failure', () => {
    const cause = new RemoteError('gateway/internal', 'boom', {})
    expect(() => mapRenderFailure(cause)).toThrow(cause)
  })

  it('rethrows a non-Remote failure', () => {
    const cause = new Error('unexpected')
    expect(() => mapRenderFailure(cause)).toThrow(cause)
  })
})

describe('document identity and confinement', () => {
  it('builds and splits the Session-scoped identity', () => {
    expect(documentIdFor(SESSION, 'reports/q1.xlsx')).toBe('session-1:reports/q1.xlsx')
    const target = documentTarget('session-1:reports/q1.xlsx', SESSION, root)
    expect(target.documentId).toBe('session-1:reports/q1.xlsx')
    expect(target.path).toBe('reports/q1.xlsx')
    expect(target.absolutePath).toBe(join(root, 'reports/q1.xlsx'))
  })

  it('refuses an identity from another Session and an empty path', () => {
    expect(() => documentTarget('session-2:q1.xlsx', SESSION, root)).toThrow(OfficeToolResultError)
    expect(() => documentTarget('session-1:', SESSION, root)).toThrow(/names no path/)
  })

  it('confines paths to the workspace root', async () => {
    await mkdir(join(root, 'reports'), { recursive: true })
    await writeFile(join(root, 'reports', 'q1.xlsx'), 'x')
    await expect(confinePath(join(root, 'reports', 'q1.xlsx'), root)).resolves.toBe(join(root, 'reports', 'q1.xlsx'))
    await expect(confineToolPath('reports/q1.xlsx', root)).resolves.toBe(join(root, 'reports', 'q1.xlsx'))
    await expect(confineToolPath('../outside.xlsx', root)).rejects.toThrow(OfficeExchangeError)
  })
})
