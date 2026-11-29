import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { NativeCommandRunner } from '@forwork/native-command'
import { defaultWorkspaceDirectory, validateDocumentsDirectory } from '../src/default-directory.ts'

describe('system Documents directory', () => {
  it.each([
    ['darwin', '/Users/a/文档/\n', '/Users/a/文档/forwork/default-workspace', 'osascript'],
    ['win32', 'D:\\Redirected Documents\r\n', 'D:\\Redirected Documents\\forwork\\default-workspace', 'powershell.exe'],
    ['linux', '/home/a/My Documents\n', '/home/a/My Documents/forwork/default-workspace', 'xdg-user-dir'],
  ] as const)('uses the %s account directory and preserves spaces and Unicode', async (platform, stdout, path, command) => {
    const run = vi.fn<NativeCommandRunner>(async () => ({ stdout, stderr: '' }))
    const signal = new AbortController().signal
    await expect(defaultWorkspaceDirectory(undefined, signal, { platform, run })).resolves.toBe(path)
    expect(run).toHaveBeenCalledWith(command, expect.any(Array), signal, 'hidden')
  })

  it('uses the configured directory without a system lookup', async () => {
    const directory = mkdtempSync(join(tmpdir(), 'forwork-configured-documents-'))
    try {
      const run = vi.fn<NativeCommandRunner>()
      await expect(defaultWorkspaceDirectory(directory, new AbortController().signal, { run }))
        .resolves.toBe(join(directory, 'forwork', 'default-workspace'))
      expect(run).not.toHaveBeenCalled()
    } finally {
      rmSync(directory, { recursive: true, force: true })
    }
  })

  it.each(['', '\r\n', '/home/a\n'])('rejects an unavailable XDG directory %j', async (stdout) => {
    const run: NativeCommandRunner = async () => ({ stdout, stderr: '' })
    await expect(defaultWorkspaceDirectory(undefined, new AbortController().signal, { platform: 'linux', home: '/home/a', run }))
      .rejects.toThrow('unavailable')
  })

  it('propagates lookup failure and cancellation', async () => {
    const run: NativeCommandRunner = async () => { throw new Error('lookup denied') }
    await expect(defaultWorkspaceDirectory(undefined, new AbortController().signal, { platform: 'darwin', run }))
      .rejects.toThrow('lookup denied')
    await expect(defaultWorkspaceDirectory('/documents', AbortSignal.abort(), { platform: 'linux' }))
      .rejects.toThrow()
    await expect(defaultWorkspaceDirectory(undefined, new AbortController().signal, { platform: 'freebsd' }))
      .rejects.toThrow('unavailable')
  })

  it.each(['relative', 'C:relative', '\\rooted'])('rejects a Windows path without a fully qualified root: %s', (path) => {
    expect(() => validateDocumentsDirectory(path, 'win32')).toThrow('fully qualified')
  })

  it('accepts redirected UNC Documents directories', () => {
    expect(validateDocumentsDirectory('\\\\server\\share\\Documents', 'win32')).toBe('\\\\server\\share\\Documents')
    expect(() => validateDocumentsDirectory('relative', 'linux')).toThrow('fully qualified')
  })
})

describe('default Workspace parent', () => {
  const documentsDirectories: string[] = []

  afterEach(() => {
    for (const directory of documentsDirectories.splice(0)) rmSync(directory, { recursive: true, force: true })
  })

  function documentsDirectory(): string {
    const directory = mkdtempSync(join(tmpdir(), 'forwork-default-workspace-'))
    documentsDirectories.push(directory)
    return directory
  }

  it('resolves the ForWork-named parent for a new installation', async () => {
    const directory = documentsDirectory()
    await expect(defaultWorkspaceDirectory(directory, new AbortController().signal))
      .resolves.toBe(join(directory, 'forwork', 'default-workspace'))
    expect(existsSync(join(directory, 'deepseek-harness'))).toBe(false)
  })

  it('renames a legacy-only parent in place and preserves its contents', async () => {
    const directory = documentsDirectory()
    const legacy = join(directory, 'deepseek-harness')
    mkdirSync(join(legacy, 'default-workspace'), { recursive: true })
    writeFileSync(join(legacy, 'default-workspace', 'sentinel.txt'), 'preserved')

    await expect(defaultWorkspaceDirectory(directory, new AbortController().signal))
      .resolves.toBe(join(directory, 'forwork', 'default-workspace'))
    expect(existsSync(legacy)).toBe(false)
    expect(readFileSync(join(directory, 'forwork', 'default-workspace', 'sentinel.txt'), 'utf8')).toBe('preserved')
  })

  it('reports a parent it cannot inspect', async () => {
    const denied = Object.assign(new Error('denied'), { code: 'EACCES' })
    const lstat = vi.fn(async () => { throw denied })
    await expect(defaultWorkspaceDirectory('/documents', new AbortController().signal, {
      platform: 'linux',
      lstat,
    })).rejects.toThrow("cannot inspect Workspace directory '/documents/forwork'")
  })

  it('uses the current parent when a concurrent process wins the migration race', async () => {
    const existing = new Set(['/documents/deepseek-harness'])
    const lstat = async (path: string) => {
      if (!existing.has(path)) throw Object.assign(new Error('missing'), { code: 'ENOENT' })
      return {}
    }
    // The other process completes the same rename between our failed call and the re-inspection.
    const rename = async (from: string, to: string) => {
      existing.delete(from)
      existing.add(to)
      throw Object.assign(new Error('busy'), { code: 'EPERM' })
    }
    await expect(defaultWorkspaceDirectory('/documents', new AbortController().signal, {
      platform: 'linux',
      lstat,
      rename,
    })).resolves.toBe('/documents/forwork/default-workspace')
  })

  it('reports a legacy migration that leaves no current parent', async () => {
    const existing = new Set(['/documents/deepseek-harness'])
    const lstat = async (path: string) => {
      if (!existing.has(path)) throw Object.assign(new Error('missing'), { code: 'ENOENT' })
      return {}
    }
    const rename = async () => { throw Object.assign(new Error('locked'), { code: 'EPERM' }) }
    await expect(defaultWorkspaceDirectory('/documents', new AbortController().signal, {
      platform: 'linux',
      lstat,
      rename,
    })).rejects.toThrow("failed to migrate the legacy Workspace directory '/documents/deepseek-harness' to '/documents/forwork'")
  })

  it('uses the ForWork-named parent and leaves a co-existing legacy parent untouched', async () => {
    const directory = documentsDirectory()
    const legacy = join(directory, 'deepseek-harness')
    const current = join(directory, 'forwork')
    mkdirSync(join(legacy, 'default-workspace'), { recursive: true })
    writeFileSync(join(legacy, 'sentinel.txt'), 'legacy')
    mkdirSync(join(current, 'default-workspace'), { recursive: true })
    writeFileSync(join(current, 'sentinel.txt'), 'current')

    await expect(defaultWorkspaceDirectory(directory, new AbortController().signal))
      .resolves.toBe(join(current, 'default-workspace'))
    expect(readFileSync(join(legacy, 'sentinel.txt'), 'utf8')).toBe('legacy')
    expect(readFileSync(join(current, 'sentinel.txt'), 'utf8')).toBe('current')
  })
})
