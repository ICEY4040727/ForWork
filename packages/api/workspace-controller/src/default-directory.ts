/** Resolve the Host account's Documents directory for first-use Workspace creation. */

import { lstat, rename } from 'node:fs/promises'
import { homedir } from 'node:os'
import { posix, win32 } from 'node:path'
import { runNativeCommand, type NativeCommandRunner } from '@forwork/native-command'
import { DEFAULT_WORKSPACE_DIRECTORY } from './default-workspace.ts'

/** Parent directory of the first-use Workspace under Documents, matching the `forwork` CLI and npm scope. */
const WORKSPACE_PARENT_DIRECTORY = 'forwork'

/** Parent directory created by releases before the ForWork rename, migrated in place. */
const LEGACY_WORKSPACE_PARENT_DIRECTORY = 'deepseek-harness'

/** Platform observations replaceable in directory-resolution tests. */
interface DocumentsDirectoryInternals {
  readonly platform?: NodeJS.Platform
  readonly home?: string
  readonly run?: NativeCommandRunner
  readonly lstat?: (path: string) => Promise<unknown>
  readonly rename?: (from: string, to: string) => Promise<void>
}

/**
 * Validate a configured or OS-returned Documents path without resolving it against cwd.
 * @param directory - fully qualified directory spelling.
 * @param platform - Host platform.
 * @returns the normalized directory.
 */
export function validateDocumentsDirectory(directory: string, platform: NodeJS.Platform = process.platform): string {
  const paths = platform === 'win32' ? win32 : posix
  const root = paths.parse(directory).root
  if (!paths.isAbsolute(directory) || (platform === 'win32' && (root === '\\' || root === '/'))) {
    throw new Error(`Documents directory must be fully qualified: '${directory}'`)
  }
  return paths.normalize(directory)
}

/**
 * Test whether a path exists without following a final symlink.
 * @param path - absolute path to inspect.
 * @param stat - filesystem observation, replaceable in tests.
 * @returns whether the path exists.
 */
async function pathExists(
  path: string,
  stat: (path: string) => Promise<unknown> = lstat,
): Promise<boolean> {
  try {
    await stat(path)
    return true
  } catch (error) {
    if (isNotFoundError(error)) return false
    throw new Error(`cannot inspect Workspace directory '${path}'`, { cause: error })
  }
}

/**
 * Recognize the only filesystem failure that means "absent".
 * @param error - failure raised by a filesystem call.
 * @returns whether the error is `ENOENT`.
 */
function isNotFoundError(error: unknown): boolean {
  return typeof error === 'object' && error !== null && 'code' in error && error.code === 'ENOENT'
}

/**
 * Resolve the Workspace parent directory, renaming the pre-ForWork directory in place.
 * When both directories exist, the current one is authoritative and the legacy one is
 * left untouched. A rename that loses a cross-process race still yields the current
 * directory because the other process completed the same migration.
 * @param documentsDirectory - validated parent of the Workspace parent.
 * @param paths - path implementation for the Host platform.
 * @param stat - filesystem observation, replaceable in tests.
 * @param move - directory rename, replaceable in tests.
 * @returns the absolute current parent directory.
 */
async function resolveWorkspaceParent(
  documentsDirectory: string,
  paths: typeof posix,
  stat: (path: string) => Promise<unknown>,
  move: (from: string, to: string) => Promise<void>,
): Promise<string> {
  const current = paths.join(documentsDirectory, WORKSPACE_PARENT_DIRECTORY)
  if (await pathExists(current, stat)) return current
  const legacy = paths.join(documentsDirectory, LEGACY_WORKSPACE_PARENT_DIRECTORY)
  if (!(await pathExists(legacy, stat))) return current
  try {
    await move(legacy, current)
  } catch (error) {
    if (!(await pathExists(current, stat))) {
      throw new Error(
        `failed to migrate the legacy Workspace directory '${legacy}' to '${current}'`,
        { cause: error },
      )
    }
    // Another process completed the same rename; the current directory is authoritative.
  }
  return current
}

/**
 * Resolve the first-use directory on the Host without creating files. A legacy
 * `<Documents>/deepseek-harness` parent is renamed in place when the current
 * `forwork` parent is absent, so existing workspaces keep their contents.
 * @param documentsDirectory - explicit deployment override for the system Documents directory.
 * @param signal - caller lifetime and lookup deadline.
 * @param internals - platform facts and native command runner.
 * @returns the absolute candidate path.
 */
export async function defaultWorkspaceDirectory(
  documentsDirectory: string | undefined,
  signal: AbortSignal,
  internals: DocumentsDirectoryInternals = {},
): Promise<string> {
  const platform = internals.platform ?? process.platform
  const paths = platform === 'win32' ? win32 : posix
  signal.throwIfAborted()
  let directory = documentsDirectory
  if (directory === undefined) {
    const run = internals.run ?? runNativeCommand
    let stdout: string
    switch (platform) {
      case 'darwin':
        ({ stdout } = await run('osascript', [
          '-e', 'POSIX path of (path to documents folder from user domain without folder creation)',
        ], signal, 'hidden'))
        break
      case 'win32':
        ({ stdout } = await run('powershell.exe', [
          '-NoLogo', '-NoProfile', '-NonInteractive', '-Command',
          '[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false); '
          + '[Environment]::GetFolderPath([Environment+SpecialFolder]::MyDocuments, '
          + '[Environment+SpecialFolderOption]::DoNotVerify)',
        ], signal, 'hidden'))
        break
      case 'linux':
        ({ stdout } = await run('xdg-user-dir', ['DOCUMENTS'], signal, 'hidden'))
        break
      default:
        throw new Error(`system Documents directory is unavailable on ${platform}`)
    }
    directory = stdout.replace(/[\r\n]+$/, '')
    // XDG reports the home directory when this user directory is disabled.
    if (directory === '' || (platform === 'linux' && paths.normalize(directory) === (internals.home ?? homedir()))) {
      throw new Error('system Documents directory is unavailable')
    }
  }
  directory = validateDocumentsDirectory(directory, platform)
  signal.throwIfAborted()
  const parent = await resolveWorkspaceParent(
    directory,
    paths,
    internals.lstat ?? lstat,
    internals.rename ?? rename,
  )
  signal.throwIfAborted()
  return paths.join(parent, DEFAULT_WORKSPACE_DIRECTORY)
}
