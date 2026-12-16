/** Acceptance and rejection coverage for the MIT and Apache-2.0 notice gate. */

import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { describe, expect, it, onTestFinished } from 'vitest'
import { inspectLicenseNotices } from './verify-license-notices.ts'

const NOTICES = 'THIRD_PARTY_NOTICES.md'

const MIT_LICENSE = [
  'MIT License',
  '',
  'Permission is hereby granted, free of charge, to any person obtaining a copy.',
  '',
].join('\n')

const NOTICE_INTRO = '# Third-Party Notices\n\nForWork is licensed under [MIT](LICENSE).\n'

const VENDORED_SECTION = [
  '## Vendored source (`vendor/`)',
  '',
  '| Package | Upstream name | Source | License |',
  '| --- | --- | --- | --- |',
  '| `@forwork/cordis` | `cordis` | [vendor/cordis](vendor/cordis/) | MIT |',
  '| `@forwork/cosmokit` | `cosmokit` | [vendor/cosmokit](vendor/cosmokit/) | MIT |',
  '',
].join('\n')

const RUNTIME_SECTION = [
  '## Runtime npm dependencies',
  '',
  '| Package | License |',
  '| --- | --- |',
  '| [`@univerjs/core`](https://github.com/dream-num/univer) | Apache-2.0 |',
  '',
].join('\n')

const VALID_NOTICES = `${NOTICE_INTRO}\n${VENDORED_SECTION}\n${RUNTIME_SECTION}`

function write(root: string, file: string, text: string): void {
  const full = join(root, file)
  mkdirSync(dirname(full), { recursive: true })
  writeFileSync(full, text)
}

/** Write a workspace whose declared @univerjs/core dependency matches the runtime notice. */
function createRoot(notices = VALID_NOTICES): string {
  const root = mkdtempSync(join(tmpdir(), 'forwork-license-notices-'))
  onTestFinished(() => { rmSync(root, { recursive: true, force: true }) })
  write(root, NOTICES, notices)
  write(root, 'LICENSE', MIT_LICENSE)
  write(root, 'package.json', `${JSON.stringify({ name: 'fixture-root', private: true, workspaces: ['packages/*/*'] }, null, 2)}\n`)
  write(root, 'packages/document/office/package.json', `${JSON.stringify({
    name: '@forwork/office-document',
    dependencies: { '@univerjs/core': '^0.10.0' },
  }, null, 2)}\n`)
  return root
}

describe('inspectLicenseNotices', () => {
  it('accepts the MIT harness base and Apache-2.0 editor core notices', () => {
    expect(inspectLicenseNotices(createRoot())).toEqual({
      vendoredPackageCount: 2,
      univerPackageCount: 1,
      failures: [],
    })
  })

  it('rejects a missing MIT harness base statement', () => {
    const root = createRoot(`# Third-Party Notices\n\n${VENDORED_SECTION}\n${RUNTIME_SECTION}`)

    expect(inspectLicenseNotices(root).failures).toEqual([
      `${NOTICES}: does not state the MIT license for the harness base.`,
    ])
  })

  it('rejects a missing MIT license text', () => {
    const root = createRoot()
    rmSync(join(root, 'LICENSE'))

    expect(inspectLicenseNotices(root).failures).toEqual([
      'LICENSE: missing; the MIT harness base license text is not committed.',
    ])
  })

  it('rejects a vendored harness section without the @forwork/cordis MIT notice', () => {
    const vendored = VENDORED_SECTION.replace('| `@forwork/cordis` | `cordis` | [vendor/cordis](vendor/cordis/) | MIT |\n', '')
    const root = createRoot(`${NOTICE_INTRO}\n${vendored}\n${RUNTIME_SECTION}`)

    expect(inspectLicenseNotices(root).failures).toEqual([
      `${NOTICES}: the vendored harness section has no @forwork/cordis MIT notice entry.`,
    ])
  })

  it('rejects a vendored entry whose license is not MIT', () => {
    const vendored = VENDORED_SECTION.replace(
      '| `@forwork/cordis` | `cordis` | [vendor/cordis](vendor/cordis/) | MIT |',
      '| `@forwork/cordis` | `cordis` | [vendor/cordis](vendor/cordis/) | Apache-2.0 |',
    )
    const root = createRoot(`${NOTICE_INTRO}\n${vendored}\n${RUNTIME_SECTION}`)

    expect(inspectLicenseNotices(root).failures).toEqual([
      `${NOTICES}: vendored harness package @forwork/cordis declares Apache-2.0; expected MIT.`,
    ])
  })

  it('rejects a missing Apache-2.0 editor core notice', () => {
    const runtime = RUNTIME_SECTION.replace(
      '| [`@univerjs/core`](https://github.com/dream-num/univer) | Apache-2.0 |\n',
      '',
    )
    const root = createRoot(`${NOTICE_INTRO}\n${VENDORED_SECTION}\n${runtime}`)

    expect(inspectLicenseNotices(root).failures).toEqual([
      `${NOTICES}: the runtime notice list has no entry for @univerjs/core; the Apache-2.0 editor core notice is missing.`,
    ])
  })

  it('rejects an editor core notice whose license is not Apache-2.0', () => {
    const runtime = RUNTIME_SECTION.replace(
      '| [`@univerjs/core`](https://github.com/dream-num/univer) | Apache-2.0 |',
      '| [`@univerjs/core`](https://github.com/dream-num/univer) | MIT |',
    )
    const root = createRoot(`${NOTICE_INTRO}\n${VENDORED_SECTION}\n${runtime}`)

    expect(inspectLicenseNotices(root).failures).toEqual([
      `${NOTICES}: runtime @univerjs/core is listed as MIT; expected Apache-2.0.`,
    ])
  })

  it('rejects a root without the committed notice list', () => {
    const root = createRoot()
    rmSync(join(root, NOTICES))

    expect(inspectLicenseNotices(root)).toEqual({
      vendoredPackageCount: 0,
      univerPackageCount: 0,
      failures: [`${NOTICES}: missing; the packaged notice list is not committed.`],
    })
  })
})
