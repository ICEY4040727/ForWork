/**
 * Regression coverage for the Known Limitations gate
 * (`scripts/verify-office-limitations.ts`, Spec 003). The gate reads one public
 * record page, so every case in this suite writes a self-contained Markdown
 * page into a temp directory and runs the pure `verifyOfficeLimitations`
 * function against it (with the real repository root, so fixture and test
 * resolution exercise the actual `packages/document/office-exchange` corpus).
 */

import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { describe, expect, it, onTestFinished } from 'vitest'
import { verifyOfficeLimitations, vitestTestTitles } from './verify-office-limitations.ts'

/** A scratch root for one test; removed on completion whatever the outcome. */
function pageRoot(): string {
  const root = mkdtempSync(join(tmpdir(), 'dsh-office-limitations-'))
  onTestFinished(() => {
    rmSync(root, { recursive: true, force: true })
  })
  return root
}

/** Write a page (relative to `root`) and return its absolute path. */
function writePage(root: string, markdown: string): string {
  const absolute = join(root, 'docs', 'user', 'guide', 'office-limitations.md')
  mkdirSync(dirname(absolute), { recursive: true })
  writeFileSync(absolute, markdown, 'utf8')
  return absolute
}

/** The real repo root, so `fixture`/`test` values resolve against the corpus. */
const REPO_ROOT = resolve(import.meta.dirname, '..')

/**
 * Assert the gate reported exactly one problem with this code and message
 * fragment. Each case below is designed to fire one code, and going through a
 * helper keeps the assertion typed: an inline `expect.objectContaining` with
 * `expect.stringContaining` widens to `any` and trips the unsafe-assignment rule.
 */
async function expectProblem(pagePath: string, code: string, messagePart: string): Promise<void> {
  const problems = await verifyOfficeLimitations({ pagePath, repoRoot: REPO_ROOT })
  expect(problems).toHaveLength(1)
  expect(problems[0]?.code).toBe(code)
  expect(problems[0]?.message).toContain(messagePart)
}

/**
 * A fully conforming base row for one residual class: real element tokens, real
 * corpus fixture, and the exact vitest title that proves the outcome. Every test
 * starts from these nine rows and overrides exactly the dimension it exercises,
 * so only the intended problem can fire.
 */
interface ModelRow {
  readonly classId: string
  readonly elements: readonly string[]
  readonly fixture: string
  readonly test: string
}

const MODEL: Record<string, ModelRow> = {
  'rich-text-shared-string-cell': {
    classId: 'rich-text-shared-string-cell',
    elements: ['rich-text shared string'],
    fixture: 'preserve-rich-text-shared.xlsx',
    test: 'packages/document/office-exchange/tests/xlsx-splice.spec.ts › writeWorkbookFromSource › refuses a rich-text shared string cell whose text changes',
  },
  'rich-text-inline-string-cell': {
    classId: 'rich-text-inline-string-cell',
    elements: ['rich inline text'],
    fixture: 'preserve-rich-text-inline.xlsx',
    test: 'packages/document/office-exchange/tests/xlsx-splice.spec.ts › writeWorkbookFromSource › refuses a rich inline-text cell whose text changes',
  },
  'mixed-text-and-image': {
    classId: 'mixed-text-and-image',
    elements: ['w:drawing', 'w:pict'],
    fixture: 'preserve-mixed-run.docx',
    test: 'packages/document/office-exchange/tests/docx-splice.spec.ts › writeDocumentFromSource › re-emits a raw drawing block exactly once inside an edited paragraph',
  },
  'mixed-text-and-object': {
    classId: 'mixed-text-and-object',
    elements: ['w:object'],
    fixture: 'preserve-embedded-object.docx',
    test: 'packages/document/office-exchange/tests/docx-splice.spec.ts › writeDocumentFromSource › preserves a run-level object exactly once through an edit',
  },
  'mixed-text-and-field': {
    classId: 'mixed-text-and-field',
    elements: ['w:fldChar', 'w:instrText'],
    fixture: 'preserve-field.docx',
    test: 'packages/document/office-exchange/tests/detect.spec.ts › coupled construct classification › finds field markers nested in a run without naming the run or text',
  },
  'body-content-control': {
    classId: 'body-content-control',
    elements: ['w:sdt'],
    fixture: 'preserve-content-control.docx',
    test: 'packages/document/office-exchange/tests/write-postcondition.spec.ts › refuses a content control that wraps the edited text',
  },
  'inline-content-control': {
    classId: 'inline-content-control',
    elements: ['w:sdt'],
    fixture: 'preserve-content-control.docx',
    test: 'packages/document/office-exchange/tests/detect.spec.ts › reports a content control as preserved and its wrap as coupled',
  },
  field: {
    classId: 'field',
    elements: ['w:fldSimple', 'w:fldChar', 'w:instrText'],
    fixture: 'preserve-field.docx',
    test: 'packages/document/office-exchange/tests/write-postcondition.spec.ts › refuses a field whose preserved anchor would not survive the edit',
  },
  formula: {
    classId: 'formula',
    elements: ['m:oMath', 'm:oMathPara'],
    fixture: 'preserve-formula.docx',
    test: 'packages/document/office-exchange/tests/write-postcondition.spec.ts › refuses an edit to the paragraph that carries inline math',
  },
}

/** A conforming base for an id outside the model (used by the extra-class case). */
function fallbackRow(classId: string): { readonly elements: readonly string[]; readonly fixture: string; readonly test: string } {
  return {
    elements: [classId],
    fixture: 'preserve-field.docx',
    test: 'packages/document/office-exchange/tests/detect.spec.ts › reports every preserved construct class carried by package entries',
  }
}

/**
 * Build a `KnownLimitationsRecord` JSON block from partial rows. Each row starts
 * from its model base (or the fallback) and overrides the named fields, so a row
 * keeps every conforming dimension it does not touch.
 */
function recordJson(
  rows: readonly (Partial<Record<string, unknown>> & { readonly classId: string })[],
  header: Record<string, unknown> = {},
): string {
  const entries = rows.map((row) => {
    const base = MODEL[row.classId] ?? { classId: row.classId, ...fallbackRow(row.classId) }
    const entry: Record<string, unknown> = {
      classId: row.classId,
      construct: `construct for ${row.classId}`,
      outcome: `outcome for ${row.classId}`,
      reason: `reason for ${row.classId}`,
      alternative: `alternative for ${row.classId}`,
      elements: [...base.elements],
      fixture: base.fixture,
      test: base.test,
      editable: false,
    }
    for (const [key, value] of Object.entries(row)) {
      if (key !== 'classId') entry[key] = value
    }
    return entry
  })
  const record: Record<string, unknown> = {
    schemaVersion: 1,
    generatedFor: '003-rich-text-formula-preserve',
    locales: ['en', 'zh'],
    feasibilityRef: 'specs/003-rich-text-formula-preserve/validation/feasibility-validation.md',
    entries,
  }
  for (const [key, value] of Object.entries(header)) record[key] = value
  return JSON.stringify(record, null, 2)
}

/** The closed nine class ids in their closed order. */
const NINE: readonly string[] = [
  'rich-text-shared-string-cell',
  'rich-text-inline-string-cell',
  'mixed-text-and-image',
  'mixed-text-and-object',
  'mixed-text-and-field',
  'body-content-control',
  'inline-content-control',
  'field',
  'formula',
]

/**
 * Nine `## <classId>` sections. Each section names its class id and every
 * element token the entry declares, satisfying the prose-must-name-elements
 * contract exactly as the real page must.
 */
function proseFor(rows: readonly (Partial<Record<string, unknown>> & { readonly classId: string })[]): string {
  return rows
    .map((row) => {
      const base = MODEL[row.classId] ?? { classId: row.classId, ...fallbackRow(row.classId) }
      const elements = Array.isArray(row.elements) ? row.elements : base.elements
      return [
        `## ${row.classId}`,
        '',
        `This section names ${row.classId} and its refusal elements ${elements.join(', ')}.`,
        '',
      ].join('\n')
    })
    .join('\n')
}

/** A page that is conforming on every non-target dimension. */
function passingPage(rows: readonly (Partial<Record<string, unknown>> & { readonly classId: string })[]): string {
  return [
    '# Office Limitations',
    '',
    '```json',
    recordJson(rows),
    '```',
    '',
    proseFor(rows),
  ].join('\n')
}

describe('verify-office-limitations', () => {
  it('accepts a complete, conforming record built from the real closed set', async () => {
    const root = pageRoot()
    const rows = NINE.map(classId => ({ classId }))
    const page = writePage(root, passingPage(rows))

    expect(await verifyOfficeLimitations({ pagePath: page, repoRoot: REPO_ROOT })).toEqual([])
  })

  it('reports a missing class id', async () => {
    const root = pageRoot()
    const rows = NINE.filter(id => id !== 'field').map(classId => ({ classId }))
    const page = writePage(root, passingPage(rows))

    await expectProblem(page, 'missing-class', 'field')
  })

  it('reports a duplicate class id', async () => {
    const root = pageRoot()
    const rows = [...NINE.map(classId => ({ classId })), { classId: 'formula' }]
    const page = writePage(root, passingPage(rows))

    await expectProblem(page, 'duplicate-class', 'formula')
  })

  it('reports an extra class id outside the closed set', async () => {
    const root = pageRoot()
    const rows = [...NINE.map(classId => ({ classId })), { classId: 'not-a-residual-class' }]
    const page = writePage(root, passingPage(rows))

    await expectProblem(page, 'extra-class', 'not-a-residual-class')
  })

  it('reports a missing fixture file', async () => {
    const root = pageRoot()
    const rows: (Partial<Record<string, unknown>> & { readonly classId: string })[] = NINE.map(classId => ({ classId }))
    rows[3] = { classId: 'mixed-text-and-object', fixture: 'never-built.docx' }
    const page = writePage(root, passingPage(rows))

    await expectProblem(page, 'missing-fixture', 'never-built.docx')
  })

  it('reports a test title that does not resolve in the named spec file', async () => {
    const root = pageRoot()
    const rows: (Partial<Record<string, unknown>> & { readonly classId: string })[] = NINE.map(classId => ({ classId }))
    rows[0] = {
      classId: 'rich-text-shared-string-cell',
      test: 'packages/document/office-exchange/tests/docx-splice.spec.ts › a test that does not exist',
    }
    const page = writePage(root, passingPage(rows))

    await expectProblem(page, 'unknown-test', 'a test that does not exist')
  })

  it('reports a formula entry with editable set to true', async () => {
    const root = pageRoot()
    const rows: (Partial<Record<string, unknown>> & { readonly classId: string })[] = NINE.map(classId => ({ classId }))
    rows[8] = { classId: 'formula', editable: true }
    const page = writePage(root, passingPage(rows))

    await expectProblem(page, 'editable-true', 'formula')
  })

  it('reports a prose claim of editability even while editable stays false', async () => {
    const root = pageRoot()
    const rows: (Partial<Record<string, unknown>> & { readonly classId: string })[] = NINE.map(classId => ({ classId }))
    rows[8] = { classId: 'formula', outcome: 'inline math such as m:oMath is text-editable here' }
    const page = writePage(root, passingPage(rows))

    await expectProblem(page, 'editable-claim', 'formula')
  })

  it('reports a formula entry carrying a delivery promise', async () => {
    const root = pageRoot()
    const rows: (Partial<Record<string, unknown>> & { readonly classId: string })[] = NINE.map(classId => ({ classId }))
    rows[8] = { classId: 'formula', alternative: 'editable formula support will ship in Q1 2027' }
    const page = writePage(root, passingPage(rows))

    await expectProblem(page, 'formula-delivery-claim', 'delivery promise')
  })

  it('allows the documented negative editability and delivery-free phrasing', async () => {
    const root = pageRoot()
    const rows: (Partial<Record<string, unknown>> & { readonly classId: string })[] = NINE.map(classId => ({ classId }))
    rows[8] = {
      classId: 'formula',
      outcome: 'inline math is not editable in this increment',
      reason: 'math is a residual representation whose outcome is assessed in the feasibility report',
    }
    const page = writePage(root, passingPage(rows))

    expect(await verifyOfficeLimitations({ pagePath: page, repoRoot: REPO_ROOT })).toEqual([])
  })

  it('reports a record whose page is unreadable', async () => {
    const root = pageRoot()
    const missing = join(root, 'no', 'such', 'page.md')

    await expectProblem(missing, 'missing-page', 'missing office-limitations page')
  })

  it('extracts full vitest titles including the describe chain', () => {
    const source = String.raw`describe('suite A', () => { describe('suite B', () => { it('deep title', () => {}); }); test.each(['x'])('each title', (x) => {}); }); it('top title', () => {});`
    const titles = vitestTestTitles(source)

    expect(titles).toEqual([
      'suite A › suite B › deep title',
      'suite A › each title',
      'top title',
    ])
  })
})
