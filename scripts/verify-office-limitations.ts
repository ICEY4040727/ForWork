/**
 * Doc-sync gate for the public Known Limitations record
 * (`docs/user/guide/office-limitations.md`, Spec 003). It reads the record's
 * single fenced `json` block, validates the closed nine residual class ids and
 * every entry's fields, then checks each entry against the corpus: every
 * fixture must exist under `packages/document/office-exchange/tests/fixtures/`,
 * every test must resolve to a real vitest title in the named spec file, every
 * refusal element token must appear in the entry, every declared token must
 * appear in the entry's prose section, no residual construct may be described
 * as editable, and the formula entry must carry no delivery promise.
 *
 * The delivery-blocklist is intentionally conservative (it is also documented
 * in the prose below): any future form of delivery phrasing must be vetted
 * here before the record may use it.
 */

import { readFile } from 'node:fs/promises'
import { resolve } from 'node:path'
import ts from 'typescript'
import { markdownFences, markdownHeadingLines, markdownProseLines, parseMarkdown } from './markdown.ts'

/** Repository root default: the parent of `scripts/`. */
const DEFAULT_REPO_ROOT = resolve(import.meta.dirname, '..')

/** Record page default path, relative to `repoRoot`. */
const DEFAULT_PAGE_PATH = 'docs/user/guide/office-limitations.md'

/** Fixture directory, relative to `repoRoot`. */
const FIXTURE_DIR = 'packages/document/office-exchange/tests/fixtures'

/**
 * The nine residual class ids, in the closed order of `ResidualClassId`
 * (`packages/document/office-exchange/src/types.ts`). The record must contain
 * exactly these, once each, and in this order.
 */
export const RESIDUAL_CLASS_IDS: readonly string[] = [
  'rich-text-shared-string-cell',
  'rich-text-inline-string-cell',
  'mixed-text-and-image',
  'mixed-text-and-object',
  'mixed-text-and-field',
  'body-content-control',
  'inline-content-control',
  'field',
  'formula',
] as const

/**
 * Canonical refusal element tokens per class. These come from the outcome
 * matrix in `specs/003-rich-text-formula-preserve/contracts/edit-or-refuse.contract.md`
 * and the storage-form column of `specs/003-rich-text-formula-preserve/data-model.md`.
 * Every token a class refuses must appear in that entry's `elements` list.
 */
export const CLASS_ELEMENT_TOKENS: Readonly<Record<string, readonly string[]>> = {
  'rich-text-shared-string-cell': ['rich-text shared string'],
  'rich-text-inline-string-cell': ['rich inline text'],
  'mixed-text-and-image': ['w:drawing', 'w:pict'],
  'mixed-text-and-object': ['w:object'],
  'mixed-text-and-field': ['w:fldChar', 'w:instrText'],
  'body-content-control': ['w:sdt'],
  'inline-content-control': ['w:sdt'],
  field: ['w:fldSimple', 'w:fldChar', 'w:instrText'],
  formula: ['m:oMath', 'm:oMathPara'],
}

/**
 * Explicit delivery-claim patterns the formula entry may not contain. This is
 * an intentionally conservative blocklist: when a new way of saying "ships",
 * "is planned", or "is coming" appears in the formula prose or JSON fields, it
 * must be added here in the same reviewed change that adds the claim to the
 * record. Plain descriptive language ("preserved when untouched and refused
 * when its paragraph is edited", "assessed in the feasibility validation") does
 * not match any of these.
 */
export const DELIVERY_CLAIM_PATTERNS: readonly RegExp[] = [
  /\b(?:20\d\d)\b/u, // a calendar year, e.g. "in 2027" or "Q1 2027"
  /\bwill ship\b/u,
  /\bshipping\b/u,
  /\bwill deliver\b/u,
  /\bdelivery\b/u,
  /\bscheduled\b/u,
  /\bplanned\b/u,
  /\b(?:on the )?roadmap\b/u,
  /\bon track\b/u,
  /\brelease\b/u,
  /\btarget(?:s|ed|ing)?\b/u,
  /\bQ[1-4]\b/u,
  /\bcoming soon\b/u,
  /\bcoming\b/u,
  /\bdate(?:s|d|ing)?\b/u,
  /\btimeline\b/u,
  /\bETA\b/u,
]

/**
 * Prose phrases that claim a residual construct can be edited. `editable: true`
 * on an entry is a hard failure regardless; these catch a row whose prose
 * fields (construct/outcome/reason/alternative) or prose section describe
 * editability while keeping the `editable` field honest. Each pattern is
 * negation-safe: "not editable", "non-editable", and "cannot be edited" do not
 * match any of them.
 */
export const EDITABLE_CLAIM_PATTERNS: readonly RegExp[] = [
  /\bcan be edited\b/u,
  /\bis editable\b/u,
  /\bare editable\b/u,
  /\bbecomes? editable\b/u,
  /\bremains editable\b/u,
  /\beditable input\b/u,
  /\btext[- ]editable\b/u,
  /\byou can edit\b/u,
  /\bediting is (?:available|supported|enabled)\b/u,
  /\beditability\b/u,
]

/** A single actionable gate problem, in stable, deterministic order. */
export interface OfficeLimitationsProblem {
  /** Stable machine-readable problem code. */
  readonly code:
    | 'missing-page'
    | 'no-json-block'
    | 'invalid-json'
    | 'header-schemaVersion'
    | 'header-generatedFor'
    | 'header-locales'
    | 'header-feasibilityRef'
    | 'missing-class'
    | 'extra-class'
    | 'duplicate-class'
    | 'out-of-order-class'
    | 'entry-fields'
    | 'empty-elements'
    | 'missing-element-token'
    | 'prose-missing-element'
    | 'missing-fixture'
    | 'unknown-test'
    | 'editable-true'
    | 'editable-claim'
    | 'formula-delivery-claim'
  /** Human- and machine-readable description naming the offending entry/class. */
  readonly message: string
}

/** Options accepted by {@link verifyOfficeLimitations}. */
export interface OfficeLimitationsOptions {
  /** Markdown page path, default `docs/user/guide/office-limitations.md`. */
  readonly pagePath?: string | undefined
  /** Repository root, default the parent of `scripts/`. */
  readonly repoRoot?: string | undefined
}

/** One parsed entry from the record's JSON block. */
interface ParsedEntry {
  readonly classId: unknown
  readonly construct: unknown
  readonly outcome: unknown
  readonly reason: unknown
  readonly alternative: unknown
  readonly elements: unknown
  readonly fixture: unknown
  readonly test: unknown
  readonly editable: unknown
}

/** A fully validated entry. */
interface ValidEntry {
  readonly classId: string
  readonly construct: string
  readonly outcome: string
  readonly reason: string
  readonly alternative: string
  readonly elements: readonly string[]
  readonly fixture: string
  readonly test: string
  readonly editable: boolean
}

const isObject = (value: unknown): value is Record<string, unknown> =>
  typeof value === 'object' && value !== null

const isRecordArray = (value: unknown): value is readonly unknown[] => Array.isArray(value)

const isStringArray = (value: unknown): value is readonly string[] =>
  isRecordArray(value) && value.every(item => typeof item === 'string')

function isEntry(value: unknown): value is ParsedEntry {
  return isObject(value)
}

/**
 * Coerce a parsed JSON value to a structurally valid row. All nine fields must
 * be present and well-typed (`entry-fields` problems are reported separately).
 * `editable` is kept as the authored boolean so the gate can distinguish a
 * `true` field from a prose claim.
 */
function toValidEntry(value: ParsedEntry): ValidEntry | undefined {
  const entries: Record<string, unknown> = {
    classId: value.classId,
    construct: value.construct,
    outcome: value.outcome,
    reason: value.reason,
    alternative: value.alternative,
    fixture: value.fixture,
    test: value.test,
  }
  for (const entry of Object.values(entries)) {
    if (typeof entry !== 'string' || entry.length === 0) return undefined
  }
  if (!isStringArray(value.elements) || value.elements.length === 0) return undefined
  if (typeof value.editable !== 'boolean') return undefined
  return {
    classId: value.classId as string,
    construct: value.construct as string,
    outcome: value.outcome as string,
    reason: value.reason as string,
    alternative: value.alternative as string,
    elements: value.elements,
    fixture: value.fixture as string,
    test: value.test as string,
    editable: value.editable,
  }
}

/**
 * Collect every full vitest test title in a spec source: the describe chain
 * joined by ` › `. Handles flat `it` calls (chain length 0), nested `describe`
 * blocks, the `it('title', { timeout }, fn)` overload, and
 * `describe.each`/`it.each`/`test.each` parametrization. Titles are the exact
 * vitest headers — a record's `test` value must match one of them verbatim.
 * Template-literal or `.each` placeholder titles (containing `\${` or `%s`)
 * cannot resolve to one exact title and are skipped. Returns `null` when the
 * source cannot be parsed.
 */
export function vitestTestTitles(source: string): readonly string[] | null {
  const sf = ts.createSourceFile('titles.ts', source, ts.ScriptTarget.Latest, true)
  const titles: string[] = []
  const chain: string[] = []

  /** The dotted call name, e.g. `describe` or `test.each`, or undefined. */
  function callName(expr: ts.Expression): string | undefined {
    if (ts.isIdentifier(expr)) return expr.text
    if (ts.isPropertyAccessExpression(expr)) {
      const base = ts.isIdentifier(expr.expression)
        ? expr.expression.text
        : ts.isPropertyAccessExpression(expr.expression)
          ? callName(expr.expression)
          : undefined
      return base === undefined ? expr.name.text : `${base}.${expr.name.text}`
    }
    return undefined
  }

  function visit(node: ts.Node): void {
    if (!ts.isCallExpression(node)) {
      ts.forEachChild(node, visit)
      return
    }
    const callee = node.expression
    let name = callName(callee)
    // `describe.each([...])('title', fn)`: the outer call's callee is itself a
    // call; surface the .each name from its inner callee.
    if (name === undefined && ts.isCallExpression(callee)) {
      name = callName(callee.expression)
    }
    if (name === undefined || !/^(?:describe|describe\.each|it|it\.each|test|test\.each)$/u.test(name)) {
      ts.forEachChild(node, visit)
      return
    }
    const args = [...node.arguments]
    const titleExpr = args[0]
    if (titleExpr === undefined) {
      ts.forEachChild(node, visit)
      return
    }
    const title = ts.isStringLiteral(titleExpr)
      ? titleExpr.text
      : ts.isNoSubstitutionTemplateLiteral(titleExpr)
        ? titleExpr.text
        : undefined
    if (title === undefined || /\$\{/u.test(title)) {
      ts.forEachChild(node, visit)
      return
    }
    if (name.startsWith('describe')) {
      chain.push(title)
      ts.forEachChild(node, visit)
      chain.pop()
      return
    }
    // it / it.each / test / test.each: record the full title and stop descending.
    titles.push(chain.length === 0 ? title : `${joinTitles()} › ${title}`)
  }

  /** The current describe chain joined by the vitest ` › ` separator. */
  function joinTitles(): string {
    return chain.join(' › ')
  }

  visit(sf)
  return titles
}

/**
 * Remove the negated editability phrases a record is allowed to say, so the
 * affirmative claim scan below sees only positive prose. "not editable",
 * "non-editable", and "cannot be edited" never count as a claim.
 */
function stripNegatedEditability(text: string): string {
  return text
    .replace(/\bnot\s+(?:be\s+)?editable\b/gi, ' ')
    .replace(/\bnon[- ]editable\b/gi, ' ')
    .replace(/\b(?:cannot|can't)\s+be\s+edited\b/gi, ' ')
    .replace(/\bcannot\s+edit\b/gi, ' ')
}

/**
 * Collect the prose lines of a page indexed by source line. Returns the raw
 * line text keyed by its 1-based source line, so a `## <classId>` heading can
 * slice exactly the lines of its section.
 */
function proseLinesByIndex(source: string): ReadonlyMap<number, string> {
  const lines = new Map<number, string>()
  for (const line of markdownProseLines(source)) lines.set(line.index, line.raw)
  return lines
}

/** Whether a heading text is exactly a class id (`## <classId>`). */
function isHeading(text: string, classId: string): boolean {
  return text.trim() === classId
}

/**
 * Verify one public Known Limitations record page in one repository tree.
 * @param options - optional `pagePath` (default `docs/user/guide/office-limitations.md`)
 * and `repoRoot` (default the parent of `scripts/`).
 * @returns every problem found, in stable order; an empty list passes.
 */
export async function verifyOfficeLimitations(
  options: OfficeLimitationsOptions = {},
): Promise<readonly OfficeLimitationsProblem[]> {
  const repoRoot = options.repoRoot ?? DEFAULT_REPO_ROOT
  const pagePath = options.pagePath ?? DEFAULT_PAGE_PATH
  const pageAbsolute = resolve(repoRoot, pagePath)
  const problems: OfficeLimitationsProblem[] = []

  let source: string
  try {
    source = await readFile(pageAbsolute, 'utf8')
  } catch {
    return [{ code: 'missing-page', message: `missing office-limitations page: ${pageAbsolute}` }]
  }

  const fences = markdownFences(source)
  const jsonFence = fences.find(fence => fence.lang === 'json')
  if (jsonFence === undefined) {
    return [{ code: 'no-json-block', message: `${pagePath}: no fenced json block found (expected the first fenced json block)` }]
  }

  let parsed: unknown
  try {
    parsed = JSON.parse(jsonFence.code)
  } catch (error) {
    const detail = error instanceof Error ? error.message : String(error)
    return [{ code: 'invalid-json', message: `${pagePath}: json block (fence at line ${String(jsonFence.line)}) does not parse: ${detail}` }]
  }

  if (!isObject(parsed) || parsed.generatedFor === undefined) {
    return [{ code: 'invalid-json', message: `${pagePath}: json block is not an object with a generatedFor field (is it the KnownLimitationsRecord?)` }]
  }
  if (parsed.schemaVersion !== 1) {
    problems.push({ code: 'header-schemaVersion', message: `${pagePath}: schemaVersion must be 1, got ${JSON.stringify(parsed.schemaVersion)}` })
  }
  if (parsed.generatedFor !== '003-rich-text-formula-preserve') {
    problems.push({ code: 'header-generatedFor', message: `${pagePath}: generatedFor must be "003-rich-text-formula-preserve", got ${JSON.stringify(parsed.generatedFor)}` })
  }
  const locales = parsed.locales
  if (!Array.isArray(locales) || locales.length !== 2 || locales[0] !== 'en' || locales[1] !== 'zh') {
    problems.push({ code: 'header-locales', message: `${pagePath}: locales must be ["en","zh"], got ${JSON.stringify(locales)}` })
  }
  const feasibilityRef = parsed.feasibilityRef
  if (typeof feasibilityRef !== 'string' || feasibilityRef.length === 0) {
    problems.push({ code: 'header-feasibilityRef', message: `${pagePath}: feasibilityRef must be a non-empty string naming the feasibility report` })
  }

  // Closed-set cardinality and order.
  const rawEntries = parsed.entries
  if (!isRecordArray(rawEntries)) {
    problems.push({ code: 'entry-fields', message: `${pagePath}: entries must be an array` })
    return problems
  }
  const classIdCounts = new Map<string, number>()
  for (const entry of rawEntries) {
    if (!isEntry(entry)) continue
    const classId = typeof entry.classId === 'string' ? entry.classId : undefined
    if (classId === undefined) continue
    classIdCounts.set(classId, (classIdCounts.get(classId) ?? 0) + 1)
  }
  for (const classId of RESIDUAL_CLASS_IDS) {
    const count = classIdCounts.get(classId) ?? 0
    if (count === 0) problems.push({ code: 'missing-class', message: `missing class ${classId}: the closed residual set requires exactly one entry for it` })
    else if (count > 1) problems.push({ code: 'duplicate-class', message: `duplicate class ${classId}: found ${String(count)} entries, expected exactly one` })
  }
  for (const classId of classIdCounts.keys()) {
    if (!RESIDUAL_CLASS_IDS.includes(classId)) {
      problems.push({ code: 'extra-class', message: `extra class ${classId}: not in the closed residual set (${RESIDUAL_CLASS_IDS.join(', ')})` })
    }
  }
  const orderedIds = rawEntries
    .filter(isEntry)
    .map(entry => entry.classId)
    .filter((classId): classId is string => typeof classId === 'string')
    .filter(classId => RESIDUAL_CLASS_IDS.includes(classId))
  const expected = RESIDUAL_CLASS_IDS.filter(classId => classIdCounts.get(classId) === 1)
  if (expected.length > 1 && !expected.every((classId, index) => orderedIds[index] === classId)) {
    problems.push({
      code: 'out-of-order-class',
      message: `${pagePath}: entries must appear in the closed order ${expected.join(', ')}`,
    })
  }

  // Per-entry checks.
  const validById = new Map<string, ValidEntry>()
  for (const [index, value] of rawEntries.entries()) {
    const label = `${pagePath}: entry #${String(index)} (${isObject(value) && 'classId' in value ? JSON.stringify(value.classId) : '<no classId>'})`
    if (!isEntry(value)) {
      problems.push({ code: 'entry-fields', message: `${label} is not an object entry` })
      continue
    }
    const valid = toValidEntry(value)
    if (valid === undefined) {
      problems.push({
        code: 'entry-fields',
        message: `${label}: every entry needs non-empty string construct, outcome, reason, alternative, fixture, test, a non-empty string[] elements, and editable: false`,
      })
      continue
    }
    validById.set(valid.classId, valid)

    // Elements coverage.
    const requiredTokens = CLASS_ELEMENT_TOKENS[valid.classId] ?? []
    for (const token of requiredTokens) {
      if (!valid.elements.includes(token)) {
        problems.push({
          code: 'missing-element-token',
          message: `${valid.classId}: elements must include ${token} (every refusal element token for the class is required)`,
        })
      }
    }

    // Fixture existence.
    const fixtureAbsolute = resolve(repoRoot, FIXTURE_DIR, valid.fixture)
    try {
      await readFile(fixtureAbsolute)
    } catch {
      problems.push({
        code: 'missing-fixture',
        message: `${valid.classId}: fixture ${valid.fixture} does not exist under ${FIXTURE_DIR}/`,
      })
    }

    // Test resolution: `<spec path> › <exact test title>`.
    const sepIndex = valid.test.indexOf(' › ')
    if (sepIndex <= 0) {
      problems.push({
        code: 'unknown-test',
        message: `${valid.classId}: test value must be "<spec path> › <exact test title>" with a " › " separator, got ${JSON.stringify(valid.test)}`,
      })
      continue
    }
    const specPath = valid.test.slice(0, sepIndex)
    const titleOnly = valid.test.slice(sepIndex + ' › '.length)
    const specAbsolute = resolve(repoRoot, specPath)
    let specSource: string
    try {
      specSource = await readFile(specAbsolute, 'utf8')
    } catch {
      problems.push({ code: 'unknown-test', message: `${valid.classId}: spec file does not exist: ${specPath}` })
      continue
    }
    const titles = vitestTestTitles(specSource)
    if (titles === null || !titles.includes(titleOnly)) {
      problems.push({
        code: 'unknown-test',
        message: `${valid.classId}: no vitest test ${JSON.stringify(titleOnly)} in ${specPath} (full resolved titles use the describe chain joined by " › " matching ${JSON.stringify(valid.test)})`,
      })
    }
  }

  // Prose checks against the plain-language sections.
  const tree = parseMarkdown(source)
  const headings = markdownHeadingLines(source, tree)
  const proseByIndex = proseLinesByIndex(source)

  const headingFor = new Map<string, string>()
  for (const entry of validById.values()) {
    const target = headings.filter(heading => heading.depth === 2 && isHeading(heading.text, entry.classId)).at(-1)
    if (target === undefined) continue
    // Slice prose from the heading's source line onward and cut at the next h2.
    let next: number | undefined
    for (const heading of headings) {
      if (heading.depth === 2 && heading.index > target.index) {
        next = heading.index
        break
      }
    }
    const selected: string[] = []
    for (let lineNo = target.index; next === undefined || lineNo < next; lineNo += 1) {
      const raw = proseByIndex.get(lineNo)
      if (raw !== undefined) selected.push(raw)
      if (next === undefined && lineNo > target.index + 2000) break
    }
    headingFor.set(entry.classId, selected.join('\n'))
  }

  // Every declared element token in the entry prose section.
  for (const entry of validById.values()) {
    const section = headingFor.get(entry.classId)
    if (section === undefined) {
      problems.push({
        code: 'prose-missing-element',
        message: `${entry.classId}: no prose h2 section \`## ${entry.classId}\` names the construct`,
      })
      continue
    }
    const sectionText = section.toLowerCase()
    for (const token of entry.elements) {
      const needle = token.toLowerCase()
      if (!sectionText.includes(needle)) {
        problems.push({
          code: 'prose-missing-element',
          message: `${entry.classId}: the performance h2 section prose must name ${token} (declared in the entry's elements)`,
        })
      }
    }
  }

  // No residual construct is described as editable: first the `editable` field,
  // then the JSON entry fields, then each prose section. Only an affirmative
  // claim fails — "not editable" / "non-editable" / "cannot be edited" are the
  // documented denial and never count.
  for (const entry of validById.values()) {
    if (entry.editable) {
      problems.push({
        code: 'editable-true',
        message: `${entry.classId}: editable must be false; no residual class is editable in this increment`,
      })
    }
    const fieldProse = [entry.construct, entry.outcome, entry.reason, entry.alternative].join('\n')
    const stripped = stripNegatedEditability(fieldProse)
    for (const pattern of EDITABLE_CLAIM_PATTERNS) {
      if (pattern.test(stripped)) {
        problems.push({
          code: 'editable-claim',
          message: `${entry.classId}: prose claims editability ("${pattern.source}") — the record only ever says a residual construct is carried when untouched and refused when edited`,
        })
        break
      }
    }
  }
  for (const entry of validById.values()) {
    const section = headingFor.get(entry.classId)
    if (section === undefined) continue
    const stripped = stripNegatedEditability(section)
    for (const pattern of EDITABLE_CLAIM_PATTERNS) {
      if (pattern.test(stripped)) {
        problems.push({
          code: 'editable-claim',
          message: `${entry.classId}: the prose section claims editability ("${pattern.source}") — no residual class is editable in this increment`,
        })
        break
      }
    }
  }

  // The formula entry carries no delivery promise.
  const formula = validById.get('formula')
  if (formula !== undefined) {
    const formulaFields = [formula.construct, formula.outcome, formula.reason, formula.alternative].join('\n')
    const formulaSection = headingFor.get('formula') ?? formulaFields
    for (const pattern of DELIVERY_CLAIM_PATTERNS) {
      if (pattern.test(formulaSection) || pattern.test(formulaFields)) {
        problems.push({
          code: 'formula-delivery-claim',
          message: `formula: the entry makes a delivery promise matching "${pattern.source}" — the formula record is an assessment, never a capability, and contains no date or shipping language`,
        })
        break
      }
    }
    // The record's own feasibilityRef path must not itself be a delivery claim.
    if (typeof feasibilityRef === 'string') {
      for (const pattern of DELIVERY_CLAIM_PATTERNS) {
        if (pattern.test(feasibilityRef)) {
          problems.push({
            code: 'formula-delivery-claim',
            message: `formula: feasibilityRef ${JSON.stringify(feasibilityRef)} matches delivery pattern "${pattern.source}"`,
          })
          break
        }
      }
    }
  }

  return problems
}

/** Run the gate against the real record and exit nonzero on any problem. */
function main(): void {
  const pagePath = process.argv[2] === undefined ? undefined : process.argv[2]
  void verifyOfficeLimitations({ pagePath, repoRoot: DEFAULT_REPO_ROOT }).then((problems) => {
    if (problems.length > 0) {
      console.error(`verify-office-limitations: ${String(problems.length)} violation(s):`)
      for (const problem of problems) console.error(`  [${problem.code}] ${problem.message}`)
      process.exitCode = 1
      return
    }
    console.log(`verify-office-limitations: ${pagePath ?? DEFAULT_PAGE_PATH} conforms.`)
  })
}

if (process.argv[1] && import.meta.filename === resolve(process.argv[1])) main()
