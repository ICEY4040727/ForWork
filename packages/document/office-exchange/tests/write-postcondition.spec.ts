/**
 * Contract: the Host save boundary refuses only an edit that intersects a
 * coupled construct. Preserved content the writer can carry — macros, tracked
 * changes, charts, comments elsewhere — never refuses a save by itself, and a
 * refusal names the construct, leaves the source byte-identical, and appends no
 * save fact.
 */
import { createHash } from 'node:crypto'
import { copyFile, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { strToU8, unzipSync, zipSync } from 'fflate'
import type { IDocumentData } from '@univerjs/core'
import { Context } from '@forwork/cordis'
import { LocalFileSystem } from '@forwork/fs-local'
import SessionStore, { SessionId } from '@forwork/session'
import type { SessionEvent } from '@forwork/session'
import { documentIdFor, foldDocumentProjection } from '@forwork/session-document'
import type { DocumentProjectionState } from '@forwork/session-document'
import type { JsonValue } from '@forwork/util-values'
import { afterEach, beforeEach, expect, it } from 'vitest'
import LocalOfficeExchange, { type OfficeDocumentSnapshot } from '../src/index.ts'
import { readDocumentWithSource, writeDocumentFromSource } from '../src/provider/docx.ts'

const FIXTURES = fileURLToPath(new URL('./fixtures/', import.meta.url))
const scope = { sessionId: SessionId('office-write-postcondition'), workspaceRoot: '' }
const signal = new AbortController().signal

let ctx: Context
let root: string
const events: SessionEvent[] = []

beforeEach(async () => {
  root = await mkdtemp(join(tmpdir(), 'dsh-office-write-postcondition-'))
  scope.workspaceRoot = root
  events.length = 0
  ctx = new Context()
  await ctx.plugin(LocalFileSystem, { cwd: root })
  await ctx.plugin(SessionStore)
  const session = ctx.sessions.create(scope.sessionId, { meta: { cwd: root } })
  ctx.on('session/event', (subject, event) => {
    if (subject === session) events.push(event)
  })
  await ctx.plugin(LocalOfficeExchange)
})

afterEach(async () => {
  await ctx.fiber.dispose()
  await rm(root, { recursive: true, force: true })
})

async function copyFixture(name: string): Promise<string> {
  await copyFile(join(FIXTURES, name), join(root, name))
  return name
}

function hashOf(bytes: Uint8Array): string {
  return createHash('sha256').update(bytes).digest('hex')
}

function jsonObject(value: JsonValue | undefined): Record<string, JsonValue> {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) throw new Error('expected a JSON object')
  return value
}

function documentBody(snapshot: OfficeDocumentSnapshot): Record<string, JsonValue> {
  if (snapshot.kind !== 'document') throw new Error('expected a document snapshot')
  return jsonObject(jsonObject(snapshot.data)['body'])
}

function documentStream(snapshot: OfficeDocumentSnapshot): string {
  const stream = documentBody(snapshot)['dataStream']
  if (typeof stream !== 'string') throw new Error('expected a document data stream')
  return stream
}

/** One worksheet of a workbook snapshot, keyed by model sheet id (`sheet-N`). */
function workbookSheet(snapshot: OfficeDocumentSnapshot, sheetId: string): Record<string, JsonValue> {
  if (snapshot.kind !== 'workbook') throw new Error('expected a workbook snapshot')
  const sheets = jsonObject(jsonObject(snapshot.data)['sheets'])
  const sheet = sheets[sheetId]
  if (sheet === undefined) throw new Error(`workbook has no ${sheetId}`)
  return jsonObject(sheet)
}

/** One cell's model object, keyed by zero-based row and column. */
function workbookCell(sheet: Record<string, JsonValue>, row: number, column: number): Record<string, JsonValue> {
  const rows = jsonObject(sheet['cellData'])
  const cells = rows[String(row)]
  if (cells === undefined) throw new Error(`workbook has no cellData row ${String(row)}`)
  const cell = jsonObject(cells)[String(column)]
  if (cell === undefined) throw new Error(`workbook has no column ${String(column)} in row ${String(row)}`)
  return jsonObject(cell)
}

/** Seed the workbook display name a hand-built fixture without a doc title never supplies. */
function ensureWorkbookName(snapshot: OfficeDocumentSnapshot, name: string): void {
  const data = jsonObject(snapshot.data)
  if (typeof data['name'] !== 'string') data['name'] = name
}

function entryOf(bytes: Uint8Array, name: string): Uint8Array {
  const entry = unzipSync(bytes)[name]
  if (entry === undefined) throw new Error(`package has no ${name}`)
  return entry
}

function openedDocuments(): DocumentProjectionState {
  let state: DocumentProjectionState = { order: [], documents: {} }
  for (const event of events) state = foldDocumentProjection(state, event)
  return state
}

function saveFacts(): readonly SessionEvent[] {
  return events.filter(event => event.type === 'document/save')
}

type RefusalErrorCode = 'unsupported-feature' | 'office-document/unsupported-feature'

interface RefusalPostconditionOptions {
  readonly path: string
  readonly source: Uint8Array
  readonly elements: readonly string[]
  readonly attempt: () => Promise<unknown>
  readonly code?: RefusalErrorCode | undefined
  readonly documentId?: string | undefined
  readonly contentVersion?: number | undefined
}

/** Assert that a save attempt refuses with every named construct and leaves file and session state unchanged. */
async function expectRefusedSave(options: RefusalPostconditionOptions): Promise<Error> {
  expect(options.elements.length).toBeGreaterThan(0)
  const expectedHash = hashOf(options.source)
  const code: RefusalErrorCode = options.code ?? 'office-document/unsupported-feature'

  let rejected = false
  let caught: unknown
  try {
    await options.attempt()
  } catch (error: unknown) {
    rejected = true
    caught = error
  }

  expect(rejected).toBe(true)
  expect(caught).toBeInstanceOf(Error)
  if (!(caught instanceof Error)) throw new Error('expected refusal to reject with an Error')
  expect(caught).toMatchObject({ code })
  for (const element of options.elements) {
    expect(caught.message).toContain(element)
  }

  expect(hashOf(await readFile(join(root, options.path)))).toBe(expectedHash)
  expect(saveFacts()).toHaveLength(0)
  if (options.documentId !== undefined || options.contentVersion !== undefined) {
    const documentId = options.documentId ?? documentIdFor(scope.sessionId, options.path)
    expect(openedDocuments().documents[documentId]?.contentVersion).toBe(options.contentVersion ?? 0)
  }
  return caught
}

function contentStartOf(stream: string, breakIndex: number): number {
  let index = breakIndex
  while (index > 0) {
    const previous = stream[index - 1]
    if (previous === '\r' || previous === '\n' || previous === '\x0F' || previous === '\x1C') break
    index -= 1
  }
  return index
}

/** Replace one text range and shift the model offsets the edit moves. */
function spliceStory(body: Record<string, JsonValue>, start: number, end: number, text: string): void {
  const stream = typeof body['dataStream'] === 'string' ? body['dataStream'] : ''
  const delta = text.length - (end - start)
  const deltaStart = start + text.length
  body['dataStream'] = stream.slice(0, start) + text + stream.slice(end)
  const paragraphs = Array.isArray(body['paragraphs']) ? body['paragraphs'] : []
  for (const entry of paragraphs) {
    const paragraph = jsonObject(entry)
    const index = paragraph['startIndex']
    if (typeof index === 'number' && index >= end) paragraph['startIndex'] = index + delta
  }
  const sections = Array.isArray(body['sectionBreaks']) ? body['sectionBreaks'] : []
  for (const entry of sections) {
    const section = jsonObject(entry)
    const index = section['startIndex']
    if (typeof index === 'number' && index >= end) section['startIndex'] = index + delta
  }
  const tables = Array.isArray(body['tables']) ? body['tables'] : []
  for (const entry of tables) {
    const table = jsonObject(entry)
    const startIndex = table['startIndex']
    const endIndex = table['endIndex']
    if (typeof startIndex === 'number' && startIndex >= end) table['startIndex'] = startIndex + delta
    if (typeof endIndex === 'number' && endIndex > end) table['endIndex'] = endIndex + delta
  }
  const blocks = Array.isArray(body['docxRawBlocks']) ? body['docxRawBlocks'] : []
  for (const entry of blocks) {
    const block = jsonObject(entry)
    const index = block['startIndex']
    if (typeof index === 'number' && index >= end) block['startIndex'] = index + delta
  }
  const runs = Array.isArray(body['textRuns']) ? body['textRuns'] : []
  body['textRuns'] = runs.flatMap((entry) => {
    const run = jsonObject(entry)
    const runStart = run['st']
    const runEnd = run['ed']
    if (typeof runStart !== 'number' || typeof runEnd !== 'number') return [entry]
    if (runEnd <= start) return [entry]
    if (runStart >= end) return [{ ...run, st: runStart + delta, ed: runEnd + delta }]
    const clippedStart = runStart < start ? runStart : start
    const clippedEnd = runEnd > end ? runEnd + delta : deltaStart
    return clippedEnd > clippedStart ? [{ ...run, st: clippedStart, ed: clippedEnd }] : []
  })
}

/** Replace one fixture's text and return the edited snapshot. */
function replaceText(snapshot: OfficeDocumentSnapshot, from: string, to: string): OfficeDocumentSnapshot {
  const body = documentBody(snapshot)
  const start = documentStream(snapshot).indexOf(from)
  if (start < 0) throw new Error(`fixture text "${from}" is absent`)
  spliceStory(body, start, start + from.length, to)
  return snapshot
}

/** Insert text at one paragraph's content start and return the edited snapshot. */
function insertAtParagraph(snapshot: OfficeDocumentSnapshot, paragraphIndex: number, text: string): OfficeDocumentSnapshot {
  const body = documentBody(snapshot)
  const paragraphs = Array.isArray(body['paragraphs']) ? body['paragraphs'] : []
  const paragraph = jsonObject(paragraphs[paragraphIndex])
  const startIndex = paragraph['startIndex']
  if (typeof startIndex !== 'number') throw new Error(`fixture has no paragraph ${paragraphIndex}`)
  const at = contentStartOf(documentStream(snapshot), startIndex)
  spliceStory(body, at, at, text)
  return snapshot
}

/** Replace same-length text so every recorded model offset stays valid. */
function replaceSameLengthText(data: IDocumentData, from: string, to: string): void {
  if (from.length !== to.length) throw new Error('replacement must keep the stream length')
  const body = data.body
  if (body === undefined) throw new Error('expected a document body')
  const stream = body.dataStream
  if (stream === undefined) throw new Error('expected a document data stream')
  const start = stream.indexOf(from)
  if (start < 0) throw new Error(`fixture text "${from}" is absent`)
  body.dataStream = stream.slice(0, start) + to + stream.slice(start + from.length)
}

/** Replace one paragraph's whole content span (content start through its break) and drop the replaced unit's text. */
function replaceParagraphSpan(snapshot: OfficeDocumentSnapshot, paragraphIndex: number, text: string): void {
  const body = documentBody(snapshot)
  const paragraphs = Array.isArray(body['paragraphs']) ? body['paragraphs'] : []
  const paragraph = jsonObject(paragraphs[paragraphIndex])
  const startIndex = paragraph['startIndex']
  if (typeof startIndex !== 'number') throw new Error(`fixture has no paragraph ${paragraphIndex}`)
  const at = contentStartOf(documentStream(snapshot), startIndex)
  spliceStory(body, at, startIndex + 1, text)
}

/** Delete one paragraph's whole content span and drop its model record. */
function deleteParagraph(snapshot: OfficeDocumentSnapshot, paragraphIndex: number): void {
  const body = documentBody(snapshot)
  const paragraphs = Array.isArray(body['paragraphs']) ? body['paragraphs'] : []
  const paragraph = jsonObject(paragraphs[paragraphIndex])
  const startIndex = paragraph['startIndex']
  if (typeof startIndex !== 'number') throw new Error(`fixture has no paragraph ${paragraphIndex}`)
  spliceStory(body, contentStartOf(documentStream(snapshot), startIndex), startIndex + 1, '')
  body['paragraphs'] = paragraphs.filter((_, index) => index !== paragraphIndex)
}

/** Write a minimal document whose paragraph carries a simple field. */
async function writeFieldFixture(name: string): Promise<string> {
  const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
  const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const packageRel = 'http://schemas.openxmlformats.org/package/2006/relationships'
  const contentTypes = 'http://schemas.openxmlformats.org/package/2006/content-types'
  const bytes = zipSync({
    '[Content_Types].xml': strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      + `<Types xmlns="${contentTypes}">`
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/word/document.xml"'
      + ' ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '<Override PartName="/word/styles.xml"'
      + ' ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
      + '</Types>'),
    '_rels/.rels': strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      + `<Relationships xmlns="${packageRel}"><Relationship Id="rId1" Type="${rel}/officeDocument"`
      + ' Target="word/document.xml"/></Relationships>'),
    'word/_rels/document.xml.rels': strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      + `<Relationships xmlns="${packageRel}"><Relationship Id="rId1" Type="${rel}/styles"`
      + ' Target="styles.xml"/></Relationships>'),
    'word/styles.xml': strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      + `<w:styles xmlns:w="${word}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal">`
      + '<w:name w:val="Normal"/></w:style></w:styles>'),
    'word/document.xml': strToU8('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
      + `<w:document xmlns:w="${word}" xmlns:r="${rel}"><w:body>`
      + '<w:p><w:r><w:t xml:space="preserve">Before </w:t></w:r>'
      + '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'
      + '<w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>'
      + '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>'),
  }, { level: 6 })
  await writeFile(join(root, name), bytes)
  return name
}

it('saves a macro-bearing document whose edit leaves the macro untouched', async () => {
  const path = await copyFixture('macro.docm')
  const read = await ctx.officeDocument.read(scope, path, signal)
  expect(read.unsupported.map(feature => feature.kind)).toContain('macro')
  const source = await readFile(join(root, path))
  replaceText(read.snapshot, 'Quarterly', 'Financial')

  const saved = await ctx.officeDocument.save(scope, path, read.snapshot, 'docm', read.version, { actor: 'user' }, signal)
  expect(saved.version).not.toBe(read.version)

  const written = await readFile(join(root, path))
  expect(entryOf(written, 'word/vbaProject.bin')).toEqual(entryOf(source, 'word/vbaProject.bin'))
  const writtenTypes = new TextDecoder().decode(entryOf(written, '[Content_Types].xml'))
  expect(writtenTypes).toContain('application/vnd.ms-word.document.macroEnabled.main+xml')
  expect(new TextDecoder().decode(entryOf(written, 'word/document.xml'))).toContain('Financial')
  expect(saveFacts()).toHaveLength(1)
  expect(openedDocuments().documents[documentIdFor(scope.sessionId, path)]?.contentVersion).toBe(1)
})

it('saves a tracked-change document whose edit leaves the tracked paragraph untouched', async () => {
  const path = await copyFixture('unsupported-tracked.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  expect(read.unsupported.map(feature => feature.kind)).toContain('tracked-changes')
  const sourceDocument = new TextDecoder().decode(entryOf(await readFile(join(root, path)), 'word/document.xml'))
  const trackedParagraph = /<w:p>\s*<w:ins[\s\S]*?<\/w:p>/u.exec(sourceDocument)?.[0]
  if (trackedParagraph === undefined) throw new Error('fixture has no tracked paragraph')
  replaceText(read.snapshot, 'Quarterly', 'Financial')

  await ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal)

  const writtenDocument = new TextDecoder().decode(entryOf(await readFile(join(root, path)), 'word/document.xml'))
  expect(writtenDocument).toContain(trackedParagraph)
  expect(writtenDocument).toContain('Financial Report')
  expect(saveFacts()).toHaveLength(1)
})

it('refuses a tracked change that overlaps the edited paragraph', async () => {
  const path = await copyFixture('unsupported-tracked.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  const before = await readFile(join(root, path))
  const declared = documentBody(read.snapshot)['paragraphs']
  const count = Array.isArray(declared) ? declared.length : 0
  insertAtParagraph(read.snapshot, count - 1, 'Edited')

  await expect(ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal))
    .rejects.toMatchObject({
      code: 'office-document/unsupported-feature',
      message: expect.stringMatching(/w:ins[\s\S]*tracked change/u) as string,
    })

  expect(hashOf(await readFile(join(root, path)))).toBe(hashOf(before))
  expect(saveFacts()).toHaveLength(0)
  expect(openedDocuments().documents[documentIdFor(scope.sessionId, path)]?.contentVersion).toBe(0)
})

it('refuses a comment range that overlaps the edited text', async () => {
  const path = await copyFixture('preserve-comment.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  const before = await readFile(join(root, path))
  replaceText(read.snapshot, 'Commented', 'Reviewed')

  await expect(ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal))
    .rejects.toMatchObject({
      code: 'office-document/unsupported-feature',
      message: expect.stringMatching(/w:commentRangeStart[\s\S]*comment range/u) as string,
    })

  expect(hashOf(await readFile(join(root, path)))).toBe(hashOf(before))
  expect(saveFacts()).toHaveLength(0)
  expect(openedDocuments().documents[documentIdFor(scope.sessionId, path)]?.contentVersion).toBe(0)
})

it('refuses a content control that wraps the edited text', async () => {
  const path = await copyFixture('preserve-content-control.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  const before = await readFile(join(root, path))
  insertAtParagraph(read.snapshot, 0, 'Edited')

  await expect(ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal))
    .rejects.toMatchObject({
      code: 'office-document/unsupported-feature',
      message: expect.stringContaining('w:sdt') as string,
    })

  expect(hashOf(await readFile(join(root, path)))).toBe(hashOf(before))
  expect(saveFacts()).toHaveLength(0)
  expect(openedDocuments().documents[documentIdFor(scope.sessionId, path)]?.contentVersion).toBe(0)
})

it('refuses a field whose preserved anchor would not survive the edit', async () => {
  const path = await writeFieldFixture('field-anchor.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  const before = await readFile(join(root, path))
  const body = documentBody(read.snapshot)
  body['dataStream'] = ' after\r\n'
  const paragraphs = body['paragraphs']
  if (!Array.isArray(paragraphs) || paragraphs[0] === undefined) throw new Error('fixture has no paragraph')
  jsonObject(paragraphs[0])['startIndex'] = 6

  await expect(ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal))
    .rejects.toMatchObject({
      code: 'office-document/unsupported-feature',
      message: expect.stringMatching(/w:fldSimple[\s\S]*field markup/u) as string,
    })

  expect(hashOf(await readFile(join(root, path)))).toBe(hashOf(before))
  expect(saveFacts()).toHaveLength(0)
  expect(openedDocuments().documents[documentIdFor(scope.sessionId, path)]?.contentVersion).toBe(0)
})

it('refuses an edit to the paragraph that carries inline math', async () => {
  const path = await copyFixture('preserve-formula.docx')
  const source = new Uint8Array(await readFile(join(root, path)))
  const data = await readDocumentWithSource(source, 'docx')
  replaceSameLengthText(data, 'Equation', 'Function')

  await expect(writeDocumentFromSource(data, source)).rejects.toMatchObject({
    code: 'unsupported-feature',
    message: expect.stringContaining('m:oMath') as string,
  })

  expect(hashOf(await readFile(join(root, path)))).toBe(hashOf(source))

  const read = await ctx.officeDocument.read(scope, path, signal)
  replaceText(read.snapshot, 'Equation: ', 'Formula: ')
  await expect(ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal))
    .rejects.toMatchObject({
      code: 'office-document/unsupported-feature',
      message: expect.stringContaining('m:oMath') as string,
    })

  expect(hashOf(await readFile(join(root, path)))).toBe(hashOf(source))
  expect(saveFacts()).toHaveLength(0)
  expect(openedDocuments().documents[documentIdFor(scope.sessionId, path)]?.contentVersion).toBe(0)
})

it('refuses a replace of the paragraph that carries a simple field', async () => {
  const path = await copyFixture('preserve-field.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  const source = await readFile(join(root, path))
  replaceParagraphSpan(read.snapshot, 0, 'Thread count')

  await expectRefusedSave({
    path,
    source,
    elements: ['w:fldSimple'],
    contentVersion: 0,
    documentId: documentIdFor(scope.sessionId, path),
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal),
  })
})

it('refuses a delete of the paragraph that carries a simple field', async () => {
  const path = await copyFixture('preserve-field.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  const source = await readFile(join(root, path))
  const paragraphs = documentBody(read.snapshot)['paragraphs']
  const before = Array.isArray(paragraphs) ? paragraphs : []
  deleteParagraph(read.snapshot, 0)
  expect(Array.isArray(documentBody(read.snapshot)['paragraphs'])).toBe(true)
  expect((documentBody(read.snapshot)['paragraphs'] as unknown[]).length).toBe(before.length - 1)

  await expectRefusedSave({
    path,
    source,
    elements: ['w:fldSimple'],
    contentVersion: 0,
    documentId: documentIdFor(scope.sessionId, path),
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal),
  })
})

it('refuses a replace of the paragraph that carries a complex field and names fldChar and instrText', async () => {
  const path = await copyFixture('preserve-field.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  const source = await readFile(join(root, path))
  replaceParagraphSpan(read.snapshot, 1, 'Due date')

  const error = await expectRefusedSave({
    path,
    source,
    elements: ['w:fldChar', 'w:instrText'],
    contentVersion: 0,
    documentId: documentIdFor(scope.sessionId, path),
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal),
  })

  expect(error.message).toContain('w:fldChar')
  expect(error.message).toContain('w:instrText')
  expect(error.message).toContain('field markup')
  expect(error.message).toContain('at bytes ')
})

it('refuses a delete of the paragraph that carries a complex field and names fldChar and instrText', async () => {
  const path = await copyFixture('preserve-field.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  const source = await readFile(join(root, path))
  deleteParagraph(read.snapshot, 1)

  await expectRefusedSave({
    path,
    source,
    elements: ['w:fldChar', 'w:instrText'],
    contentVersion: 0,
    documentId: documentIdFor(scope.sessionId, path),
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal),
  })
})

it('refuses a replace of the content control that wraps the edited text, naming w:sdt', async () => {
  const path = await copyFixture('preserve-content-control.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  const source = await readFile(join(root, path))
  insertAtParagraph(read.snapshot, 0, 'Edited')

  await expectRefusedSave({
    path,
    source,
    elements: ['w:sdt'],
    contentVersion: 0,
    documentId: documentIdFor(scope.sessionId, path),
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal),
  })
})

// T029-reserved: the body-level w:sdt host is its own carried model unit, so a
// delete of its paragraph currently carries the control (the unit changes digest
// but the source w:sdt bytes are never in the deleted span). Once the docx agent
// lands T029 (refuse a delete of the control's unit naming w:sdt) this flips
// green. RED until then by design — the delete refusal is a real gap today.
it('refuses a delete of the content control unit, naming w:sdt', async () => {
  const path = await copyFixture('preserve-content-control.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  const source = await readFile(join(root, path))
  deleteParagraph(read.snapshot, 0)
  expect(JSON.stringify(documentBody(read.snapshot)['paragraphs'])).not.toContain('Content control text')

  await expectRefusedSave({
    path,
    source,
    elements: ['w:sdt'],
    contentVersion: 0,
    documentId: documentIdFor(scope.sessionId, path),
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal),
  })
})

it('refuses an edit to the paragraph that carries a display equation, naming m:oMathPara', async () => {
  const path = await copyFixture('preserve-formula-display.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  const source = await readFile(join(root, path))
  insertAtParagraph(read.snapshot, 1, 'Edited')
  const hash = hashOf(await readFile(join(root, path)))

  await expectRefusedSave({
    path,
    source,
    elements: ['m:oMathPara'],
    contentVersion: 0,
    documentId: documentIdFor(scope.sessionId, path),
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal),
  })

  expect(hash).toBe(hashOf(source))
})

it('refuses a delete of the paragraph that carries a display equation, naming m:oMathPara', async () => {
  const path = await copyFixture('preserve-formula-display.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  const source = await readFile(join(root, path))
  deleteParagraph(read.snapshot, 1)

  await expectRefusedSave({
    path,
    source,
    elements: ['m:oMathPara'],
    contentVersion: 0,
    documentId: documentIdFor(scope.sessionId, path),
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal),
  })
})

it('saves a replace of a sibling paragraph beside a display equation', async () => {
  const path = await copyFixture('preserve-formula-display.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  replaceText(read.snapshot, 'Display formula fixture.', 'Display report fixture.')

  const saved = await ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal)
  expect(saved.version).not.toBe(read.version)
  const writtenDocument = new TextDecoder().decode(entryOf(await readFile(join(root, path)), 'word/document.xml'))
  expect(writtenDocument).toContain('Display report fixture.')
  expect(writtenDocument).toContain('a^2 + b^2 = c^2')
  expect(saveFacts()).toHaveLength(1)
  expect(openedDocuments().documents[documentIdFor(scope.sessionId, path)]?.contentVersion).toBe(1)
})

it('refuses a delete of the paragraph that carries inline math, naming m:oMath', async () => {
  const path = await copyFixture('preserve-formula.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  const source = await readFile(join(root, path))
  deleteParagraph(read.snapshot, 1)

  await expectRefusedSave({
    path,
    source,
    elements: ['m:oMath'],
    contentVersion: 0,
    documentId: documentIdFor(scope.sessionId, path),
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal),
  })
})

it('saves a replace of a sibling paragraph beside inline math', async () => {
  const path = await copyFixture('preserve-formula.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  replaceText(read.snapshot, 'Quarterly report', 'Annual report')
  const sourceDocument = new TextDecoder().decode(entryOf(await readFile(join(root, path)), 'word/document.xml'))

  const saved = await ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal)
  expect(saved.version).not.toBe(read.version)
  const writtenDocument = new TextDecoder().decode(entryOf(await readFile(join(root, path)), 'word/document.xml'))
  expect(writtenDocument).toContain('Annual report')
  expect(writtenDocument).toContain('<m:oMath>')
  expect(writtenDocument).not.toBe(sourceDocument)
  expect(saveFacts()).toHaveLength(1)
  expect(openedDocuments().documents[documentIdFor(scope.sessionId, path)]?.contentVersion).toBe(1)
})

it('names every coupled construct in one refusal for an edit of the control that wraps an equation and a field', async () => {
  const path = await copyFixture('preserve-formula-control.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  const source = await readFile(join(root, path))
  insertAtParagraph(read.snapshot, 1, 'Edited')

  const error = await expectRefusedSave({
    path,
    source,
    elements: ['w:sdt', 'm:oMath', 'w:fldSimple'],
    contentVersion: 0,
    documentId: documentIdFor(scope.sessionId, path),
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal),
  })
  // one entry per distinct element, each an in-document byte range, source-ordered
  expect(error.message).toMatch(/w:sdt\s+in\s+word\/document\.xml\s+at\s+bytes\s+\d+-\d+/u)
  expect(error.message).toMatch(/m:oMath\s+in\s+word\/document\.xml\s+at\s+bytes\s+\d+-\d+/u)
  expect(error.message).toMatch(/w:fldSimple\s+in\s+word\/document\.xml\s+at\s+bytes\s+\d+-\d+/u)
})

it('saves a replace of a sibling paragraph beside the control that wraps an equation and a field', async () => {
  const path = await copyFixture('preserve-formula-control.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  replaceText(read.snapshot, 'Formula control fixture.', 'Formula summary fixture.')

  const saved = await ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal)
  expect(saved.version).not.toBe(read.version)
  const writtenDocument = new TextDecoder().decode(entryOf(await readFile(join(root, path)), 'word/document.xml'))
  expect(writtenDocument).toContain('Formula summary fixture.')
  expect(writtenDocument).toContain('<w:sdt>')
  expect(writtenDocument).toContain('<m:oMath>')
  expect(writtenDocument).toContain('<w:fldSimple')
  expect(saveFacts()).toHaveLength(1)
  expect(openedDocuments().documents[documentIdFor(scope.sessionId, path)]?.contentVersion).toBe(1)
})

it('saves a document whose header text is mapped into the snapshot', async () => {
  const path = await copyFixture('unsupported-header.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  expect(read.unsupported).toEqual([])
  if (read.snapshot.kind !== 'document') throw new Error('expected a document snapshot')
  const data = jsonObject(read.snapshot.data)
  expect(JSON.stringify(data['headers'])).toContain('Confidential header')

  const saved = await ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal)
  expect(saved.version).not.toBe(read.version)

  const reread = await ctx.officeDocument.read(scope, path, signal)
  expect(JSON.stringify(reread.snapshot)).toContain('Confidential header')
  expect(saveFacts()).toHaveLength(1)
})

it('appends no document/save for a refused save', async () => {
  const path = await copyFixture('preserve-comment.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  replaceText(read.snapshot, 'Commented text', 'Reviewed text')

  await expect(ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal))
    .rejects.toMatchObject({ code: 'office-document/unsupported-feature' })

  expect(events.filter(event => event.type === 'document/open')).toHaveLength(1)
  expect(saveFacts()).toHaveLength(0)
})

it('saves a supported source and advances the file and content versions', async () => {
  const path = await copyFixture('roundtrip.docx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  expect(read.unsupported).toEqual([])
  const before = await readFile(join(root, path))
  if (read.snapshot.kind !== 'document') throw new Error('expected a document snapshot')
  const body = jsonObject(jsonObject(read.snapshot.data)['body'])
  body['dataStream'] = documentStream(read.snapshot).replace('Quarterly', 'Financial')

  const saved = await ctx.officeDocument.save(scope, path, read.snapshot, 'docx', read.version, { actor: 'user' }, signal)

  expect(saved.version).not.toBe(read.version)
  expect(hashOf(await readFile(join(root, path)))).not.toBe(hashOf(before))
  const reread = await ctx.officeDocument.read(scope, path, signal)
  expect(documentStream(reread.snapshot)).toContain('Financial Report')
  expect(openedDocuments().documents[documentIdFor(scope.sessionId, path)]?.contentVersion).toBe(1)
  expect(saveFacts()).toHaveLength(1)
})

it('refuses a value edit on the visually plain run-bearing shared string', async () => {
  const path = await copyFixture('preserve-rich-text-shared.xlsx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  ensureWorkbookName(read.snapshot, 'Rich text workbook')
  const source = await readFile(join(root, path))
  workbookCell(workbookSheet(read.snapshot, 'sheet-1'), 1, 1)['v'] = 'Edited'

  await expectRefusedSave({
    path,
    source,
    elements: ['rich-text shared string', 'xl/sharedStrings.xml', 'sheet-1!B2'],
    contentVersion: 0,
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'xlsx', read.version, { actor: 'user' }, signal),
  })
})

it('refuses a value edit on the styled run-bearing shared string', async () => {
  const path = await copyFixture('preserve-rich-text-shared.xlsx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  ensureWorkbookName(read.snapshot, 'Rich text workbook')
  const source = await readFile(join(root, path))
  workbookCell(workbookSheet(read.snapshot, 'sheet-1'), 2, 1)['v'] = 'Edited'

  await expectRefusedSave({
    path,
    source,
    elements: ['rich-text shared string', 'xl/sharedStrings.xml', 'sheet-1!B3'],
    contentVersion: 0,
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'xlsx', read.version, { actor: 'user' }, signal),
  })
})

it('refuses a value edit on the run-bearing inline cell', async () => {
  const path = await copyFixture('preserve-rich-text-inline.xlsx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  ensureWorkbookName(read.snapshot, 'Rich text workbook')
  const source = await readFile(join(root, path))
  workbookCell(workbookSheet(read.snapshot, 'sheet-1'), 1, 1)['v'] = 'Edited'

  await expectRefusedSave({
    path,
    source,
    elements: ['rich inline text', 'sheet-1!B2'],
    contentVersion: 0,
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'xlsx', read.version, { actor: 'user' }, signal),
  })
})

it('refuses a value edit on the styled run-bearing inline cell', async () => {
  const path = await copyFixture('preserve-rich-text-inline.xlsx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  ensureWorkbookName(read.snapshot, 'Rich text workbook')
  const source = await readFile(join(root, path))
  workbookCell(workbookSheet(read.snapshot, 'sheet-1'), 2, 1)['v'] = 'Edited'

  await expectRefusedSave({
    path,
    source,
    elements: ['rich inline text', 'sheet-1!B3'],
    contentVersion: 0,
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'xlsx', read.version, { actor: 'user' }, signal),
  })
})

it('refuses a style-only edit on a run-bearing shared string', async () => {
  const path = await copyFixture('preserve-rich-text-shared.xlsx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  ensureWorkbookName(read.snapshot, 'Rich text workbook')
  const source = await readFile(join(root, path))
  workbookCell(workbookSheet(read.snapshot, 'sheet-1'), 1, 1)['s'] = { bl: true }

  await expectRefusedSave({
    path,
    source,
    elements: ['rich-text shared string', 'xl/sharedStrings.xml', 'sheet-1!B2'],
    contentVersion: 0,
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'xlsx', read.version, { actor: 'user' }, signal),
  })
})

it('saves a sibling edit beside a run-bearing shared string, leaving the rich sheet and shared strings untouched', async () => {
  const path = await copyFixture('preserve-rich-text-shared.xlsx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  ensureWorkbookName(read.snapshot, 'Rich text workbook')
  const source = await readFile(join(root, path))
  workbookCell(workbookSheet(read.snapshot, 'sheet-2'), 0, 1)['v'] = 43

  const saved = await ctx.officeDocument.save(scope, path, read.snapshot, 'xlsx', read.version, { actor: 'user' }, signal)

  expect(saved.version).not.toBe(read.version)
  const written = await readFile(join(root, path))
  expect(entryOf(written, 'xl/worksheets/sheet1.xml')).toEqual(entryOf(source, 'xl/worksheets/sheet1.xml'))
  expect(entryOf(written, 'xl/sharedStrings.xml')).toEqual(entryOf(source, 'xl/sharedStrings.xml'))
  expect(new TextDecoder().decode(entryOf(written, 'xl/worksheets/sheet2.xml'))).toContain('<c r="B1"><v>43</v></c>')
  expect(saveFacts()).toHaveLength(1)
  expect(openedDocuments().documents[documentIdFor(scope.sessionId, path)]?.contentVersion).toBe(1)
})

it('refuses a run-bearing inline edit in a macro-enabled workbook and leaves the VBA project byte-identical', async () => {
  const path = await copyFixture('preserve-rich-text-inline.xlsm')
  const read = await ctx.officeDocument.read(scope, path, signal)
  ensureWorkbookName(read.snapshot, 'Rich text workbook')
  const source = await readFile(join(root, path))
  workbookCell(workbookSheet(read.snapshot, 'sheet-1'), 1, 1)['v'] = 'Edited'

  await expectRefusedSave({
    path,
    source,
    elements: ['rich inline text', 'sheet-1!B2'],
    contentVersion: 0,
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'xlsm', read.version, { actor: 'user' }, signal),
  })

  const after = await readFile(join(root, path))
  expect(entryOf(after, 'xl/vbaProject.bin')).toEqual(entryOf(source, 'xl/vbaProject.bin'))
  expect(new TextDecoder().decode(entryOf(after, '[Content_Types].xml')))
    .toContain('application/vnd.ms-excel.sheet.macroEnabled.main+xml')
  expect(new TextDecoder().decode(entryOf(after, 'xl/_rels/workbook.xml.rels'))).toContain('rId99')
})

it('names the model sheet id, not the display name, when refusing a run-bearing shared string', async () => {
  const path = await copyFixture('preserve-rich-text-shared.xlsx')
  const read = await ctx.officeDocument.read(scope, path, signal)
  ensureWorkbookName(read.snapshot, 'Rich text workbook')
  const source = await readFile(join(root, path))
  workbookCell(workbookSheet(read.snapshot, 'sheet-1'), 1, 1)['v'] = 'Edited'

  const error = await expectRefusedSave({
    path,
    source,
    elements: ['rich-text shared string', 'sheet-1!B2'],
    contentVersion: 0,
    attempt: () => ctx.officeDocument.save(scope, path, read.snapshot, 'xlsx', read.version, { actor: 'user' }, signal),
  })

  expect(error.message).not.toContain('RichText!')
})
