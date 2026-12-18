import { readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { defaultRegistry } from '../src/cli'
import { buildArgv, resolveTool, toolShape, TOOLS } from '../src/mcp/tools'
import { xlsxSidecarPath } from '../src/resources'
import { run, tempDir } from './helpers'

const sidecar = Boolean(xlsxSidecarPath())

async function book(dir: string): Promise<string> {
  const data = join(dir, 'data.json')
  writeFileSync(
    data,
    JSON.stringify({
      sheets: [
        {
          name: 'Data',
          rows: [
            ['a', 'b', 'c'],
            ['d', 'e', 'f'],
          ],
        },
      ],
    }),
  )
  const out = join(dir, 'book.xlsx')
  expect(
    (await run(['create', '--type', 'xlsx', '--from', data, '--out', out, '--json'])).code,
  ).toBe(0)
  return out
}

async function applyNotes(path: string, ops: unknown[]): Promise<void> {
  const file = join(path, '..', 'notes-ops.json')
  writeFileSync(file, JSON.stringify(ops))
  const r = await run(['sheet', 'apply', path, '--ops', file, '--json'])
  expect(r.code).toBe(0)
}

const ROOT_ID = '{11111111-1111-1111-1111-111111111111}'
const REPLY_ID = '{22222222-2222-2222-2222-222222222222}'
const PERSON_ID = '{AAAAAAAA-AAAA-AAAA-AAAA-AAAAAAAAAAAA}'

/** Adds a threaded comment on A1 (resolved, with one reply) and a plain legacy note on C3. */
async function addThreadedComments(path: string): Promise<void> {
  const zip = await JSZip.loadAsync(readFileSync(path))
  const relsPath = 'xl/worksheets/_rels/sheet1.xml.rels'
  const rels =
    (await zip.file(relsPath)?.async('string')) ??
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  zip.file(
    relsPath,
    rels.replace(
      '</Relationships>',
      '<Relationship Id="rId90" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/>' +
        '<Relationship Id="rId91" Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="../threadedComments/threadedComment1.xml"/>' +
        '</Relationships>',
    ),
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    (await zip.file('xl/_rels/workbook.xml.rels')!.async('string')).replace(
      '</Relationships>',
      '<Relationship Id="rId90" Type="http://schemas.microsoft.com/office/2017/10/relationships/person" Target="persons/person.xml"/></Relationships>',
    ),
  )
  zip.file(
    '[Content_Types].xml',
    (await zip.file('[Content_Types].xml')!.async('string')).replace(
      '</Types>',
      '<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>' +
        '<Override PartName="/xl/threadedComments/threadedComment1.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/>' +
        '<Override PartName="/xl/persons/person.xml" ContentType="application/vnd.ms-excel.person+xml"/></Types>',
    ),
  )
  zip.file(
    'xl/comments1.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      `<authors><author>tc=${ROOT_ID}</author><author>Ada</author></authors>` +
      '<commentList>' +
      '<comment ref="A1" authorId="0"><text><t>legacy mirror</t></text></comment>' +
      '<comment ref="C3" authorId="1"><text><t>Plain note</t></text></comment>' +
      '</commentList></comments>',
  )
  zip.file(
    'xl/threadedComments/threadedComment1.xml',
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">' +
      `<threadedComment ref="A1" dT="2024-01-01T00:00:00.00" personId="${PERSON_ID}" id="${ROOT_ID}" done="1">` +
      '<text>Root &amp; text</text></threadedComment>' +
      `<threadedComment ref="A1" dT="2024-01-02T00:00:00.00" personId="${PERSON_ID}" id="${REPLY_ID}" parentId="${ROOT_ID}">` +
      '<text>First reply</text></threadedComment>' +
      '</ThreadedComments>',
  )
  zip.file(
    'xl/persons/person.xml',
    '<personList xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">' +
      `<person displayName="Ada" id="${PERSON_ID}" userId="ada" providerId="None"/></personList>`,
  )
  writeFileSync(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

describe('sheet read: notes', () => {
  it.skipIf(!sidecar)(
    'lists the notes written by set_note and leaves them out without --notes',
    async () => {
      const bookPath = await book(tempDir())
      await applyNotes(bookPath, [{ op: 'set_note', address: 'B2', text: 'Provisional figure' }])

      const plain = (await run(['sheet', 'read', bookPath, '--json'])).json().detail
      expect(plain.features.notes).toBe(1)
      expect(plain.notes).toBeUndefined()

      const r = await run(['sheet', 'read', bookPath, '--notes', '--json'])
      expect(r.code).toBe(0)
      expect(r.json().detail.notes).toEqual([
        { sheet: 'Data', address: 'B2', author: 'GenOffice', text: 'Provisional figure' },
      ])

      const empty = await book(tempDir())
      const none = await run(['sheet', 'read', empty, '--notes', '--json'])
      expect(none.code).toBe(0)
      expect(none.json().detail.notes).toEqual([])
    },
  )

  it.skipIf(!sidecar)(
    'unfolds a threaded comment into the docs_read shape: root entry, reply with parentId, and a plain note',
    async () => {
      const bookPath = await book(tempDir())
      await addThreadedComments(bookPath)

      const plain = (await run(['sheet', 'read', bookPath, '--json'])).json().detail
      expect(plain.features.notes).toBe(2)

      const r = await run(['sheet', 'read', bookPath, '--sheet', 'Data', '--notes', '--json'])
      expect(r.code).toBe(0)
      expect(r.json().detail.notes).toEqual([
        {
          sheet: 'Data',
          address: 'A1',
          id: ROOT_ID,
          author: 'Ada',
          date: '2024-01-01T00:00:00.00',
          text: 'Root & text',
          done: true,
        },
        {
          sheet: 'Data',
          address: 'A1',
          id: REPLY_ID,
          parentId: ROOT_ID,
          author: 'Ada',
          date: '2024-01-02T00:00:00.00',
          text: 'First reply',
          done: false,
        },
        { sheet: 'Data', address: 'C3', author: 'Ada', text: 'Plain note' },
      ])
    },
  )

  it('exposes notes on the sheet_read MCP tool', () => {
    const tool = resolveTool(
      TOOLS.find((t) => t.name === 'sheet_read')!,
      defaultRegistry(),
    )
    const shape = toolShape(tool)
    expect(shape.notes!.safeParse(true).success).toBe(true)
    expect(shape.notes!.safeParse('yes').success).toBe(false)
    expect(shape.notes!.safeParse(undefined).success).toBe(true)
    expect(buildArgv(tool, { file: 'book.xlsx', notes: true }).argv).toContain('--notes')
  })
})
