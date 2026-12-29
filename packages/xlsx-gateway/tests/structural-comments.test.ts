import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'

import { applyCellEditsToXlsx, assertOnlyTouchedEntriesChanged } from '../src/gateway/xlsx-gateway'
import type { StructuralOp } from '../src/gateway/xlsx-structure'

const comments = 'xl/comments7.xml'
const threads = 'xl/threadedComments/threadedComment2.xml'
const drawing = 'xl/drawings/vmlDrawing3.vml'
const sheet = 'xl/worksheets/sheet1.xml'
const office = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const relationships = 'http://schemas.openxmlformats.org/package/2006/relationships'

const note = (ref: string) =>
  `<comment ref="${ref}" authorId="0"><text><r><rPr><b/></rPr><t>Keep &amp; check</t></r></text></comment>`
const thread = (ref: string) =>
  `<threadedComment id="root" ref="${ref}"><text>Check B2</text></threadedComment>` +
  `<threadedComment ref="${ref}" parentId="root" id="reply"><text>OK</text></threadedComment>`
const shape = (row: number, col: number) =>
  '<v:shape id="photo"><v:fill o:relid="rId4" type="frame"/><x:ClientData ObjectType="Note">' +
  `<x:Anchor>${col + 1}, 15, ${row - 1}, 7, ${col + 3}, 15, ${row + 3}, 13</x:Anchor>` +
  `<x:Row>${row}</x:Row><x:Column>${col}</x:Column></x:ClientData></v:shape>`
const control =
  '<v:shape id="button"><x:ClientData ObjectType="Button"><x:Row>1</x:Row></x:ClientData></v:shape>'

function parts(ref: string | null, box: string, tail = 'A3') {
  return {
    [comments]:
      `<comments xmlns="${main}"><authors><author>Sam</author></authors><commentList>` +
      `${note('A1')}${ref ? note(ref) : ''}${note(tail)}</commentList></comments>`,
    [threads]:
      '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments">' +
      `${ref ? thread(ref) : ''}</ThreadedComments>`,
    [drawing]:
      '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel" xmlns:o="urn:schemas-microsoft-com:office:office">' +
      `${control}${box}</xml>`,
  }
}

async function save(ops: StructuralOp[], ref = 'B2', vml = true, missing?: string) {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
  )
  zip.file(
    'xl/workbook.xml',
    `<workbook xmlns="${main}" xmlns:r="${office}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  )
  zip.file(
    'xl/_rels/workbook.xml.rels',
    `<Relationships xmlns="${relationships}"><Relationship Id="rId1" Type="${office}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
  )
  zip.file(
    sheet,
    `<worksheet xmlns="${main}" xmlns:r="${office}"><sheetData><row r="2"><c r="B2"><v>7</v></c></row></sheetData>${vml ? '<legacyDrawing r:id="v"/>' : ''}</worksheet>`,
  )
  zip.file(
    'xl/worksheets/_rels/sheet1.xml.rels',
    `<Relationships xmlns="${relationships}">` +
      `<Relationship Target="../comments7.xml" Id="n" Type="${office}/comments"/>` +
      `<Relationship Type="http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" Target="/${threads}" Id="t"/>` +
      (vml
        ? `<Relationship Id="v" Type="${office}/vmlDrawing" Target="../drawings/vmlDrawing3.vml"/>`
        : '') +
      '</Relationships>',
  )
  for (const [path, xml] of Object.entries(parts(ref, shape(1, 1)))) {
    if (path !== missing && (vml || path !== drawing)) zip.file(path, xml)
  }
  zip.file('xl/comments1.xml', note('B2'))
  const saved = await applyCellEditsToXlsx(
    await zip.generateAsync({ type: 'nodebuffer' }),
    [],
    [{ sheetName: 'Data', ops }],
  )
  assertOnlyTouchedEntriesChanged(saved)
  const output = await JSZip.loadAsync(saved.buffer)
  const read = (path: string) => output.file(path)!.async('string')
  expect(await read('xl/comments1.xml')).toBe(note('B2'))
  return read
}

describe('comments on a sheet whose cells move', () => {
  it('moves notes, replies and the picture box with their cell, leaving their contents intact', async () => {
    const read = await save([
      { kind: 'insert-rows', index: 1, count: 1 },
      { kind: 'insert-cols', index: 1, count: 2 },
    ])
    expect(await read(sheet)).toContain('<c r="D3"><v>7</v></c>')
    const expected = parts('D3', shape(2, 3), 'A4')
    expect(await read(comments)).toBe(expected[comments])
    expect(await read(threads)).toBe(expected[threads])
    expect(await read(drawing)).toBe(expected[drawing])
  })

  it('removes the comments and shape of a deleted cell and moves the next note up', async () => {
    const read = await save([{ kind: 'remove-rows', index: 1, count: 1 }])
    const expected = parts(null, '', 'A2')
    expect(await read(comments)).toBe(expected[comments])
    expect(await read(threads)).toBe(expected[threads])
    expect(await read(drawing)).toBe(expected[drawing])
  })

  it('finds comments through sheet relationships even without a legacy drawing', async () => {
    const read = await save([{ kind: 'remove-cols', index: 0, count: 1 }], 'B2', false)
    expect(await read(comments)).toContain(note('A2'))
    expect(await read(comments)).not.toContain(note('A1'))
    expect(await read(threads)).toContain(thread('A2'))
  })

  it('keeps the note box on the sheet when the cell moves to the first row', async () => {
    const read = await save([{ kind: 'move-rows', index: 1, count: 1, before: 0 }])
    expect(await read(comments)).toContain(note('B1'))
    expect(await read(threads)).toContain(thread('B1'))
    expect(await read(drawing)).toContain(shape(1, 1).replace('<x:Row>1', '<x:Row>0'))
  })

  it.each([comments, drawing])('saves when %s is listed but not in the file', async (missing) => {
    const read = await save([{ kind: 'insert-rows', index: 1, count: 1 }], 'B2', true, missing)
    expect(await read(sheet)).toContain('<c r="B3"><v>7</v></c>')
    expect(await read(threads)).toContain(thread('B3'))
  })

  it('refuses to push a comment on an otherwise blank cell off the sheet', async () => {
    await expect(
      save([{ kind: 'insert-rows', index: 1, count: 1 }], 'B1048576', false),
    ).rejects.toThrow(/off the end of the sheet/)
  })
})
