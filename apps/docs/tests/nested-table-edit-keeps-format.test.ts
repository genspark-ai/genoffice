import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx, type TableCell, type TableModel } from '@genoffice/docx-engine'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { retypedCellParas } from '../src/renderer/editor/retyped-cell-paras'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'

const run = (text: string, rPr: string) =>
  `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
const CARD_XML =
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
  '<w:tr><w:tc>' +
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
  '<w:tr><w:tc>' +
  `<w:p>${run('Revenue', '<w:color w:val="5A6B85"/><w:sz w:val="17"/>')}</w:p>` +
  `<w:p><w:pPr><w:spacing w:before="60" w:after="60"/></w:pPr>${run('9,963 bn', '<w:b/><w:color w:val="16335E"/><w:sz w:val="33"/>')}</w:p>` +
  `<w:p>${run('up', '<w:color w:val="1A7F4B"/><w:sz w:val="17"/>')}${run(' 6%', '<w:i/><w:color w:val="1A7F4B"/><w:sz w:val="17"/>')}</w:p>` +
  '</w:tc></w:tr></w:tbl><w:p/></w:tc></w:tr></w:tbl>'

const cardCell = (table: TableModel): TableCell => table.rows[0][0].nestedTables![0].rows[0][0]
const faces = (cell: TableCell) =>
  cell.richParas!.map((p) =>
    p.runs.map((r) => [r.text, r.color, r.bold ?? false, r.italic ?? false]),
  )

async function openCard() {
  const parsed = await parseDocx(await buildDocx({ bodyXml: CARD_XML }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  return { editor, parsed }
}

/** what the node view commits when the cell's text is read back as `paras` */
function retype(editor: Editor, paras: string[]) {
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name !== 'docNestedTable') return
    const model = node.attrs.model as TableModel
    const cell = model.rows[0][0]
    const next = { ...cell, paras, richParas: retypedCellParas(cell, paras) }
    editor.view.dispatch(
      editor.view.state.tr.setNodeMarkup(pos, undefined, { model: { ...model, rows: [[next]] } }),
    )
    return false
  })
}

describe('text retyped in a nested table cell keeps its format', () => {
  it('typed digits take the format of the run they were typed in', async () => {
    const { editor, parsed } = await openCard()
    retype(editor, ['Revenue', '9,96311 bn', 'up 6%'])
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    const saved = await parseDocx(await saveDocx(parsed, plan.saveBlocks))
    expect(faces(cardCell(saved.blocks[0].table!))).toEqual([
      [['Revenue', '5A6B85', false, false]],
      [['9,96311 bn', '16335E', true, false]],
      [
        ['up', '1A7F4B', false, false],
        [' 6%', '1A7F4B', false, true],
      ],
    ])
    editor.destroy()
  })

  it('an edit across two runs leaves each side in its own format', () => {
    const cell: Pick<TableCell, 'paras' | 'richParas'> = {
      paras: ['up 6%'],
      richParas: [
        {
          runs: [
            { text: 'up', color: '1A7F4B' },
            { text: ' 6%', italic: true },
          ],
        },
      ],
    }
    expect(retypedCellParas(cell, ['down 7%'])![0].runs).toEqual([
      { text: 'down 7', color: '1A7F4B' },
      { text: '%', italic: true },
    ])
    expect(retypedCellParas(cell, ['up 6% net'])![0].runs).toEqual([
      { text: 'up', color: '1A7F4B' },
      { text: ' 6% net', italic: true },
    ])
    expect(retypedCellParas(cell, [''])![0].runs).toEqual([])
  })

  it('a paragraph split off takes the format of the one it came from', () => {
    const cell: Pick<TableCell, 'paras' | 'richParas'> = {
      paras: ['label', 'value', 'delta'],
      richParas: [
        { runs: [{ text: 'label' }] },
        { runs: [{ text: 'value', bold: true }], align: 'center' },
        { runs: [{ text: 'delta', color: '1A7F4B' }] },
      ],
    }
    expect(retypedCellParas(cell, ['label', 'val', 'ue', 'delta'])).toEqual([
      { runs: [{ text: 'label' }] },
      { runs: [{ text: 'val', bold: true }], align: 'center' },
      { runs: [{ text: 'ue', bold: true }], align: 'center' },
      { runs: [{ text: 'delta', color: '1A7F4B' }] },
    ])
    expect(retypedCellParas(cell, ['label', 'delta'])).toEqual([
      { runs: [{ text: 'label' }] },
      { runs: [{ text: 'delta', color: '1A7F4B' }] },
    ])
  })

  it('a cell showing text its runs do not hold falls back to plain text', () => {
    expect(
      retypedCellParas({ paras: ['a b'], richParas: [{ runs: [{ text: 'a\tb' }] }] }, ['a c']),
    ).toBeUndefined()
  })
})
