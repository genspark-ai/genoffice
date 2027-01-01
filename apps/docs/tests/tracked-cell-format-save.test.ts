import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { insertCrossReference, listRefTargets } from '../src/renderer/editor/cross-reference'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'

const by = 'w:id="7" w:author="Ann" w:date="2026-01-01T00:00:00Z"'
const width = (w: number) => `<w:tcW w:w="${w}" w:type="dxa"/>`
const changed = (now: string, before: string) =>
  `<w:tcPr>${now}<w:tcPrChange ${by}><w:tcPr>${before}</w:tcPr></w:tcPrChange></w:tcPr>`
const border =
  '<w:tcBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="FF0000"/></w:tcBorders>'
const shade = '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>'
const table = (tcPr: string, text = 'Paid', more = '') =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${tcPr}<w:p><w:r><w:t>${text}</w:t></w:r></w:p>${more}</w:tc></w:tr></w:tbl>`

async function open(bodyXml: string) {
  const parsed = await parseDocx(await buildDocx({ bodyXml }))
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  // saveDocx is checked to give well-formed parts in every test (setup-strict-xml.ts)
  const save = async () => {
    const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
    editor.destroy()
    return parseDocx(await saveDocx(parsed, plan.saveBlocks))
  }
  return { editor, parsed, save }
}

describe('text typed in a cell with a tracked change of its format', () => {
  it.each([
    ['width', changed(width(4000), width(3000))],
    ['borders', changed(width(4000) + border, width(4000))],
    ['shading', changed(width(4000) + shade, width(4000))],
    ['no format before', changed(width(4000), '')],
    ['merge', `<w:tcPr>${width(4000)}<w:cellMerge ${by} w:vMerge="rest"/></w:tcPr>`],
  ])('is saved and the record stays as it was: %s', async (_name, tcPr) => {
    const { editor, save } = await open(table(tcPr))
    let at = -1
    editor.state.doc.descendants((node, pos) => {
      if (node.text === 'Paid') at = pos + 4
    })
    editor.view.dispatch(editor.state.tr.insertText(' late', at))
    const saved = (await save()).blocks[0]
    expect(saved.originalXml).toBe(table(tcPr, 'Paid late'))
  })

  it('is saved in a table inside a cell', async () => {
    const inner = table(changed(width(4000), width(3000)))
    const { editor, save } = await open(table('<w:tcPr/>', 'Room', inner + '<w:p/>'))
    editor.state.doc.descendants((node, pos) => {
      if (node.type.name !== 'docNestedTable') return
      const { model } = node.attrs
      const rows = [[{ ...model.rows[0][0], paras: ['Due'], richParas: undefined }]]
      const attrs = { model: { ...model, rows } }
      editor.view.dispatch(editor.view.state.tr.setNodeMarkup(pos, undefined, attrs))
    })
    const saved = (await save()).blocks[0].originalXml!
    expect(saved.replace(' xml:space="preserve"', '')).toContain(inner.replace('Paid', 'Due'))
  })
})

it('a reference to a caption with a tracked change of its format saves a whole caption', async () => {
  const pPr = `<w:pPr><w:jc w:val="center"/><w:pPrChange ${by}><w:pPr><w:jc w:val="right"/></w:pPr></w:pPrChange></w:pPr>`
  const caption = `<w:p>${pPr}<w:r><w:t>Figure </w:t></w:r><w:fldSimple w:instr=" SEQ Figure \\* ARABIC "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>`
  const { editor, parsed, save } = await open(caption + '<w:p><w:r><w:t>See </w:t></w:r></w:p>')
  editor.commands.setTextSelection(editor.state.doc.content.size - 1)
  const [target] = listRefTargets(editor, parsed.blocks, { kind: 'caption', label: 'Figure' })
  const words = { above: 'above', below: 'below', noNumber: '' }
  const request = { target, content: 'text', hyperlink: true, includeAboveBelow: false }
  expect(
    insertCrossReference(editor, parsed.blocks, { ...request, pages: null, words } as never),
  ).toBe(true)
  const saved = (await save()).blocks[0].originalXml!
  expect(saved).toContain(`${pPr}<w:bookmarkStart`)
})
