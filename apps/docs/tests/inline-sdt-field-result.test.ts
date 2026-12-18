import { Editor } from '@tiptap/core'
import { DOMParser as PmParser } from '@tiptap/pm/model'
import { TextSelection } from '@tiptap/pm/state'
import { parseDocx, saveDocx } from '@genoffice/docx-engine'
import JSZip from 'jszip'
import { expect, it } from 'vitest'
import { buildDocx } from '../../../packages/docx-engine/tests/helpers/build-docx'
import { blocksToPmDoc, pmDocToSavePlan, type PmNode } from '../src/renderer/editor/convert'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  collectFields,
  refreshFieldValues,
  setFieldInstr,
} from '../src/renderer/editor/field-codes'

const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`
const control = (id: number, contents: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="${id}"/><w:richText/></w:sdtPr><w:sdtContent>${contents}</w:sdtContent></w:sdt>`
const delimiter = (kind: string) => `<w:r><w:fldChar w:fldCharType="${kind}"/></w:r>`

it.each(['PAGEREF Anchor', 'REF Anchor', 'controlled result'])(
  'keeps the original table bytes for an untouched %s and writes an actual field edit',
  async (kind) => {
    const marked =
      '<w:bookmarkStart w:id="11" w:name="Inside"/>' + text('123') + '<w:bookmarkEnd w:id="11"/>'
    const field =
      delimiter('begin') +
      '<w:r><w:instrText>' +
      (kind === 'controlled result' ? 'DATE' : kind) +
      '</w:instrText></w:r>' +
      delimiter('separate') +
      (kind === 'controlled result' ? control(9, marked) : marked) +
      delimiter('end')
    const table =
      '<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p>' +
      (kind === 'controlled result' ? control(8, field) : field) +
      '</w:p></w:tc></w:tr></w:tbl>'
    const parsed = await parseDocx(
      await buildDocx({ bodyXml: '<w:p>' + text('Label') + '</w:p>' + table }),
    )
    const editor = new Editor({
      extensions: editorExtensions,
      content: blocksToPmDoc(parsed.blocks) as never,
    })
    try {
      editor.view.dispatch(editor.state.tr.insertText('X', 1))
      const savePlan = () => pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks
      expect(savePlan()[1]).toEqual({ kind: 'original', docxIndex: 1 })
      let caret = -1
      editor.state.doc.descendants((node, pos) => {
        if (node.text === '123') caret = pos + 1
      })
      expect(caret).toBeGreaterThan(0)
      editor.view.dispatch(editor.state.tr.insertText('Y', caret))
      const changed = savePlan()[1]
      expect(changed.kind).toBe('xml')
      if (changed.kind === 'xml') {
        expect(changed.xml).toContain('1Y23')
        if (kind === 'controlled result') expect(changed.xml.match(/<w:sdt>/g)).toHaveLength(2)
      }
    } finally {
      editor.destroy()
    }
  },
)

it('keeps checkbox state and tracked deletions in complex cached results', async () => {
  const w14 = 'http://schemas.microsoft.com/office/word/2010/wordml'
  const checkbox =
    '<w:sdt><w:sdtPr><w:id w:val="7"/><w14:checkbox xmlns:w14="' +
    w14 +
    '"><w14:checked w14:val="1"/><w14:checkedState w14:val="2612"/></w14:checkbox></w:sdtPr><w:sdtContent>' +
    text('☒') +
    '</w:sdtContent></w:sdt>'
  const deleted = '<w:del w:id="8" w:author="A"><w:r><w:delText>old</w:delText></w:r></w:del>'
  const bodyXml =
    '<w:p>' +
    text('Label') +
    delimiter('begin') +
    '<w:r><w:instrText>DATE</w:instrText></w:r>' +
    delimiter('separate') +
    text('A') +
    checkbox +
    control(9, deleted) +
    delimiter('end') +
    '</w:p>'
  const parsed = await parseDocx(await buildDocx({ bodyXml }))
  const editor = new Editor({
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  try {
    editor.view.dispatch(editor.state.tr.insertText('X', 1))
    const save = async () => {
      const bytes = await saveDocx(
        parsed,
        pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks,
      )
      return new DOMParser().parseFromString(
        await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string'),
        'application/xml',
      )
    }
    const before = await save()
    const del = before.getElementsByTagNameNS(word, 'del')[0]
    expect(del.getAttributeNS(word, 'id')).toBe('8')
    expect(del.getElementsByTagNameNS(word, 'delText')[0].textContent).toBe('old')
    editor.view.dispatch(refreshFieldValues(editor.state, () => 'Z').tr)
    const after = await save()
    const box = after.getElementsByTagNameNS(word, 'sdt')[0]
    expect(box.getElementsByTagNameNS(word, 'id')[0].getAttributeNS(word, 'val')).toBe('7')
    expect(box.getElementsByTagNameNS(w14, 'checked')[0].getAttributeNS(w14, 'val')).toBe('1')
    expect(box.textContent).toBe('☒')
    expect(after.getElementsByTagNameNS(word, 'delText')[0].textContent).toBe('old')
    expect(refreshFieldValues(editor.state, () => 'Z').count).toBe(0)
  } finally {
    editor.destroy()
  }
})

it('refreshes a structured result once, retaining emptied controls and ordinary field behavior', async () => {
  const ordinary =
    '<w:fldSimple w:instr="DATE"><w:r><w:rPr><w:b/></w:rPr><w:t>B</w:t></w:r></w:fldSimple>' +
    '<w:fldSimple w:instr="DATE">' +
    text('A') +
    '</w:fldSimple>'
  const cached =
    text('A') + control(2, text('BC') + control(3, text('D'))) + control(4, '') + text('E')
  const bodyXml =
    '<w:p>' +
    ordinary +
    '</w:p><w:p>' +
    control(1, '<w:fldSimple w:instr="DATE">' + cached + '</w:fldSimple>') +
    '</w:p>'
  const parsed = await parseDocx(await buildDocx({ bodyXml }))
  const editor = new Editor({
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  try {
    const update = refreshFieldValues(editor.state, () => 'Z')
    expect(update.count).toBe(3)
    editor.view.dispatch(update.tr)
    expect(editor.state.doc.child(0).textContent).toBe('ZZ')
    expect(editor.state.doc.child(1).textContent).toBe('Z')
    const bytes = await saveDocx(
      parsed,
      pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks,
    )
    const docXml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
    const xml = new DOMParser().parseFromString(docXml, 'application/xml')
    const [outer, emptied, inner, blank] = [...xml.getElementsByTagNameNS(word, 'sdt')]
    expect([...outer.getElementsByTagNameNS(word, 'fldChar')]).toHaveLength(3)
    expect(emptied.textContent).toBe('')
    expect(inner.parentNode).toBe(emptied.lastElementChild)
    expect(blank.parentNode).toBe(outer.lastElementChild)
    expect(
      [...xml.getElementsByTagNameNS(word, 'id')].map((el) => el.getAttributeNS(word, 'val')),
    ).toEqual(['1', '2', '3', '4'])
  } finally {
    editor.destroy()
  }
})

it('keeps one editable field across a clipboard round trip and an instruction-only update', async () => {
  const bodyXml =
    '<w:p><w:fldSimple w:instr="DATE">' +
    text('A') +
    control(1, text('B')) +
    text('C') +
    '</w:fldSimple></w:p>'
  const parsed = await parseDocx(await buildDocx({ bodyXml }))
  const editor = new Editor({
    extensions: editorExtensions,
    content: blocksToPmDoc(parsed.blocks) as never,
  })
  try {
    editor.view.dispatch(editor.state.tr.setSelection(TextSelection.create(editor.state.doc, 1, 4)))
    const copy = editor.view.serializeForClipboard(editor.state.selection.content())
    const pasted = PmParser.fromSchema(editor.schema).parseSlice(copy.dom)
    editor.view.dispatch(editor.state.tr.replace(4, 4, pasted))
    const fields = collectFields(editor.state.doc)
    expect(fields.map((f) => [f.from, f.to])).toEqual([
      [1, 4],
      [4, 7],
    ])
    expect(setFieldInstr(editor, fields[1], 'TIME', '')).toBe(true)
    const bytes = await saveDocx(
      parsed,
      pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks).saveBlocks,
    )
    const docXml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
    const xml = new DOMParser().parseFromString(docXml, 'application/xml')
    expect(
      [...xml.getElementsByTagNameNS(word, 'instrText')].map((el) => el.textContent?.trim()),
    ).toEqual(['DATE', 'TIME'])
    expect([...xml.getElementsByTagNameNS(word, 'sdt')].map((el) => el.textContent)).toEqual([
      'B',
      'B',
    ])
  } finally {
    editor.destroy()
  }
})

it.each(['simple', 'complex'])(
  'edits and reopens the controls inside a %s field result',
  async (kind) => {
    const cached = text('a') + control(2, text('bc')) + control(3, '') + text('d')
    const code = kind === 'simple' ? 'DATE' : 'REF anchor \\h'
    const field =
      kind === 'simple'
        ? `<w:fldSimple w:instr="${code}">${cached}</w:fldSimple>`
        : delimiter('begin') +
          `<w:r><w:instrText>${code}</w:instrText></w:r>` +
          delimiter('separate') +
          cached +
          delimiter('end')
    let bytes = await buildDocx({ bodyXml: '<w:p>' + text('Label') + control(1, field) + '</w:p>' })
    for (const edit of ['label', 'cache']) {
      const parsed = await parseDocx(bytes)
      const editor = new Editor({
        extensions: editorExtensions,
        content: blocksToPmDoc(parsed.blocks) as never,
      })
      try {
        expect(editor.state.doc.textContent).toBe((edit === 'label' ? '' : 'X') + 'Labelabcd')
        if (edit === 'label') editor.view.dispatch(editor.state.tr.insertText('X', 1))
        else {
          const inside = editor.state.doc.textContent.indexOf('bc') + 2
          editor.view.dispatch(editor.state.tr.insertText('Y', inside))
          editor.view.dispatch(
            editor.state.tr.addMark(inside, inside + 1, editor.schema.marks.bold.create()),
          )
        }
        const plan = pmDocToSavePlan(editor.getJSON() as PmNode, parsed.blocks)
        bytes = await saveDocx(parsed, plan.saveBlocks)
      } finally {
        editor.destroy()
      }
      const docXml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string')
      const xml = new DOMParser().parseFromString(docXml, 'application/xml')
      const [outer, inner, empty] = [...xml.getElementsByTagNameNS(word, 'sdt')]
      expect(outer.getElementsByTagNameNS(word, 'fldChar')).toHaveLength(3)
      expect(outer.getElementsByTagNameNS(word, 'instrText')[0]?.textContent?.trim()).toBe(code)
      expect(inner.textContent).toBe(edit === 'cache' ? 'bYc' : 'bc')
      expect(empty.textContent).toBe('')
      expect(inner.parentNode).toBe(outer.lastElementChild)
      expect(empty.parentNode).toBe(outer.lastElementChild)
      expect([...outer.lastElementChild!.children].map((el) => el.localName)).toEqual([
        'r',
        'r',
        'r',
        'r',
        'sdt',
        'sdt',
        'r',
        'r',
      ])
      if (edit === 'cache') expect(inner.getElementsByTagNameNS(word, 'b')).toHaveLength(1)
    }
  },
)
