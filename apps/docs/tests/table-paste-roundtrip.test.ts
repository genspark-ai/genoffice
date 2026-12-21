import { describe, expect, it } from 'vitest'
import { Editor } from '@tiptap/core'
import { Fragment, Slice } from '@tiptap/pm/model'
import { NodeSelection } from '@tiptap/pm/state'
import { CellSelection } from '@tiptap/pm/tables'
import { editorExtensions } from '../src/renderer/editor/extensions'

const para = (text: string) => ({ type: 'docParagraph', content: [{ type: 'text', text }] })

const TABLE = {
  type: 'docTable',
  attrs: {
    docxIndex: 3,
    originalStructure: 'sig',
    colWidthsPct: [30, 46, 24],
    widthPx: 592,
    borders: { top: { style: 'single', szEighths: 4, color: '000000' } },
    tblStyleId: 'TableGrid',
    bordersFromStyle: true,
    tblLook: { firstRow: true, bandedRows: false },
    indentTwips: -108,
  },
  content: [
    {
      type: 'docTableRow',
      attrs: {
        heightTwips: 480,
        heightRule: 'exact',
        repeatHeader: true,
        rowRevision: { kind: 'ins' },
      },
      content: [
        {
          type: 'docTableHeader',
          attrs: {
            colspan: 2,
            colwidth: [176, 274],
            fill: '1F4E79',
            borders: { bottom: { style: 'double', szEighths: 6 } },
            rawTcPr: '<w:tcPr><w:shd w:val="clear" w:fill="1F4E79"/></w:tcPr>',
            vAlign: 'center',
            cellRevision: { kind: 'ins' },
          },
          content: [para('a')],
        },
        { type: 'docTableHeader', attrs: { colwidth: [141], noWrap: false }, content: [para('b')] },
      ],
    },
    {
      type: 'docTableRow',
      content: [
        { type: 'docTableCell', attrs: { styleFill: 'EEEEEE' }, content: [para('c')] },
        { type: 'docTableCell', content: [para('d')] },
        { type: 'docTableCell', content: [para('e')] },
      ],
    },
  ],
}

function copyThenPaste(): Editor {
  const editor = new Editor({
    element: document.createElement('div'),
    extensions: editorExtensions,
    content: { type: 'doc', content: [para('before'), TABLE, para('after')] },
  })
  const tablePos = editor.state.doc.child(0).nodeSize
  editor.view.dispatch(
    editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, tablePos)),
  )
  const html = editor.view.serializeForClipboard(editor.state.selection.content()).dom.innerHTML
  editor.commands.insertContentAt(editor.state.doc.content.size, html)
  return editor
}

const tables = (editor: Editor) => {
  const found: ReturnType<Editor['state']['doc']['child']>[] = []
  editor.state.doc.forEach((node) => {
    if (node.type.name === 'docTable') found.push(node)
  })
  return found
}

describe('a copied table keeps its formatting when pasted (genoffice#3037)', () => {
  it('restores table, row and cell formatting', () => {
    const editor = copyThenPaste()
    const [source, pasted] = tables(editor)
    expect(pasted).toBeDefined()
    expect(pasted.attrs).toMatchObject({
      colWidthsPct: [30, 46, 24],
      widthPx: 592,
      borders: source.attrs.borders,
      tblStyleId: 'TableGrid',
      bordersFromStyle: true,
      tblLook: { firstRow: true, bandedRows: false },
      indentTwips: -108,
    })
    const row = pasted.child(0)
    expect(row.attrs).toMatchObject({ heightTwips: 480, heightRule: 'exact', repeatHeader: true })
    const head = row.child(0)
    expect(head.type.name).toBe('docTableHeader')
    expect(head.attrs).toMatchObject({
      colspan: 2,
      colwidth: [176, 274],
      fill: '1F4E79',
      borders: { bottom: { style: 'double', szEighths: 6 } },
      rawTcPr: '<w:tcPr><w:shd w:val="clear" w:fill="1F4E79"/></w:tcPr>',
      vAlign: 'center',
    })
    expect(row.child(1).attrs.noWrap).toBe(false)
    expect(pasted.child(1).child(0).attrs.styleFill).toBe('EEEEEE')
    editor.destroy()
  })

  it('leaves identity and revision attrs behind: the paste is new content', () => {
    const editor = copyThenPaste()
    const pasted = tables(editor)[1]
    expect(pasted.attrs.docxIndex).toBeNull()
    expect(pasted.attrs.originalStructure).toBeNull()
    expect(pasted.child(0).attrs.rowRevision).toBeNull()
    expect(pasted.child(0).child(0).attrs.cellRevision).toBeNull()
    editor.destroy()
  })

  it('a copied cell range is rows without the table, so it carries no table grid', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: { type: 'doc', content: [TABLE, para('after')] },
    })
    // the first cell of the second row, alone
    const cell = editor.state.doc.resolve(1 + editor.state.doc.child(0).child(0).nodeSize + 1)
    editor.view.dispatch(editor.state.tr.setSelection(new CellSelection(cell)))
    const slice = editor.state.selection.content()
    expect(slice.content.firstChild?.type.name).toBe('docTableRow')
    const html = editor.view.serializeForClipboard(slice).dom.innerHTML
    editor.commands.insertContentAt(editor.state.doc.content.size, html)
    const pasted = tables(editor)[1]
    expect(pasted.child(0).childCount).toBe(1)
    expect(pasted.attrs).toMatchObject({ colWidthsPct: null, widthPx: null, tblStyleId: null })
    expect(pasted.child(0).child(0).attrs.styleFill).toBe('EEEEEE')
    editor.destroy()
  })

  it('a whole table keeps a grid shorter than its first row', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [{ ...TABLE, attrs: { ...TABLE.attrs, colWidthsPct: [40, 60] } }, para('after')],
      },
    })
    editor.view.dispatch(editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, 0)))
    const html = editor.view.serializeForClipboard(editor.state.selection.content()).dom.innerHTML
    editor.commands.insertContentAt(editor.state.doc.content.size, html)
    expect(tables(editor)[1].attrs).toMatchObject({ colWidthsPct: [40, 60], widthPx: 592 })
    editor.destroy()
  })

  it('strips revision markup from the raw property bytes', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: {
        type: 'doc',
        content: [
          {
            type: 'docTable',
            content: [
              {
                type: 'docTableRow',
                attrs: {
                  rawTrPr: '<w:trPr><w:cantSplit/><w:ins w:id="1" w:author="a"></w:ins></w:trPr>',
                },
                content: [
                  {
                    type: 'docTableCell',
                    attrs: {
                      rawTcPr:
                        '<w:tcPr><w:cellIns w:id="2" w:author="a"/><w:shd w:fill="FF0000"/><w:tcPrChange w:id="3" w:author="a"><w:tcPr><w:shd w:fill="00FF00"/></w:tcPr></w:tcPrChange></w:tcPr>',
                    },
                    content: [para('x')],
                  },
                ],
              },
            ],
          },
          para('after'),
        ],
      },
    })
    const html = editor.view.serializeForClipboard(
      new Slice(Fragment.from(editor.state.doc.child(0)), 0, 0),
    ).dom.innerHTML
    editor.commands.insertContentAt(editor.state.doc.content.size, html)
    const row = tables(editor)[1].child(0)
    expect(row.attrs.rawTrPr).toBe('<w:trPr><w:cantSplit/></w:trPr>')
    expect(row.child(0).attrs.rawTcPr).toBe('<w:tcPr><w:shd w:fill="FF0000"/></w:tcPr>')
    editor.destroy()
  })

  it('reads a foreign table with defaults and drops a wrong-typed payload', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: `<table class="doc-table" data-tbl-clip='{"widthPx":"wide","tblStyleId":7,"indentTwips":20}'><tr><td data-tbl-clip="not json"><p>x</p></td></tr></table>`,
    })
    const table = tables(editor)[0]
    expect(table.attrs).toMatchObject({ widthPx: null, tblStyleId: null, indentTwips: 20 })
    expect(table.child(0).child(0).attrs.fill).toBeNull()
    editor.destroy()
  })

  it.each([
    ['content inside the properties', '<w:trPr><w:p/></w:trPr>'],
    ['a second element after them', '<w:trPr></w:trPr><w:tc><w:p/></w:tc><w:trPr></w:trPr>'],
    ['markup that does not close', '<w:trPr><w:cantSplit></w:trPr>'],
    ['another element', '<w:tcPr><w:cantSplit/></w:tcPr>'],
    ['a relationship', '<w:trPr><w:cantSplit r:id="rId9"/></w:trPr>'],
    ['a prefix the file may not declare', '<w:trPr><zz:x/></w:trPr>'],
    ['an attribute of another namespace', '<w:trPr><w:cantSplit w14:x="1"/></w:trPr>'],
    ['a bookmark', '<w:trPr><w:bookmarkStart w:id="1" w:name="b"/></w:trPr>'],
    ['a link', '<w:trPr><w:hyperlink w:anchor="b"/></w:trPr>'],
    ['a field', '<w:trPr><w:fldSimple w:instr="PAGE"/></w:trPr>'],
    ['a revision', '<w:trPr><w:ins w:id="1" w:author="a"/></w:trPr>'],
    ['a property nested where Word never puts it', '<w:trPr><w:jc><w:jc/></w:jc></w:trPr>'],
    ['text between the properties', '<w:trPr>x<w:cantSplit/></w:trPr>'],
    ['a comment', '<w:trPr><!-- x --><w:cantSplit/></w:trPr>'],
  ])('leaves raw property bytes with %s behind', (_name, raw) => {
    const clip = JSON.stringify({ rawTrPr: raw, rawTblPrEx: raw, cantSplit: true })
    const cell = JSON.stringify({ rawTcPr: raw.replace(/trPr/g, 'tcPr'), fill: 'FF0000' })
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: `<table><tr data-tbl-clip='${clip}'><td data-tbl-clip='${cell}'><p>x</p></td></tr></table>`,
    })
    const row = tables(editor)[0].child(0)
    expect(row.attrs).toMatchObject({ rawTrPr: null, rawTblPrEx: null, cantSplit: true })
    if (!raw.startsWith('<w:tcPr'))
      expect(row.child(0).attrs).toMatchObject({ rawTcPr: null, fill: 'FF0000' })
    editor.destroy()
  })

  it('keeps the raw properties Word writes on a row, its exceptions and a cell', () => {
    const row =
      '<w:trPr><w:cantSplit/><w:trHeight w:val="400" w:hRule="exact"/><w:jc w:val="center"/></w:trPr>'
    const ex =
      '<w:tblPrEx><w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders>' +
      '<w:tblCellMar><w:left w:w="100" w:type="dxa"/></w:tblCellMar></w:tblPrEx>'
    const cell =
      '<w:tcPr><w:tcW w:w="2400" w:type="dxa"/><w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>' +
      '<w:tcBorders><w:tl2br w:val="single" w:sz="4" w:space="0" w:color="FF0000"/></w:tcBorders>' +
      '<w:shd w:val="clear" w:color="auto" w:fill="1F4E79" w:themeFill="accent1"/>' +
      '<w:tcMar><w:start w:w="0" w:type="dxa"/></w:tcMar><w:textDirection w:val="btLr"/>' +
      '<w:vAlign w:val="center"/><w:hideMark/></w:tcPr>'
    const clip = JSON.stringify({ rawTrPr: row, rawTblPrEx: ex })
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: `<table><tr data-tbl-clip='${clip}'><td data-tbl-clip='${JSON.stringify({ rawTcPr: cell })}'><p>x</p></td></tr></table>`,
    })
    const pasted = tables(editor)[0].child(0)
    expect(pasted.attrs).toMatchObject({ rawTrPr: row, rawTblPrEx: ex })
    expect(pasted.child(0).attrs.rawTcPr).toBe(cell)
    editor.destroy()
  })

  it('reads no raw property bytes from attributes of the elements themselves', () => {
    const editor = new Editor({
      element: document.createElement('div'),
      extensions: editorExtensions,
      content: `<table><tr rawtrpr="&lt;w:trPr/&gt;" rawtblprex="x"><td rawtcpr="&lt;w:p/&gt;"><p>x</p></td></tr></table>`,
    })
    const row = tables(editor)[0].child(0)
    expect(row.attrs).toMatchObject({ rawTrPr: null, rawTblPrEx: null })
    expect(row.child(0).attrs.rawTcPr).toBeNull()
    editor.destroy()
  })

  it('the page itself carries no payload', () => {
    const editor = copyThenPaste()
    expect(editor.getHTML()).not.toContain('data-tbl-clip')
    editor.destroy()
  })
})
