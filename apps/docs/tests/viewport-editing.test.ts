import { Schema } from '@tiptap/pm/model'
import { AllSelection, EditorState, NodeSelection, TextSelection } from '@tiptap/pm/state'
import { Decoration, DecorationSet } from '@tiptap/pm/view'
import { describe, expect, it } from 'vitest'
import {
  createViewportEditing,
  projectViewportFollowUps,
  projectViewportTransaction,
  needsGeometryPublication,
  viewportPlacementMapping,
} from '../src/renderer/editor/viewport-editing'

import { COMMIT_GEOMETRY } from '../src/renderer/editor/geometry-edit'
import { PHASED_APPEND } from '../src/renderer/editor/streaming-tail-guard'

const schema = new Schema({
  nodes: {
    doc: { content: '(docParagraph | docTable | docProtected)+' },
    docProtected: { atom: true, attrs: { docxIndex: {}, width: {} } },
    docTable: {
      content: 'docTableRow+',
      tableRole: 'table',
      attrs: { widthPx: { default: null } },
    },
    docTableRow: { content: 'docTableCell+', tableRole: 'row' },
    docTableCell: {
      content: 'docParagraph+',
      tableRole: 'cell',
      attrs: { rowspan: { default: 1 }, colwidth: { default: null } },
    },
    docParagraph: { content: 'inline*' },
    docInlineImage: {
      inline: true,
      group: 'inline',
      atom: true,
      attrs: {
        name: {},
        width: { default: 100 },
        wrap: { default: null },
        rule: { default: false },
      },
    },
    text: { group: 'inline' },
  },
})

const paragraph = (text: string) => schema.nodes.docParagraph.create(null, schema.text(text))

function textViewport() {
  const source = schema.node('doc', null, [
    paragraph('abc'),
    paragraph('abc'),
    paragraph('DEF'),
    paragraph('xyz'),
  ])
  const viewport = createViewportEditing(source, [
    { from: 5, to: 10 },
    { from: 10, to: 15 },
  ])!
  return {
    source,
    viewport,
    local: EditorState.create({ doc: viewport.doc }),
    authoritative: EditorState.create({ doc: source }),
  }
}

function pictureDocument() {
  const pictures = ['first', 'second', 'third', 'fourth'].map((name) =>
    schema.nodes.docInlineImage.create({ name }),
  )
  const source = schema.node('doc', null, [
    paragraph('abc'),
    schema.nodes.docParagraph.create(null, pictures),
    paragraph('xyz'),
  ])
  return { source, pictures }
}

describe('editable document viewport', () => {
  it('keeps the measured slot for a legacy markup edit but not for an object replacement', () => {
    const leaf = schema.nodes.docProtected.create({ docxIndex: 12, width: 100 })
    const doc = schema.node('doc', null, [leaf, paragraph('Caption')])
    const state = EditorState.create({ doc })
    const placement = DecorationSet.create(doc, [Decoration.node(0, 1, { style: 'left:35px' })])
    const edit = state.tr.setNodeMarkup(0, undefined, { ...leaf.attrs, width: 120 })
    expect(edit.mapping.mapResult(0).deleted).toBe(true)
    expect(placement.map(viewportPlacementMapping(edit), edit.doc).find()).toHaveLength(1)
    expect(needsGeometryPublication(edit.setMeta(COMMIT_GEOMETRY, true))).toBe(false)

    const replacement = state.tr
      .replaceWith(
        0,
        1,
        schema.nodes.docProtected.create({
          docxIndex: 13,
          width: 100,
        }),
      )
      .setMeta(COMMIT_GEOMETRY, true)
    expect(
      placement.map(viewportPlacementMapping(replacement), replacement.doc).find(),
    ).toHaveLength(0)
    expect(needsGeometryPublication(replacement)).toBe(true)
  })

  it('projects visible table rows while committing a column resize to the whole table', () => {
    const rows = ['first', 'middle', 'last'].map((text) =>
      schema.node('docTableRow', null, [schema.node('docTableCell', null, [paragraph(text)])]),
    )
    const lead = paragraph('before')
    const table = schema.node('docTable', null, rows)
    const source = schema.node('doc', null, [lead, table])
    const tableStart = lead.nodeSize
    const rowStart = tableStart + 1 + rows[0].nodeSize
    const viewport = createViewportEditing(source, [
      {
        from: tableStart,
        to: tableStart + table.nodeSize,
        tableRows: { from: rowStart, to: rowStart + rows[1].nodeSize },
      },
    ])!
    expect(viewport.doc.textContent).toBe('middle')
    const owner = EditorState.create({ doc: source })
    const page = EditorState.create({ doc: viewport.doc })
    const edit = projectViewportTransaction(
      viewport,
      owner,
      page.tr.setNodeAttribute(0, 'widthPx', 120),
    )!
    expect(edit.doc.child(1).childCount).toBe(3)
    expect(edit.doc.child(1).attrs.widthPx).toBe(120)
    const mirrored = projectViewportFollowUps(viewport, page, page.tr, [edit])!
    expect(mirrored.doc.firstChild?.attrs.widthPx).toBe(120)
    expect(mirrored.doc.textContent).toBe('middle')
  })

  it('keeps only the measured page when the import materializes more source at its edge', () => {
    const opened = schema.node('doc', null, [paragraph('first page')])
    const viewport = createViewportEditing(opened, [{ from: 0, to: opened.content.size }])!
    const local = EditorState.create({ doc: viewport.doc })
    const authoritative = EditorState.create({ doc: opened })
    const hydrate = authoritative.tr
      .insert(opened.content.size, paragraph('unmeasured tail'))
      .setMeta(PHASED_APPEND, true)
    const rendered = projectViewportFollowUps(viewport, local, local.tr, [hydrate])
    expect(rendered?.doc).toBe(local.doc)
    expect(hydrate.doc.textContent).toBe('first pageunmeasured tail')
  })

  it('resizes a visible grid without replacing the authoritative selection', () => {
    const table = schema.node('docTable', null, [
      schema.node('docTableRow', null, schema.node('docTableCell', null, paragraph('cell'))),
    ])
    const lead = paragraph('outside')
    const source = schema.node('doc', null, [lead, table])
    const viewport = createViewportEditing(source, [
      { from: lead.nodeSize, to: source.content.size },
    ])!
    const local = EditorState.create({ doc: viewport.doc })
    const authoritative = EditorState.create({ doc: source })
    const resize = local.tr.setNodeAttribute(0, 'widthPx', 80).setNodeAttribute(2, 'colwidth', [80])
    for (const selection of [
      TextSelection.create(source, 1),
      TextSelection.create(source, 1, source.content.size - 4),
      new AllSelection(source),
    ]) {
      const selected = authoritative.apply(authoritative.tr.setSelection(selection))
      const committed = projectViewportTransaction(viewport, selected, resize)!
      expect(committed.selection.eq(selection)).toBe(true)
      expect(committed.doc.lastChild?.attrs.widthPx).toBe(80)
      expect(committed.doc.lastChild?.firstChild?.firstChild?.attrs.colwidth).toEqual([80])
      expect(committed.doc.firstChild).toBe(lead)
    }
    const all = authoritative.apply(authoritative.tr.setSelection(new AllSelection(source)))
    expect(
      projectViewportTransaction(viewport, all, local.tr.setNodeAttribute(2, 'rowspan', 2)),
    ).toBeUndefined()
  })

  it('maps a merged-cell text continuation without changing its table siblings', () => {
    const cell = schema.node('docTableCell', { rowspan: 2 }, [
      paragraph('before middle after'),
      paragraph('next in the same cell'),
    ])
    const neighbour = schema.node('docTableCell', null, paragraph('neighbour'))
    const table = schema.node('docTable', null, [
      schema.node('docTableRow', null, [cell, neighbour]),
      schema.node('docTableRow', null, neighbour),
    ])
    const source = schema.node('doc', null, [paragraph('lead'), table])
    const tableFrom = source.firstChild!.nodeSize
    const position = tableFrom + 3
    const from = position + 1 + 'before '.length
    const blocks = [
      {
        from: tableFrom,
        to: tableFrom + table.nodeSize,
        tableCellText: { position, from, to: from + 'middle'.length },
      },
    ]
    const viewport = createViewportEditing(source, blocks)!
    expect(viewport.doc.textContent).toBe('middle')
    expect(viewport.toSource(1)).toBe(from)
    expect(viewport.toLocal(from - 1)).toBeUndefined()

    const local = EditorState.create({ doc: viewport.doc })
    const authoritative = EditorState.create({ doc: source })
    const edit = local.tr.insertText('!', 7)
    edit.setSelection(TextSelection.create(edit.doc, 8))
    const projected = projectViewportTransaction(viewport, authoritative, edit)!
    const row = projected.doc.lastChild!.firstChild!
    expect(projected.selection.from).toBe(from + 7)
    expect(row.firstChild!.attrs.rowspan).toBe(2)
    expect(row.firstChild!.firstChild!.textContent).toBe('before middle! after')
    expect(row.firstChild!.lastChild).toBe(cell.lastChild)
    expect(row.lastChild).toBe(neighbour)
    expect(projectViewportTransaction(viewport, authoritative, local.tr.split(4))).toBeUndefined()

    const accepted = authoritative.apply(projected)
    const followUp = accepted.tr.insertText('?', from + 7)
    expect(projectViewportFollowUps(viewport, local, edit, [followUp])?.doc.textContent).toBe(
      'middle!?',
    )
    expect(createViewportEditing(source, [{ ...blocks[0], from: 0 }])).toBeUndefined()
    expect(
      createViewportEditing(source, [
        { ...blocks[0], tableCellText: { position, from, to: from + cell.nodeSize } },
      ]),
    ).toBeUndefined()
  })

  it('maps an interior paragraph continuation to its original text and preserves offscreen text', () => {
    const source = schema.node('doc', null, [paragraph('before middle after')])
    const viewport = createViewportEditing(source, [
      { from: 0, to: source.content.size, paragraph: { from: 8, to: 14 } },
    ])!
    expect(viewport.doc.textContent).toBe('middle')
    expect(viewport.toSource(1)).toBe(8)
    expect(viewport.toLocal(14)).toBe(7)
    expect(viewport.toLocal(15)).toBeUndefined()

    const local = EditorState.create({ doc: viewport.doc })
    const authoritative = EditorState.create({ doc: source })
    const transaction = projectViewportTransaction(
      viewport,
      authoritative,
      local.tr.insertText('!', 7),
    )
    expect(transaction?.doc.textContent).toBe('before middle! after')
    expect(projectViewportTransaction(viewport, authoritative, local.tr.split(4))).toBeUndefined()
  })

  it('translates multiple text steps and a backward selection while retaining offscreen blocks', () => {
    const { source, viewport, local, authoritative } = textViewport()
    expect(viewport.doc.textContent).toBe('abcDEF')
    expect(viewport.toSource(0)).toBe(5)
    expect(viewport.toSource(10)).toBe(15)
    expect(viewport.toLocal(4)).toBeUndefined()

    const edit = local.tr.insertText('中', 2).insertText('!', 8).setTime(123)
    edit.setSelection(TextSelection.create(edit.doc, 10, 3))
    const projected = projectViewportTransaction(viewport, authoritative, edit)!
    const next = authoritative.apply(projected)

    expect(projected.time).toBe(123)
    expect(next.doc.textContent).toBe('abca中bcD!EFxyz')
    expect(next.doc.firstChild).toBe(source.firstChild)
    expect(next.doc.lastChild).toBe(source.lastChild)
    expect([next.selection.anchor, next.selection.head]).toEqual([15, 8])
  })

  it('allows an interior split but rejects structural operations at the cropped root edges', () => {
    const { viewport, local, authoritative } = textViewport()
    const split = projectViewportTransaction(viewport, authoritative, local.tr.split(2))!
    expect(split.doc.childCount).toBe(5)
    expect(split.doc.child(1).textContent).toBe('a')
    expect(split.doc.child(2).textContent).toBe('bc')

    expect(
      projectViewportTransaction(viewport, authoritative, local.tr.delete(0, 5)),
    ).toBeUndefined()
    expect(
      projectViewportTransaction(viewport, authoritative, local.tr.delete(5, 10)),
    ).toBeUndefined()
    expect(
      projectViewportTransaction(
        viewport,
        authoritative,
        local.tr.setSelection(new AllSelection(local.doc)),
      ),
    ).toBeUndefined()
  })

  it('preserves only supported native input metadata on a projected edit', () => {
    const { viewport, local, authoritative } = textViewport()
    const edit = local.tr
      .insertText('文', 2)
      .setMeta('composition', 17)
      .setMeta('uiEvent', 'paste')
      .setMeta('pointer', true)
      .setMeta('application-private', { blocked: true })
    const projected = projectViewportTransaction(viewport, authoritative, edit)!
    expect(projected.getMeta('composition')).toBe(17)
    expect(projected.getMeta('uiEvent')).toBe('paste')
    expect(projected.getMeta('pointer')).toBe(true)
    expect(projected.getMeta('application-private')).toBeUndefined()
  })

  it('maps only the real picture positions and resizes a visible picture by identity', () => {
    const { source, pictures } = pictureDocument()
    const viewport = createViewportEditing(source, [
      {
        from: 5,
        to: 11,
        pictures: [
          { from: 7, to: 8 },
          { from: 8, to: 9 },
        ],
      },
    ])!
    expect(viewport.doc.firstChild?.childCount).toBe(2)
    expect(viewport.doc.firstChild?.firstChild).toBe(pictures[1])
    expect(viewport.toSource(0)).toBeUndefined()
    expect(viewport.toSource(1)).toBe(7)
    expect(viewport.toSource(3)).toBe(9)
    expect(viewport.toSource(4)).toBeUndefined()
    expect(viewport.toLocal(6)).toBeUndefined()
    expect(viewport.toLocal(8)).toBe(2)
    expect(viewport.toLocal(10)).toBeUndefined()

    const local = EditorState.create({ doc: viewport.doc })
    const authoritative = EditorState.create({ doc: source })
    const edit = local.tr.setNodeAttribute(1, 'width', 250)
    edit.setSelection(NodeSelection.create(edit.doc, 1))
    const projected = projectViewportTransaction(viewport, authoritative, edit)!
    const result = projected.doc.child(1)
    expect(projected.selection).toBeInstanceOf(NodeSelection)
    expect(projected.selection.anchor).toBe(7)
    expect(result.child(0)).toBe(pictures[0])
    expect(result.child(1).attrs).toMatchObject({ name: 'second', width: 250 })
    expect(result.child(2)).toBe(pictures[2])
    expect(result.child(3)).toBe(pictures[3])
    expect(projectViewportTransaction(viewport, authoritative, local.tr.split(2))).toBeUndefined()
  })

  it('keeps adjacent whole blocks editable beside a cropped picture paragraph', () => {
    const { source } = pictureDocument()
    const viewport = createViewportEditing(source, [
      {
        from: 5,
        to: 11,
        pictures: [
          { from: 8, to: 9 },
          { from: 9, to: 10 },
        ],
      },
      { from: 11, to: 16 },
    ])!
    expect(viewport.toSource(4)).toBe(11)
    const local = EditorState.create({ doc: viewport.doc })
    const authoritative = EditorState.create({ doc: source })
    const projected = projectViewportTransaction(
      viewport,
      authoritative,
      local.tr.insertText('!', 6),
    )!
    expect(projected.doc.lastChild?.textContent).toBe('x!yz')
    expect(projected.doc.child(1)).toBe(source.child(1))
  })

  it('refuses block holes, omitted interior pictures, and an unavailable picture fragment', () => {
    const { source } = pictureDocument()
    expect(
      createViewportEditing(source, [
        { from: 0, to: 5 },
        { from: 11, to: 16 },
      ]),
    ).toBeUndefined()
    expect(
      createViewportEditing(source, [
        { from: 0, to: 5 },
        { from: 5, to: 11, pictures: [{ from: 7, to: 8 }] },
        { from: 11, to: 16 },
      ]),
    ).toBeUndefined()
    expect(
      createViewportEditing(source, [
        {
          from: 5,
          to: 11,
          pictures: [
            { from: 6, to: 7 },
            { from: 8, to: 9 },
          ],
        },
      ]),
    ).toBeUndefined()
    expect(createViewportEditing(source, [{ from: 5, to: 11, pictures: [] }])).toBeUndefined()
  })

  it('rejects a stale revision even when its replacement has identical content', () => {
    const { source, viewport, local, authoritative } = textViewport()
    const newer = EditorState.create({ doc: schema.nodeFromJSON(source.toJSON()) })
    expect(newer.doc.eq(source)).toBe(true)
    expect(projectViewportTransaction(viewport, newer, local.tr.insertText('!', 2))).toBeUndefined()
    const staleLocal = EditorState.create({ doc: schema.nodeFromJSON(viewport.doc.toJSON()) })
    expect(
      projectViewportTransaction(viewport, authoritative, staleLocal.tr.insertText('!', 2)),
    ).toBeUndefined()
  })
})
