import { Schema } from '@tiptap/pm/model'
import { EditorState } from '@tiptap/pm/state'
import { expect, it } from 'vitest'
import { createModelMeasureWindow } from '../src/renderer/editor/model-measure-window'
import { locatePageLead } from '../src/renderer/editor/page-lead-anchor'

it('resolves page leads from a bounded view to positions in the complete document', () => {
  const schema = new Schema({
    nodes: {
      doc: { content: 'block+' },
      text: { group: 'inline' },
      p: { group: 'block', content: 'inline*', toDOM: () => ['p', 0] },
      picture: { group: 'inline', inline: true, toDOM: () => ['img'] },
      table: { group: 'block', content: 'docTableRow+', toDOM: () => ['table', ['tbody', 0]] },
      docTableRow: { content: 'cell+', toDOM: () => ['tr', 0] },
      cell: { content: 'p+', toDOM: () => ['td', 0] },
    },
  })
  const prefix = schema.node('p', null, schema.text('unmounted prefix'))
  const paragraph = schema.node('p', null, [schema.text('line'), schema.node('picture')])
  const row = schema.node('docTableRow', null, schema.node('cell', null, paragraph))
  const table = schema.node('table', null, [row, row])
  const doc = schema.node('doc', null, [prefix, paragraph, table])
  const window = createModelMeasureWindow(
    document.createElement('div'),
    EditorState.create({ doc }),
  )
  try {
    const { view, sourceFrom } = window.render(1, 3)
    const p = view.dom.querySelector('p')!
    const el = view.dom.querySelector('table')!
    const block = 1
    expect(locatePageLead(view, p, { block, kind: 'block' }, 1, undefined, sourceFrom).pos).toBe(
      prefix.nodeSize,
    )

    const pictureLine = (node: Element) => () => [
      { node, offset: 24, bottom: 44, left: 0, top: 24 },
    ]
    const line = locatePageLead(
      view,
      p,
      { block, kind: 'line', lineOffset: 21 },
      1,
      pictureLine(p.querySelector('img')!),
      sourceFrom,
    )
    expect(doc.nodeAt(line.pos!)?.type.name).toBe('picture')
    expect(line.pos).toBe(prefix.nodeSize + 1 + 'line'.length)
    const previousRects = Range.prototype.getClientRects
    Range.prototype.getClientRects = function () {
      return [{ top: this.startOffset < 2 ? 0 : 24, height: 20 }] as unknown as DOMRectList
    }
    try {
      const textLine = locatePageLead(
        view,
        p,
        { block, kind: 'line', lineOffset: 24 },
        1,
        () => [{ node: p.firstChild as Text, offset: 24, bottom: 44, left: 0, top: 24 }],
        sourceFrom,
      )
      expect(textLine.pos).toBe(prefix.nodeSize + 1 + 2)
    } finally {
      Range.prototype.getClientRects = previousRects
    }

    const lead = { block: 2, kind: 'row', row: 1 } as const
    const located = locatePageLead(view, el, lead, 1, undefined, sourceFrom)
    expect(located.row).toBe(el.rows[1])
    const rowPos = prefix.nodeSize + paragraph.nodeSize + 1 + row.nodeSize
    expect(located.pos).toBe(rowPos)

    const node = el.rows[1].querySelector('img')!
    const cell = { ...lead, kind: 'cell', lineOffset: 23 } as const
    const readCell = () => locatePageLead(view, el, cell, 1, pictureLine(node), sourceFrom)
    expect(readCell().pos).toBe(rowPos + 3 + 'line'.length)
    node.classList.add('doc-nested-table')
    expect(readCell()).toMatchObject({ overlay: true })
    expect(readCell().pos).toBeUndefined()
  } finally {
    window.destroy()
  }
})
