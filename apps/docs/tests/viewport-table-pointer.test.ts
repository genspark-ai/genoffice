import { Schema } from '@tiptap/pm/model'
import { EditorState, TextSelection, type Transaction } from '@tiptap/pm/state'
import {
  CellSelection,
  mergeCells,
  tableEditing,
  tableEditingKey,
  tableNodes,
} from '@tiptap/pm/tables'
import { expect, it, vi } from 'vitest'
import { createModelMeasureWindow } from '../src/renderer/editor/model-measure-window'
import { installViewportPointerSelection } from '../src/renderer/editor/viewport-pointer-selection'
import {
  createViewportSurface,
  type ViewportSurface,
} from '../src/renderer/editor/viewport-surface'

const schema = new Schema({
  nodes: {
    doc: { content: 'block+' },
    paragraph: { group: 'block', content: 'text*', toDOM: () => ['p', 0] },
    text: {},
    ...tableNodes({ tableGroup: 'block', cellContent: 'paragraph+', cellAttributes: {} }),
  },
})
const paragraph = (s: string) => schema.node('paragraph', null, schema.text(s))

it.each([false, true])(
  'selects and merges the rectangle across page hosts (reverse=%s)',
  (reverse) => {
    const table = schema.node(
      'table',
      null,
      [
        ['a', 'b', 'c'],
        ['d', 'e', 'f'],
        ['g', 'h', 'i'],
      ].map((row) =>
        schema.node(
          'table_row',
          null,
          row.map((s) => schema.node('table_cell', null, paragraph(s))),
        ),
      ),
    )
    const prefix = paragraph('prefix')
    const doc = schema.node('doc', null, [prefix, table])
    let state = EditorState.create({ doc, plugins: [tableEditing()] })
    const read = () => ({ state, revision: 0 })
    const canvas = document.createElement('div')
    document.body.append(canvas)
    const lifetime = new AbortController()
    const surfaces: ViewportSurface[] = []
    const dispatch = (tr: Transaction) => {
      const applied = state.applyTransaction(tr)
      state = applied.state
      for (const surface of surfaces) surface.reconcile(applied.transactions)
      return applied.transactions
    }
    const box = { left: 0, top: 0, width: 180, height: 180 }
    const tableBlock = { from: prefix.nodeSize, to: doc.content.size, box }
    const elementFromPoint = Object.getOwnPropertyDescriptor(document, 'elementFromPoint')
    try {
      // Two editable bodies and the inert, clipped copy of a repeated header.
      for (const blocks of [
        [{ from: 0, to: prefix.nodeSize, box }, tableBlock],
        [tableBlock],
        [tableBlock],
      ]) {
        const mount = document.createElement('div')
        canvas.append(mount)
        const editable = surfaces.length < 2
        const surface = createViewportSurface(mount, {
          readSource: read,
          dispatch,
          editable: () => editable,
          requestRange: vi.fn(),
        })
        surface.publish({
          publication: 1,
          revision: 0,
          sequence: 1,
          content: { canvas: box, blocks },
        })
        surfaces.push(surface)
      }
      installViewportPointerSelection(
        canvas,
        { read, dispatch },
        (target) => surfaces.find((s) => s.view!.dom.contains(target)),
        lifetime.signal,
      )
      const ends = [0, 7].map((cellIndex, i) => {
        const view = surfaces[i].view!
        const p = view.dom.querySelectorAll('td p')[cellIndex]
        const local = view.posAtDOM(p, 0)
        vi.spyOn(view, 'posAtCoords').mockReturnValue({ pos: local, inside: local - 1 })
        const sourceCell = local + (i === 1 ? prefix.nodeSize : 0) - 2
        return { p, sourceCell }
      })
      if (reverse) ends.reverse()
      const [start, end] = ends
      Object.defineProperty(document, 'elementFromPoint', {
        configurable: true,
        value: () => end.p,
      })
      start.p.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, buttons: 1 }))
      end.p.dispatchEvent(new MouseEvent('mousemove', { bubbles: true, buttons: 1, clientX: 20 }))
      expect(tableEditingKey.getState(state)).toBe(start.sourceCell)
      end.p.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, clientX: 20 }))
      expect(tableEditingKey.getState(state)).toBeNull()
      expect(state.selection.toJSON()).toEqual({
        type: 'cell',
        anchor: start.sourceCell,
        head: end.sourceCell,
      })
      expect(state.selection.ranges).toHaveLength(6)
      for (const surface of surfaces) {
        expect(surface.view!.state.selection).toBeInstanceOf(CellSelection)
        expect(
          Array.from(surface.view!.dom.querySelectorAll('.selectedCell'), (el) => el.textContent),
        ).toEqual(['a', 'b', 'd', 'e', 'g', 'h'])
      }
      expect(mergeCells(state, dispatch)).toBe(true)
      const merged = state.doc.child(1).firstChild!.firstChild!
      expect(merged.attrs).toMatchObject({ colspan: 2, rowspan: 3 })
      expect(merged.textContent).toBe('abdegh')
      // The merge leaves its cell selected in the updated revision. Captured
      // geometry must still allow that highlight to clear on a later click.
      expect(state.selection).toBeInstanceOf(CellSelection)
      const measured = createModelMeasureWindow(document.createElement('div'), state)
      try {
        expect(
          measured.render(0, state.doc.childCount).view.dom.querySelector('.selectedCell'),
        ).toBeNull()
      } finally {
        measured.destroy()
      }
      dispatch(state.tr.setSelection(TextSelection.create(state.doc, 1)))
      expect(canvas.querySelector('.selectedCell')).toBeNull()
    } finally {
      lifetime.abort()
      surfaces.forEach((surface) => surface.destroy())
      canvas.remove()
      if (elementFromPoint) Object.defineProperty(document, 'elementFromPoint', elementFromPoint)
      else Reflect.deleteProperty(document, 'elementFromPoint')
      vi.restoreAllMocks()
    }
  },
)
