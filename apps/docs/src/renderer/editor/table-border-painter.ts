import { Extension } from '@tiptap/core'
import { Plugin, PluginKey, type EditorState, type Transaction } from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { TableMap, isInTable } from '@tiptap/pm/tables'
import type { CellBorder, CellBorders } from '@genoffice/docx-engine'
import { HEADING_COLLAPSE_KEEP } from './heading-collapse'
import { PERM_REGIONS_LOAD } from './perm-regions'

/**
 * Word's Border Painter (Table Design ▸ Borders): while it is on, a click on a
 * cell draws the current pen (line style, weight, color) on the cell edge
 * nearest the pointer, and dragging keeps drawing on each edge passed. The
 * neighbour across the edge gets the same line, so the collapsed border reads
 * the same from both cells. Escape, or the button again, turns it off, and so
 * does the selection leaving the table or another document taking the
 * editor's place: a later click in a table then places the caret again.
 */

type Side = 'top' | 'right' | 'bottom' | 'left'

const OPPOSITE: Record<Side, Side> = { top: 'bottom', bottom: 'top', left: 'right', right: 'left' }

export interface TableBorderPainterStorage {
  active: boolean
  pen: CellBorder
  /** told when the painter turns on or off, so the ribbon button can follow */
  onChange: ((active: boolean) => void) | null
}

declare module '@tiptap/core' {
  interface Storage {
    tableBorderPainter: TableBorderPainterStorage
  }
}

/** the edge of a cell box nearest a point */
export function nearestSide(
  box: { left: number; top: number; right: number; bottom: number },
  x: number,
  y: number,
): Side {
  const distances: Array<[Side, number]> = [
    ['top', Math.abs(y - box.top)],
    ['bottom', Math.abs(box.bottom - y)],
    ['left', Math.abs(x - box.left)],
    ['right', Math.abs(box.right - x)],
  ]
  return distances.reduce((best, next) => (next[1] < best[1] ? next : best))[0]
}

/** the cell's own pos and its table around a DOM cell, or null outside an editable body table */
function cellAt(view: EditorView, el: Element | null) {
  const dom = el?.closest('td, th')
  if (!dom || !view.dom.contains(dom)) return null
  let pos: number
  try {
    pos = view.posAtDOM(dom, 0) - 1
  } catch {
    return null
  }
  const $cell = view.state.doc.resolve(pos)
  const cell = $cell.nodeAfter
  if (!cell || cell.type.spec.tableRole?.includes('cell') !== true) return null
  const table = $cell.node(-1)
  if (table.type.spec.tableRole !== 'table') return null
  return { dom, pos, cell, table, tableStart: $cell.start(-1) }
}

/**
 * Whether the editor would take `tr` as an edit of its own: every
 * filterTransaction hook (editing restrictions, locked sections, the
 * streaming tail) passes it as it stands, before a drag's meta joins it to the
 * stroke. A guard lets an appended transaction through as the follow-up of an
 * edit it already allowed, so each edge is judged here, unjoined.
 */
function allowedAsEdit(state: EditorState, tr: Transaction): boolean {
  return state.plugins.every((plugin) => {
    const filter = plugin.spec.filterTransaction
    return !filter || filter.call(plugin, tr, state)
  })
}

/**
 * Draws the pen on one side of a cell and on the neighbour sharing that edge.
 * Returns the transaction when it was applied, null when the editor refused
 * it (restricted editing, a locked section): a refused edge changes nothing
 * and starts no stroke. `stroke` is the first applied transaction of the same
 * drag: the history joins the later ones to it, so one drag undoes as one
 * step whatever cells it crossed (the history alone only merges edits that
 * touch each other).
 */
export function paintEdge(
  view: EditorView,
  cellPos: number,
  side: Side,
  pen: CellBorder,
  stroke: Transaction | null = null,
): Transaction | null {
  const { state } = view
  const $cell = state.doc.resolve(cellPos)
  const table = $cell.node(-1)
  const tableStart = $cell.start(-1)
  const map = TableMap.get(table)
  const rect = map.findCell(cellPos - tableStart)
  const setSide = (pos: number, which: Side) => {
    const node = tr.doc.nodeAt(pos)
    if (!node) return
    const borders = { ...((node.attrs.borders as CellBorders | null) ?? {}), [which]: pen }
    tr = tr.setNodeMarkup(pos, undefined, { ...node.attrs, borders })
  }
  let tr = state.tr
  setSide(cellPos, side)
  // the cells across the edge, along the whole edge of a merged cell
  const across: number[] = []
  if (side === 'top' && rect.top > 0)
    for (let c = rect.left; c < rect.right; c++) across.push((rect.top - 1) * map.width + c)
  if (side === 'bottom' && rect.bottom < map.height)
    for (let c = rect.left; c < rect.right; c++) across.push(rect.bottom * map.width + c)
  // the sides are the ones on screen, and a right-to-left table lays its grid
  // columns out from the right: the cell to the left is the next column
  const rtl = table.attrs.bidiVisual === true
  if (side === (rtl ? 'right' : 'left') && rect.left > 0)
    for (let r = rect.top; r < rect.bottom; r++) across.push(r * map.width + rect.left - 1)
  if (side === (rtl ? 'left' : 'right') && rect.right < map.width)
    for (let r = rect.top; r < rect.bottom; r++) across.push(r * map.width + rect.right)
  for (const pos of new Set(across.map((index) => map.map[index])))
    setSide(tableStart + pos, OPPOSITE[side])
  if (!allowedAsEdit(state, tr)) return null
  if (stroke) tr = tr.setMeta('appendedTransaction', stroke)
  view.dispatch(tr)
  return view.state.doc === state.doc ? null : tr
}

/** turns the Border Painter on or off and redraws its pointer */
export function switchBorderPainter(
  storage: TableBorderPainterStorage,
  view: EditorView,
  active: boolean,
): void {
  if (storage.active === active) return
  storage.active = active
  storage.onChange?.(active)
  view.dispatch(view.state.tr)
}

/**
 * Plugin state: a token replaced whenever a whole other document is loaded in
 * (a file opened, a new one, an AI rollback); the reload after a save shows
 * the same document and keeps it.
 */
const loadKey = new PluginKey<object>('tableBorderPainterLoad')

export const TableBorderPainterExtension = Extension.create<object, TableBorderPainterStorage>({
  name: 'tableBorderPainter',
  addStorage() {
    return {
      active: false,
      pen: { style: 'single', szEighths: 4, color: '000000' },
      onChange: null,
    }
  },
  addProseMirrorPlugins() {
    const storage = this.storage
    let painting = false
    let last = ''
    // the drag's first transaction, which the rest of the drag joins
    let stroke: Transaction | null = null
    const paintAt = (view: EditorView, event: MouseEvent) => {
      const hit = cellAt(view, event.target as Element | null)
      if (!hit) return false
      const box = hit.dom.getBoundingClientRect()
      const side = nearestSide(box, event.clientX, event.clientY)
      const key = `${hit.pos}:${side}`
      if (key !== last) {
        last = key
        const tr = paintEdge(view, hit.pos, side, storage.pen, stroke)
        // only an edge the editor took starts the stroke the rest joins
        stroke ??= tr
      }
      return true
    }
    return [
      new Plugin({
        key: loadKey,
        state: {
          init: () => ({}),
          apply: (tr, token) =>
            tr.getMeta(PERM_REGIONS_LOAD) && !tr.getMeta(HEADING_COLLAPSE_KEEP) ? {} : token,
        },
        // the painter works on the table the selection is in: it goes off when
        // the selection leaves it (a click in body text) or another document
        // is loaded, so a later click in a table places the caret
        view: () => ({
          update(view, prevState) {
            if (!storage.active) return
            const loaded = loadKey.getState(view.state) !== loadKey.getState(prevState)
            if (!loaded && isInTable(view.state)) return
            painting = false
            storage.active = false
            storage.onChange?.(false)
            // the pointer was drawn for the loaded document while the painter
            // was still on: redraw it, after this update (a dispatch from
            // inside the view's own update would re-enter it)
            if (loaded)
              queueMicrotask(() => {
                if (!view.isDestroyed) view.dispatch(view.state.tr)
              })
          },
        }),
        props: {
          attributes: (state): Record<string, string> =>
            storage.active && isInTable(state) ? { class: 'table-border-painting' } : {},
          handleKeyDown(view, event) {
            if (!storage.active || event.key !== 'Escape') return false
            switchBorderPainter(storage, view, false)
            return true
          },
          handleDOMEvents: {
            mousedown(view, event) {
              if (!storage.active || event.button !== 0 || !view.editable) return false
              last = ''
              stroke = null
              if (!paintAt(view, event)) return false
              painting = true
              event.preventDefault()
              const up = () => {
                painting = false
                window.removeEventListener('mouseup', up)
              }
              window.addEventListener('mouseup', up)
              return true
            },
            mousemove(view, event) {
              if (!storage.active || !painting) return false
              paintAt(view, event)
              return true
            },
          },
        },
      }),
    ]
  },
})
