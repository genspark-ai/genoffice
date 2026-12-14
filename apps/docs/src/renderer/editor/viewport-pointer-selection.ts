import type { ResolvedPos } from '@tiptap/pm/model'
import { TextSelection, type EditorState } from '@tiptap/pm/state'
import {
  CellSelection,
  cellAround,
  columnResizingPluginKey,
  inSameTable,
  tableEditingKey,
} from '@tiptap/pm/tables'
import type { AuthoredDocument } from './authored-document'
import { sourceCompositionKey } from './source-composition'
import { leadingCellAt, rowBorderAt } from './table-border-hover'
import type { ViewportSurface } from './viewport-surface'

/** A native drag is confined to its contenteditable. Resolve both endpoints
 * in the owner's document so a table split across pages remains one table. */
export function installViewportPointerSelection(
  canvas: HTMLElement,
  owner: Pick<AuthoredDocument, 'read' | 'dispatch'>,
  surfaceAt: (element: Element) => ViewportSurface | undefined,
  lifetime: AbortSignal,
): void {
  const doc = canvas.ownerDocument
  const events = { capture: true, signal: lifetime }
  let drag:
    | {
        start: ViewportSurface
        document: EditorState['doc']
        anchor: number
        anchorCell: ResolvedPos | null
        selectingCells: boolean
        crossed: boolean
      }
    | undefined
  const cancel = () => {
    const selectingCells = drag?.selectingCells
    drag = undefined
    if (selectingCells) {
      const { state } = owner.read()
      if (tableEditingKey.getState(state) != null)
        owner.dispatch(state.tr.setMeta(tableEditingKey, -1))
    }
  }
  const hit = (surface: ViewportSurface, event: MouseEvent) =>
    surface.hitTest({ left: event.clientX, top: event.clientY })
  // Use the enclosing node first, just as prosemirror-tables does for hits
  // on padding and the boundary between two adjacent cells.
  const cellAt = (document: EditorState['doc'], point: { inside: number; pos: number }) =>
    (point.inside >= 0 && cellAround(document.resolve(point.inside))) ||
    cellAround(document.resolve(point.pos))
  function selectCells(state: EditorState, head: ResolvedPos) {
    if (!drag?.anchorCell) return
    const anchor = drag.anchorCell
    const starting = !drag.selectingCells
    drag.selectingCells = true
    const selected = state.selection
    if (
      !starting &&
      selected instanceof CellSelection &&
      selected.$anchorCell.pos === anchor.pos &&
      selected.$headCell.pos === head.pos
    )
      return
    const tr = state.tr.setSelection(new CellSelection(anchor, head)).setMeta('pointer', true)
    if (starting) tr.setMeta(tableEditingKey, anchor.pos)
    owner.dispatch(tr)
  }
  canvas.addEventListener(
    'mousedown',
    (event) => {
      cancel()
      if (
        event.button !== 0 ||
        event.detail > 1 ||
        event.altKey ||
        event.metaKey ||
        event.ctrlKey ||
        !(event.target instanceof Element) ||
        event.target.closest('input,textarea,select,button,img,[draggable="true"]')
      )
        return
      const start = surfaceAt(event.target)
      const view = start?.view
      const { state } = owner.read()
      if (
        !start ||
        !view?.editable ||
        view.composing ||
        sourceCompositionKey.getState(state) ||
        event.target.closest('[contenteditable]') !== view.dom
      )
        return
      // A physical border drag belongs to the grid controller, never to the
      // cross-page content-selection controller.
      const resize = columnResizingPluginKey.getState(view.state)
      if (
        !event.shiftKey &&
        ((resize?.activeHandle ?? -1) >= 0 ||
          leadingCellAt(view, event) !== undefined ||
          rowBorderAt(view, event))
      )
        return
      const point = hit(start, event)
      if (
        !point ||
        (!event.shiftKey &&
          !(state.selection instanceof CellSelection) &&
          state.selection.from <= point.pos &&
          point.pos < state.selection.to)
      )
        return
      const cell = event.target.closest('td,th') ? cellAt(state.doc, point) : null
      const anchorCell =
        event.shiftKey && cell
          ? state.selection instanceof CellSelection
            ? state.selection.$anchorCell
            : cellAround(state.selection.$anchor)
          : cell
      drag = {
        start,
        document: state.doc,
        anchor: event.shiftKey ? state.selection.anchor : point.pos,
        anchorCell,
        selectingCells: false,
        crossed: false,
      }
      if (
        event.shiftKey &&
        anchorCell &&
        cell &&
        inSameTable(anchorCell, cell) &&
        (cell.pos !== anchorCell.pos || state.selection instanceof CellSelection)
      ) {
        event.preventDefault()
        selectCells(state, cell)
        view.focus()
      }
    },
    events,
  )
  const extend = (event: MouseEvent) => {
    if (!drag) return
    const { state } = owner.read()
    if (state.doc !== drag.document || sourceCompositionKey.getState(state)) return cancel()
    const el = doc.elementFromPoint(event.clientX, event.clientY)
    if (!el) return
    const surface = surfaceAt(el)
    if (
      !surface?.view?.editable ||
      surface.view.composing ||
      el.closest('[contenteditable]') !== surface.view.dom
    )
      return
    if (!drag.anchorCell && !drag.crossed && surface === drag.start) return
    const point = hit(surface, event)
    if (!point) return
    if (drag.anchorCell) {
      const cell = el.closest('td,th') ? cellAt(state.doc, point) : null
      if (cell?.pos !== drag.anchorCell.pos || drag.selectingCells) {
        event.preventDefault()
        if (cell && inSameTable(drag.anchorCell, cell)) selectCells(state, cell)
        else if (!drag.selectingCells) selectCells(state, drag.anchorCell)
        if (!surface.view.hasFocus()) surface.view.focus()
        return
      }
    }
    if (!drag.crossed && surface === drag.start) return
    drag.crossed = true
    event.preventDefault()
    const selection = TextSelection.between(
      state.doc.resolve(drag.anchor),
      state.doc.resolve(point.pos),
    )
    if (!selection.eq(state.selection))
      owner.dispatch(state.tr.setSelection(selection).setMeta('pointer', true))
    if (!surface.view.hasFocus()) surface.view.focus()
  }
  doc.addEventListener(
    'mousemove',
    (event) => {
      if (event.buttons === 1) extend(event)
      else cancel()
    },
    events,
  )
  doc.addEventListener(
    'mouseup',
    (event) => {
      if (event.button !== 0) return
      extend(event)
      cancel()
    },
    events,
  )
  doc.addEventListener('dragstart', cancel, events)
  doc.addEventListener('pointercancel', cancel, events)
  lifetime.addEventListener('abort', cancel, { once: true })
  doc.defaultView?.addEventListener('blur', cancel, { signal: lifetime })
}
