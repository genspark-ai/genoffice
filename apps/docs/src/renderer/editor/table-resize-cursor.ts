import type { Node as ProseMirrorNode } from '@tiptap/pm/model'
import { Plugin, PluginKey, type EditorState } from '@tiptap/pm/state'
import { TableMap, columnResizing, columnResizingPluginKey } from '@tiptap/pm/tables'
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view'

/** the cell under the pointer while a row border is armed, or null */
export const tableResizeCursorKey = new PluginKey<number | null>('docTableResizeCursor')

const COL_ZONE = 'col-resize-zone'
const ROW_ZONE = 'row-resize-zone'
const COVER = 'table-resize-cover'

interface ResizeState {
  activeHandle: number
  dragging: unknown
}

const resizeStateOf = (state: EditorState) =>
  columnResizingPluginKey.getState(state) as ResizeState | undefined

/** the cell left of the armed column border and the cells across it, one per row the cell spans */
export function cellsAtColumnBorder(doc: ProseMirrorNode, cellPos: number): number[] {
  const $cell = doc.resolve(cellPos)
  const table = $cell.node(-1)
  if (table?.type.spec.tableRole !== 'table') return []
  const start = $cell.start(-1)
  const map = TableMap.get(table)
  const rect = map.findCell(cellPos - start)
  const cells = [cellPos]
  if (rect.right >= map.width) return cells
  for (let row = rect.top; row < rect.bottom; row++) {
    const across = start + map.map[row * map.width + rect.right]
    if (!cells.includes(across)) cells.push(across)
  }
  return cells
}

/**
 * The pointer as the library should see it in a right-to-left table. It takes
 * a cell's left edge for the border shared with the previous column; there
 * that border is the cell's right edge, so the pointer is mirrored across the
 * cell and the border under it is the one that arms.
 */
export function pointerForColumnBorder(event: MouseEvent): MouseEvent {
  const cell = event.target instanceof Element ? event.target.closest('td,th') : null
  const table = cell?.closest('table')
  if (!cell || !table || getComputedStyle(table).direction !== 'rtl') return event
  const { left, right } = cell.getBoundingClientRect()
  return {
    target: event.target,
    clientX: left + right - event.clientX,
    clientY: event.clientY,
  } as MouseEvent
}

/** column resizing without the class it puts on the page while a handle is
 *  live: nothing reads it, and the change is checked against every block */
export function columnResizingQuiet(options: Parameters<typeof columnResizing>[0]): Plugin {
  const plugin = columnResizing(options)
  delete (plugin.props as { attributes?: unknown }).attributes
  const events = plugin.props.handleDOMEvents as
    { mousemove?: (view: EditorView, event: MouseEvent) => boolean | void } | undefined
  const move = events?.mousemove
  if (events && move) events.mousemove = (view, event) => move(view, pointerForColumnBorder(event))
  return plugin
}

/** the cell that holds `el`, as a document position */
export function cellPosAt(view: EditorView, el: Element): number | null {
  const cell = el.closest('td,th')
  if (!cell || !view.dom.contains(cell)) return null
  try {
    const $pos = view.state.doc.resolve(view.posAtDOM(cell, 0))
    for (let depth = $pos.depth; depth > 0; depth--) {
      const role = $pos.node(depth).type.spec.tableRole
      if (role === 'cell' || role === 'header_cell') return $pos.before(depth)
    }
  } catch {
    // the cell left the document under the pointer
  }
  return null
}

/** arm (or with null, disarm) the row-resize cursor on one cell */
export function setRowResizeCell(view: EditorView, cellPos: number | null): void {
  if (tableResizeCursorKey.getState(view.state) === cellPos) return
  view.dispatch(view.state.tr.setMeta(tableResizeCursorKey, cellPos).setMeta('addToHistory', false))
}

/** a copy of table rows or cells the paginator repeats: the live handle and cursor are not part of it */
export function stripResizeChrome(copy: HTMLElement): void {
  copy.querySelectorAll('.column-resize-handle').forEach((handle) => handle.remove())
  for (const cell of [copy, ...Array.from(copy.querySelectorAll(`.${COL_ZONE}, .${ROW_ZONE}`))])
    cell.classList.remove(COL_ZONE, ROW_ZONE)
}

/** covers the window with the drag's cursor; returns its removal */
export function coverWithResizeCursor(doc: Document, row: boolean): () => void {
  const cover = doc.createElement('div')
  cover.className = row ? `${COVER} ${COVER}-row` : COVER
  doc.body.appendChild(cover)
  return () => cover.remove()
}

/**
 * The col-resize and row-resize cursors, on the cells at the armed border
 * only. As a class on the page (what prosemirror-tables sets) the cursor is
 * inherited by every element of the document, and arming a border restyled
 * all of them: 0.2 s per border crossed on a 20-page table.
 */
export function tableResizeCursor(): Plugin {
  let shown: { doc: ProseMirrorNode; handle: number; rowCell: number | null } | null = null
  let decorations = DecorationSet.empty
  return new Plugin<number | null>({
    key: tableResizeCursorKey,
    state: {
      init: () => null,
      apply(tr, prev) {
        const meta = tr.getMeta(tableResizeCursorKey) as number | null | undefined
        if (meta !== undefined) return meta
        if (prev === null || !tr.docChanged) return prev
        const mapped = tr.mapping.mapResult(prev)
        return mapped.deleted ? null : mapped.pos
      },
    },
    view(view) {
      let uncover: (() => void) | null = null
      const sync = (state: EditorState) => {
        const dragging = !!resizeStateOf(state)?.dragging
        if (dragging === !!uncover) return
        if (uncover) uncover()
        uncover = dragging ? coverWithResizeCursor(view.dom.ownerDocument, false) : null
      }
      return {
        update: (v) => sync(v.state),
        destroy: () => uncover?.(),
      }
    },
    props: {
      decorations(state) {
        const handle = resizeStateOf(state)?.activeHandle ?? -1
        const rowCell = tableResizeCursorKey.getState(state) ?? null
        if (shown?.doc === state.doc && shown.handle === handle && shown.rowCell === rowCell)
          return decorations
        shown = { doc: state.doc, handle, rowCell }
        const zone = (pos: number, cls: string): Decoration[] => {
          const cell = pos >= 0 && pos < state.doc.content.size ? state.doc.nodeAt(pos) : null
          const role = cell?.type.spec.tableRole
          if (!cell || (role !== 'cell' && role !== 'header_cell')) return []
          return [Decoration.node(pos, pos + cell.nodeSize, { class: cls })]
        }
        const found: Decoration[] = []
        if (handle >= 0)
          for (const pos of cellsAtColumnBorder(state.doc, handle))
            found.push(...zone(pos, COL_ZONE))
        else if (rowCell !== null) found.push(...zone(rowCell, ROW_ZONE))
        decorations =
          found.length > 0 ? DecorationSet.create(state.doc, found) : DecorationSet.empty
        return decorations
      },
    },
  })
}
