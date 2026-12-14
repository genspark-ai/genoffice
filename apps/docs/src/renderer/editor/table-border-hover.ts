import { Plugin, PluginKey } from '@tiptap/pm/state'
import { columnResizing, columnResizingPluginKey, TableMap } from '@tiptap/pm/tables'
import { Decoration, DecorationSet, type EditorView } from '@tiptap/pm/view'

const EDGE = 4
type PointerLocation = Pick<MouseEvent, 'target' | 'clientX' | 'clientY'>
type Mark = { kind: 'row' | 'start'; pos: number }
const hoverKey = new PluginKey<Mark | null>('docTableBorderHover')

/** A repeat-header clone or static nested cell resolves to its enclosing model node. */
export function tableNodePos(view: EditorView, el: Element, role: string): number | null {
  const $pos = view.state.doc.resolve(view.posAtDOM(el, 0))
  for (let d = $pos.depth; d > 0; d--) {
    if ($pos.node(d).type.spec.tableRole !== role) continue
    const pos = $pos.before(d)
    return view.nodeDOM(pos) === el ? pos : null
  }
  return null
}

function cellAt(view: EditorView, event: PointerLocation): HTMLTableCellElement | null {
  const el = event.target
  if (
    !(el instanceof Element) ||
    !view.dom.contains(el) ||
    el.closest('.page-gap,[contenteditable="false"]')
  )
    return null
  const own = el.closest('td,th')
  if (own instanceof HTMLTableCellElement) return own
  if (el !== view.dom && !el.matches('table.doc-table,tbody,tr')) return null
  // A collapsed outer border can hit the table or editor on its outside half.
  for (const [dx, dy] of [
    [EDGE, 0],
    [-EDGE, 0],
    [0, -EDGE],
  ]) {
    const cell = view.dom.ownerDocument
      .elementFromPoint?.(event.clientX + dx, event.clientY + dy)
      ?.closest('td,th')
    if (
      cell instanceof HTMLTableCellElement &&
      view.dom.contains(cell) &&
      !cell.closest('.page-gap,[contenteditable="false"]')
    )
      return cell
  }
  return null
}

/** A rowspan's DOM parent is its first row, even on its last row or a page between them. */
function coveredRowAt(cell: HTMLTableCellElement, y: number): HTMLTableRowElement | null {
  let row = cell.parentElement
  let remaining = cell.rowSpan - 1
  while (row && remaining > 0 && y >= row.getBoundingClientRect().bottom) {
    row = row.nextElementSibling as HTMLElement | null
    if (!row?.matches('.page-gap,.page-repeat-header')) remaining--
  }
  return row instanceof HTMLTableRowElement ? row : null
}

/** Gap paper ignores pointer events, so the event target can still be the cell underneath. */
function insidePaperBand(cell: HTMLTableCellElement, y: number): boolean {
  const row = coveredRowAt(cell, y)
  if (row?.matches('.page-gap,.page-repeat-header')) return true
  const bands = row?.classList.contains('page-split-row')
    ? row.querySelectorAll('.page-gap-split-row')
    : cell.querySelectorAll('.page-gap-cell-spacer')
  for (const band of bands) {
    const rect = band.getBoundingClientRect()
    if (y >= rect.top && y < rect.bottom) return true
  }
  return false
}

export function rowBorderAt(view: EditorView, event: PointerLocation, cell = cellAt(view, event)) {
  const row = cell?.parentElement
  if (!cell || !(row instanceof HTMLTableRowElement)) return null
  const b = cell.rowSpan > 1 ? cell.getBoundingClientRect() : row.getBoundingClientRect()
  if (!(b.width > 0 && b.height > 0)) return null
  let hit =
    Math.abs(b.bottom - event.clientY) <= EDGE
      ? row
      : Math.abs(b.top - event.clientY) <= EDGE
        ? row.previousElementSibling
        : null
  if (hit === row && cell.rowSpan > 1) {
    hit = coveredRowAt(cell, b.bottom)
  }
  if (
    !(hit instanceof HTMLTableRowElement) ||
    hit.closest('.page-gap') ||
    insidePaperBand(cell, event.clientY) ||
    Math.abs(hit.getBoundingClientRect().bottom - event.clientY) > EDGE
  )
    return null
  const pos = tableNodePos(view, hit, 'row')
  return pos === null ? null : { tr: hit, pos }
}

function borderAt(view: EditorView, event: PointerLocation) {
  const cell = cellAt(view, event)
  if (!cell) return null
  const b = cell.getBoundingClientRect()
  const atLeft = Math.abs(event.clientX - b.left) <= EDGE
  const atRight = Math.abs(event.clientX - b.right) <= EDGE
  if (b.width > 0 && (atLeft || atRight) && event.clientY >= b.top && event.clientY <= b.bottom) {
    if (insidePaperBand(cell, event.clientY)) return null
    const pos = tableNodePos(view, cell, cell.tagName === 'TH' ? 'header_cell' : 'cell')
    if (pos !== null) {
      const $cell = view.state.doc.resolve(pos)
      const start = $cell.start(-1)
      const model = $cell.node(-1)
      if (model.attrs.bidiVisual ? atLeft : atRight) return { kind: 'column' as const, pos }
      const map = TableMap.get(model)
      const index = map.map.indexOf(pos - start)
      if (index % map.width !== 0)
        return { kind: 'column' as const, pos: start + map.map[index - 1] }
      return { kind: 'start' as const, pos: start - 1, cellPos: pos }
    }
  }
  const row = rowBorderAt(view, event, cell)
  return row && { kind: 'row' as const, pos: row.pos }
}

export function leadingCellAt(view: EditorView, event: MouseEvent): number | undefined {
  const hit = borderAt(view, event)
  return hit?.kind === 'start' ? hit.cellPos : undefined
}

export function clearBorderHover(view: EditorView): void {
  if (view.isDestroyed) return
  const native = columnResizingPluginKey.getState(view.state)
  if (hoverKey.getState(view.state) || (native && (native.activeHandle >= 0 || native.dragging))) {
    view.dispatch(
      view.state.tr.setMeta(hoverKey, null).setMeta(columnResizingPluginKey, { setHandle: -1 }),
    )
  }
}

function track(view: EditorView, event: MouseEvent): boolean {
  if (!view.editable || columnResizingPluginKey.getState(view.state)?.dragging) return false
  const hit = borderAt(view, event)
  const mark = hit && hit.kind !== 'column' ? hit : null
  const handle = hit?.kind === 'column' ? hit.pos : -1
  const current = hoverKey.getState(view.state)
  if (
    current?.pos !== mark?.pos ||
    current?.kind !== mark?.kind ||
    columnResizingPluginKey.getState(view.state)?.activeHandle !== handle
  ) {
    view.dispatch(
      view.state.tr.setMeta(hoverKey, mark).setMeta(columnResizingPluginKey, { setHandle: handle }),
    )
  }
  return true
}

/** Keep the native handle state and cursor. tableBorderHover paints the cell edges. */
export function tableColumnResize(): Plugin {
  const { spec } = columnResizing({ View: null, cellMinWidth: 40, lastColumnResizable: true })
  return new Plugin({ ...spec, props: { ...spec.props, decorations: undefined } })
}

export function tableBorderHover(): Plugin {
  return new Plugin<Mark | null>({
    key: hoverKey,
    state: {
      init: () => null,
      apply(tr, prev) {
        const mark = tr.getMeta(hoverKey) as Mark | null | undefined
        return mark !== undefined ? mark : tr.docChanged ? null : prev
      },
    },
    props: {
      attributes(state) {
        const mark = hoverKey.getState(state)
        return {
          class:
            mark?.kind === 'row' ? 'row-resize-cursor' : mark ? 'table-start-resize-cursor' : '',
        }
      },
      decorations(state) {
        const mark = hoverKey.getState(state)
        const handle = columnResizingPluginKey.getState(state)?.activeHandle ?? -1
        if (handle >= 0) {
          const $cell = state.doc.resolve(handle)
          const table = $cell.node(-1)
          const start = $cell.start(-1)
          const map = TableMap.get(table)
          const column = map.findCell(handle - start).right - 1
          const edges: Decoration[] = []
          for (let row = 0; row < map.height; row++) {
            const index = row * map.width + column
            const cell = map.map[index]
            if (column + 1 < map.width && cell === map.map[index + 1]) continue
            if (row > 0 && cell === map.map[index - map.width]) continue
            const pos = start + cell
            edges.push(
              Decoration.node(pos, pos + table.nodeAt(cell)!.nodeSize, {
                class: 'table-border-column-cell',
              }),
            )
          }
          return DecorationSet.create(state.doc, edges)
        }
        const node = mark && state.doc.nodeAt(mark.pos)
        if (!mark || !node) return DecorationSet.empty
        const edges: Decoration[] = []
        if (mark.kind === 'start') {
          const map = TableMap.get(node)
          let previous = -1
          for (let row = 0; row < map.height; row++) {
            const cell = map.map[row * map.width]
            if (cell === previous) continue
            previous = cell
            const pos = mark.pos + 1 + cell
            edges.push(
              Decoration.node(pos, pos + node.nodeAt(cell)!.nodeSize, {
                class: 'table-border-start-cell',
              }),
            )
          }
        }
        return DecorationSet.create(state.doc, [
          ...edges,
          Decoration.node(mark.pos, mark.pos + node.nodeSize, {
            class: 'table-border-' + mark.kind,
          }),
        ])
      },
      handleDOMEvents: {
        mousemove: (view, event) => (event.buttons ? false : track(view, event)),
        mousedown: (view, event) => {
          // Layout can change under a stationary pointer before the press.
          if (event.button === 0) track(view, event)
          return false
        },
      },
    },
    view(view) {
      const doc = view.dom.ownerDocument
      const win = doc.defaultView!
      let pointer: Pick<MouseEvent, 'clientX' | 'clientY'> | null = null
      let frame = 0
      const remember = (event: MouseEvent) => {
        pointer = { clientX: event.clientX, clientY: event.clientY }
      }
      const checkAfterLayout = () => {
        frame = 0
        if (!pointer || columnResizingPluginKey.getState(view.state)?.dragging) return
        const { clientX, clientY } = pointer
        const target = doc.elementFromPoint?.(clientX, clientY)
        const hit = target && borderAt(view, { target, clientX, clientY })
        const current = hoverKey.getState(view.state)
        const handle = columnResizingPluginKey.getState(view.state)?.activeHandle
        const same =
          hit?.kind === 'column'
            ? hit.pos === handle
            : hit && current?.kind === hit.kind && current.pos === hit.pos
        if (!same) clearBorderHover(view)
      }
      const clear = () => {
        pointer = null
        if (!columnResizingPluginKey.getState(view.state)?.dragging) clearBorderHover(view)
      }
      const scheduleCheck = () => {
        if (
          pointer &&
          !frame &&
          (hoverKey.getState(view.state) ||
            (columnResizingPluginKey.getState(view.state)?.activeHandle ?? -1) >= 0)
        ) {
          frame = win.requestAnimationFrame(checkAfterLayout)
        }
      }
      const scroll = (event: Event) => {
        const source = event.target
        // Margin comments have independent scrollers. Only editor content and
        // its scrolling ancestors can move the border under the pointer.
        if (source instanceof Node && (source.contains(view.dom) || view.dom.contains(source))) {
          scheduleCheck()
        }
      }
      const leave = (e: MouseEvent) => {
        const into = e.relatedTarget
        if (
          !(into instanceof Element) ||
          !view.dom.contains(into) ||
          into.closest('.page-gap,[contenteditable="false"]')
        )
          clear()
      }
      const outside = (e: MouseEvent) => {
        if (
          !(e.target instanceof Element) ||
          !view.dom.contains(e.target) ||
          e.target.closest('.page-gap,[contenteditable="false"]')
        )
          clear()
      }
      view.dom.addEventListener('mousemove', remember, true)
      view.dom.addEventListener('mouseout', leave)
      doc.addEventListener('mousemove', outside, true)
      win.addEventListener('blur', clear)
      doc.addEventListener('scroll', scroll, true)
      return {
        update() {
          if (!view.editable) clear()
          else scheduleCheck()
        },
        destroy() {
          if (frame) win.cancelAnimationFrame(frame)
          view.dom.removeEventListener('mousemove', remember, true)
          view.dom.removeEventListener('mouseout', leave)
          doc.removeEventListener('mousemove', outside, true)
          win.removeEventListener('blur', clear)
          doc.removeEventListener('scroll', scroll, true)
        },
      }
    },
  })
}
