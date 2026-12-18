import { displayedCanvasScale } from '../canvas-scale'
import { Extension } from '@tiptap/core'
import {
  NodeSelection,
  Plugin,
  PluginKey,
  type EditorState,
  type Transaction,
} from '@tiptap/pm/state'
import type { EditorView } from '@tiptap/pm/view'
import { tableNodePos } from './table-border-hover'
import { TableMap } from '@tiptap/pm/tables'
import { t } from '../i18n/locale'
import { scaleTableGrid } from './table-column-drag'
import { createDragGuide } from './drag-guide'
import { captureDragScroll, trackMouseGesture } from './mouse-gesture'
import { COMMIT_GEOMETRY, dragPaperAt } from './geometry-edit'
import { setTableGridAtCell, tableGridAtCell } from './table-sizing'
import { rowChromePx, rowDragGeometry } from './table-row-drag'
import type { ViewportTableCorner } from './viewport-layout'

/**
 * Word-style table move handle: a small ⣿-cross button floating at the top-left
 * corner of the hovered table. Clicking it selects the whole table (NodeSelection);
 * dragging it hands the table to ProseMirror's native drag machinery, so dropping
 * repositions the table in the document. A second handle at the bottom-right
 * corner scales the column grid and the row heights, like Word's table resize handle.
 */
export const TableHandle = Extension.create({
  name: 'tableHandle',

  addProseMirrorPlugins() {
    return [tableHandlePlugin()]
  },
})

/** absolute pos of the docTable ancestor under the given viewport coords (null = not in a table) */
function tablePosAt(view: EditorView, coords: { left: number; top: number }): number | null {
  const found = view.posAtCoords(coords)
  if (!found) return null
  const $pos = view.state.doc.resolve(found.inside >= 0 ? found.inside : found.pos)
  for (let depth = 1; depth <= $pos.depth; depth++) {
    if ($pos.node(depth).type.name === 'docTable') return $pos.before(depth)
  }
  if (found.inside >= 0 && view.state.doc.nodeAt(found.inside)?.type.name === 'docTable') {
    return found.inside
  }
  return null
}

/** DOM hit-testing remains reliable for CSS-floated tables where posAtCoords may resolve to wrapped text. */
function tablePosFromTarget(view: EditorView, target: EventTarget | null): number | null {
  const element = target instanceof Element ? target : null
  const table = element?.closest('table.doc-table')
  if (!(table instanceof HTMLElement) || !view.dom.contains(table)) return null
  return tableNodePos(view, table, 'table')
}

const MOVE_SVG =
  '<svg width="12" height="12" viewBox="0 0 16 16" fill="none" stroke="currentColor" ' +
  'stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
  '<path d="M8 1v14M1 8h14M8 1 6 3M8 1l2 2M8 15l-2-2M8 15l2-2M1 8l2-2M1 8l2 2M15 8l-2-2M15 8l-2 2"/>' +
  '</svg>'

const RESIZE_SVG =
  '<svg width="10" height="10" viewBox="0 0 16 16" fill="none" stroke="currentColor" ' +
  'stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">' +
  '<path d="M2 14 14 2M14 7v7H7"/></svg>'

function sectionContentWidth(view: EditorView, table: HTMLTableElement, fallback: number): number {
  const style = getComputedStyle(table)
  return (
    Number.parseFloat(style.getPropertyValue('--doc-content-w')) ||
    Number.parseFloat(style.getPropertyValue('--section-content-w')) ||
    Number.parseFloat(getComputedStyle(view.dom).getPropertyValue('--section-content-w')) ||
    fallback
  )
}

const MIN_ROW_PX = 4

interface RowStart {
  pos: number
  cssHeight: number
  tr: HTMLTableRowElement
  scale: number
}

/** the table's model rows with their painted <tr> (paginated clones are not rows) */
function rowStarts(view: EditorView, tablePos: number): RowStart[] {
  const table = view.state.doc.nodeAt(tablePos)
  if (!table) return []
  const rows: RowStart[] = []
  table.forEach((row, offset) => {
    if (row.type.name !== 'docTableRow') return
    const pos = tablePos + 1 + offset
    const tr = view.nodeDOM(pos)
    if (!(tr instanceof HTMLTableRowElement)) return
    const { height, scale } = rowDragGeometry(tr)
    if (height > 0) rows.push({ pos, cssHeight: height, tr, scale })
  })
  return rows
}

/** every row keeps its share of the table height; the shortest row stops at the minimum */
export function scaleRowHeights(start: readonly number[], delta: number): number[] {
  const total = start.reduce((sum, height) => sum + height, 0)
  if (!(total > 0) || !Number.isFinite(delta)) return start.slice()
  const minFactor = Math.max(...start.map((height) => Math.min(MIN_ROW_PX, height) / height))
  const factor = Math.max(minFactor, (total + delta) / total)
  return start.map((height) => height * factor)
}

export interface TableMoveStart {
  pointer: { x: number; y: number }
  table: DOMRect
  firstRowHeight: number
  rowCount: number
  showPreview(left: number, top: number): void
  hidePreview(): void
  holdPreview(): () => void
}

interface TableHandlePresentation {
  container: HTMLElement
  visibleCorners(
    table: DOMRect,
    position: number,
  ): { move: boolean; resize: boolean; moveTop?: number }
  startMove(position: number, start: TableMoveStart): (() => void) | undefined
  resizeSource?(position: number):
    | (ViewportTableCorner & {
        position: number
        read(): EditorState
        dispatch(transaction: Transaction): void
      })
    | undefined
}

function measuredChrome(table: HTMLTableElement, rows: ViewportTableCorner['rows'], scale: number) {
  const cell = table.rows[0]?.cells[0]
  if (!cell) return new Map<string, number>()
  const probes = new Map<string, HTMLElement>()
  for (const { chrome } of rows) {
    if (!chrome || probes.has(chrome)) continue
    const probe = table.ownerDocument.createElement('div')
    probe.style.cssText = 'position:absolute;visibility:hidden'
    probe.style.height = chrome
    probes.set(chrome, probe)
  }
  cell.append(...probes.values())
  try {
    return new Map<string, number>(
      Array.from(probes, ([css, probe]) => [css, probe.getBoundingClientRect().height / scale]),
    )
  } finally {
    for (const probe of probes.values()) probe.remove()
  }
}

export function tableHandlePlugin(presentation?: TableHandlePresentation): Plugin {
  return new Plugin({
    key: new PluginKey('tableHandle'),
    view(view) {
      const handle = document.createElement('button')
      handle.type = 'button'
      handle.className = 'doc-table-handle'
      handle.style.display = 'none'
      handle.draggable = true
      handle.innerHTML = MOVE_SVG
      handle.title = t('ribbonTableHandleTip')
      handle.setAttribute('aria-label', t('ribbonTableHandleTip'))
      handle.setAttribute('contenteditable', 'false')

      const resizer = document.createElement('button')
      resizer.type = 'button'
      resizer.className = 'doc-table-resize'
      resizer.style.display = 'none'
      resizer.innerHTML = RESIZE_SVG
      resizer.title = t('ribbonTableResizeTip')
      resizer.setAttribute('aria-label', t('ribbonTableResizeTip'))
      resizer.setAttribute('contenteditable', 'false')

      // tiptap mounts the view into a temporary element and React later moves its
      // children (these buttons included) under the real one, so the host is
      // re-resolved on every placement instead of captured once
      const host = (): HTMLElement | null => {
        const parent = presentation?.container ?? view.dom.parentElement
        if (!parent) return null
        parent.style.position ||= 'relative'
        if (handle.parentElement !== parent) parent.append(handle, resizer)
        return parent
      }
      host()

      let tablePos: number | null = null
      let pointer: { x: number; y: number } | undefined
      let suppressClick = false
      let stopDrag: (() => void) | null = null

      const hideHandle = () => {
        handle.style.display = 'none'
        resizer.style.display = 'none'
        tablePos = null
      }

      const placeHandle = (pos: number) => {
        const container = host()
        if (!container) return
        const dom = view.nodeDOM(pos)
        if (!(dom instanceof HTMLElement)) return hideHandle()
        const tableRect = dom.getBoundingClientRect()
        const containerRect = container.getBoundingClientRect()
        // DOMRect values are viewport pixels, absolute offsets inside the zoomed
        // page are layout pixels — divide the deltas so the handle scales once
        // with the page instead of twice
        const scale = displayedCanvasScale(container.closest<HTMLElement>('.doc-zoom'))
        tablePos = pos
        const top = (tableRect.top - containerRect.top) / scale + container.scrollTop
        const corners = presentation?.visibleCorners(tableRect, pos)
        handle.style.display = corners?.move === false ? 'none' : 'flex'
        const moveTop = corners?.moveTop ?? tableRect.top
        handle.style.top = `${(moveTop - containerRect.top) / scale + container.scrollTop - 18}px`
        handle.style.left = `${(tableRect.left - containerRect.left) / scale - 18}px`
        resizer.style.display = corners?.resize === false ? 'none' : 'flex'
        resizer.style.top = `${top + tableRect.height / scale + 2}px`
        resizer.style.left = `${(tableRect.right - containerRect.left) / scale + 2}px`
      }

      const onMouseMove = (event: MouseEvent) => {
        pointer = { x: event.clientX, y: event.clientY }
        if (!view.editable) return
        const pos =
          tablePosFromTarget(view, event.target) ??
          (presentation ? null : tablePosAt(view, { left: event.clientX, top: event.clientY }))
        if (pos === null) {
          // moving toward the handle itself must not hide it (it sits outside the table box)
          if (tablePos !== null) scheduleHide()
          return
        }
        cancelHide()
        if (pos !== tablePos) placeHandle(pos)
      }

      /** tablePos was captured on a past mousemove — validate against the current doc */
      const selectTable = (): NodeSelection | null => {
        if (tablePos === null || tablePos >= view.state.doc.content.size) return null
        if (view.state.doc.nodeAt(tablePos)?.type.name !== 'docTable') return null
        try {
          return NodeSelection.create(view.state.doc, tablePos)
        } catch {
          return null
        }
      }

      const onClick = () => {
        if (suppressClick) {
          suppressClick = false
          return
        }
        const selection = selectTable()
        if (!selection) return
        view.dispatch(view.state.tr.setSelection(selection))
        view.focus()
      }

      const onDragStart = (event: DragEvent) => {
        if (!event.dataTransfer) return
        const selection = selectTable()
        if (!selection) return event.preventDefault()
        if (selection.node.attrs.tblFloat === 'left' || selection.node.attrs.tblFloat === 'right') {
          event.preventDefault()
          return
        }
        const dom = view.nodeDOM(selection.from)
        if (!(dom instanceof HTMLElement)) return event.preventDefault()
        stopDrag?.()
        const table = dom instanceof HTMLTableElement ? dom : dom.querySelector('table')
        const rect = (table ?? dom).getBoundingClientRect()
        const guide = createDragGuide(
          dom.ownerDocument,
          'outline',
          rect.left,
          rect.top,
          rect.width,
          rect.height,
        )
        let held = false
        const stopMove = presentation?.startMove(selection.from, {
          pointer: { x: event.clientX, y: event.clientY },
          table: rect,
          firstRowHeight: table?.rows[0]?.getBoundingClientRect().height ?? rect.height,
          rowCount: table?.rows.length ?? selection.node.childCount,
          showPreview: (left, top) => guide.show(left - rect.left, top - rect.top),
          hidePreview: guide.remove,
          holdPreview() {
            held = true
            return guide.remove
          },
        })
        if (presentation && !stopMove) return event.preventDefault()
        view.dispatch(view.state.tr.setSelection(selection))
        if (presentation) view.focus()
        else view.dragging = { slice: selection.content(), move: true }
        event.dataTransfer.effectAllowed = 'move'
        event.dataTransfer.setData('text/plain', ' ')
        // Let ProseMirror own the native block drop, with the same guide used
        // for a floating table. Suppress the browser's separate drag image.
        const blank = dom.ownerDocument.createElement('canvas')
        blank.width = blank.height = 1
        event.dataTransfer.setDragImage(blank, 0, 0)
        const move = (e: DragEvent) =>
          guide.show(e.clientX - event.clientX, e.clientY - event.clientY)
        const cleanup = () => {
          stopMove?.()
          if (!held) guide.remove()
          window.removeEventListener('dragover', move, true)
          window.removeEventListener('dragend', cleanup)
          stopDrag = null
        }
        stopDrag = cleanup
        guide.show()
        if (!presentation) window.addEventListener('dragover', move, true)
        window.addEventListener('dragend', cleanup)
      }

      const onMouseDown = (event: MouseEvent) => {
        if (event.button !== 0 || tablePos === null || !view.editable) return
        const dragPos = tablePos
        const initialDoc = view.state.doc
        const node = initialDoc.nodeAt(dragPos)
        if (!node || (node.attrs.tblFloat !== 'left' && node.attrs.tblFloat !== 'right')) return
        const visual = view.nodeDOM(dragPos)
        if (!(visual instanceof HTMLElement)) return
        stopDrag?.()
        event.preventDefault()
        event.stopPropagation()
        cancelHide()

        const zoom = displayedCanvasScale(visual.closest('.doc-zoom'))
        const rect = visual.getBoundingClientRect()
        const guide = createDragGuide(
          visual.ownerDocument,
          'outline',
          rect.left,
          rect.top,
          rect.width,
          rect.height,
        )
        const startX = event.clientX
        const startY = event.clientY
        const { scrollOffset } = captureDragScroll(visual)
        const style = getComputedStyle(visual)
        const contentWidth =
          Number.parseFloat(style.getPropertyValue('--doc-content-w')) ||
          Number.parseFloat(style.getPropertyValue('--section-content-w')) ||
          visual.parentElement?.clientWidth ||
          0
        const width = Number(node.attrs.widthPx) || rect.width / zoom
        const pageLeft =
          node.attrs.tblFloatHorzAnchor === 'page'
            ? Number.parseFloat(style.getPropertyValue('--doc-margin-left')) || 0
            : 0
        const left =
          node.attrs.tblFloat === 'right'
            ? contentWidth - width - (Number.parseFloat(style.marginRight) || 0)
            : Number.parseFloat(style.marginLeft)
        const initialX =
          rect.width > 0 && Number.isFinite(left)
            ? left + pageLeft
            : (Number(node.attrs.tblFloatXTwips) || 0) / 15
        const vertical = node.attrs.tblFloatVertAnchor
        const paper =
          vertical === 'page' || vertical === 'margin'
            ? dragPaperAt(view.dom, rect.top, zoom)
            : undefined
        const initialY = paper
          ? (rect.top - (vertical === 'margin' ? paper.marginTop : paper.top)) / zoom
          : (Number(node.attrs.tblFloatYTwips) || 0) / 15
        const cleanup = () => {
          guide.remove()
          stopDrag = null
        }
        const onMove = (e: MouseEvent) => {
          if (view.state.doc !== initialDoc || !view.editable) return cancel()
          e.stopPropagation()
          guide.show(e.clientX - startX, e.clientY - startY)
        }
        const onUp = (e: MouseEvent) => {
          cleanup()
          const scroll = scrollOffset()
          const x = (e.clientX - startX + scroll.x) / zoom
          const y = (e.clientY - startY + scroll.y) / zoom
          if (!view.editable || view.state.doc !== initialDoc || Math.hypot(x, y) < 3) return
          suppressClick = true
          window.setTimeout(() => {
            suppressClick = false
          }, 0)
          const tr = view.state.tr
            .setNodeAttribute(dragPos, 'tblFloatSource', node.attrs.tblFloat)
            .setNodeAttribute(dragPos, 'tblFloatSuppressed', false)
            .setNodeAttribute(dragPos, 'tblFloatEdited', true)
          if (Math.abs(x) >= 0.5) {
            tr.setNodeAttribute(dragPos, 'tblFloatXSpec', null)
            tr.setNodeAttribute(dragPos, 'tblFloatXTwips', Math.round((initialX + x) * 15))
          }
          if (Math.abs(y) >= 0.5) {
            tr.setNodeAttribute(dragPos, 'tblFloatYSpec', null)
            tr.setNodeAttribute(dragPos, 'tblFloatYTwips', Math.round((initialY + y) * 15))
          }
          view.dispatch(tr.setMeta(COMMIT_GEOMETRY, true))
        }
        const cancel = trackMouseGesture(window, {
          move: onMove,
          commit: onUp,
          cancel: cleanup,
          capture: true,
        })
        stopDrag = cancel
      }

      // Word's corner handle: the pointer's horizontal travel scales every
      // column by the same factor. Preview the bounding box outside the editor.
      const onResizeDown = (event: MouseEvent) => {
        if (event.button !== 0 || tablePos === null || !view.editable) return
        stopDrag?.()
        const initialDoc = view.state.doc
        const source = presentation?.resizeSource?.(tablePos)
        const state = source?.read() ?? view.state
        const modelPosition = source?.position ?? tablePos
        const node = state.doc.nodeAt(modelPosition)
        if (!node || node.type.name !== 'docTable') return
        const tableStart = modelPosition + 1
        const cellPos = tableStart + TableMap.get(node).map[0]
        const table = view.nodeDOM(tablePos)
        if (!(table instanceof HTMLTableElement)) return
        const maxWidth = sectionContentWidth(view, table, table.parentElement?.clientWidth || 624)
        const grid = tableGridAtCell(state, cellPos, maxWidth)
        if (!grid) return
        event.preventDefault()
        event.stopPropagation()
        cancelHide()

        const start = grid.widths
        const startTotal = start.reduce((sum, width) => sum + width, 0)
        const rect = table.getBoundingClientRect()
        const screenPerModel = rect.width > 0 ? rect.width / startTotal : 1
        const rows = source ? [] : rowStarts(view, tablePos)
        const rowHeights = source
          ? source.rows.map(({ height }) => height)
          : rows.map((row) => row.cssHeight)
        const screenPerCss =
          rect.height > 0 && table.offsetHeight > 0 ? rect.height / table.offsetHeight : 1
        const tableHeight = source ? source.height * screenPerCss : rect.height
        // the handle sits on the visual right edge whatever the text direction
        const startX = event.clientX
        const startY = event.clientY
        const widthsAt = (clientX: number) =>
          scaleTableGrid(start, (clientX - startX) / screenPerModel, maxWidth)
        const heightsAt = (clientY: number) =>
          scaleRowHeights(rowHeights, (clientY - startY) / screenPerCss)
        const guide = createDragGuide(
          table.ownerDocument,
          'outline',
          rect.left,
          rect.bottom - tableHeight,
          rect.width,
          tableHeight,
        )
        const rowTotal = rowHeights.reduce((sum, height) => sum + height, 0)
        const minHeight =
          Math.max(0, ...rowHeights.map((height) => Math.min(MIN_ROW_PX, height) / height)) *
          rowTotal
        const minWidth = scaleTableGrid(start, -startTotal, maxWidth).reduce(
          (sum, width) => sum + width,
          0,
        )
        const cleanup = () => {
          window.removeEventListener('mousemove', onMove, true)
          window.removeEventListener('mouseup', onUp)
          window.removeEventListener('keydown', onKey, true)
          window.removeEventListener('blur', cancel)
          window.removeEventListener('pointercancel', cancel)
          guide.remove()
          stopDrag = null
        }
        const cancel = () => {
          cleanup()
          hideHandle()
        }
        const onMove = (e: MouseEvent) => {
          if (!view.editable || view.state.doc !== initialDoc) return cancel()
          if (e.buttons === 0) return onUp(e)
          e.stopPropagation()
          const width = Math.max(
            minWidth,
            Math.min(
              Math.max(maxWidth, startTotal),
              startTotal + (e.clientX - startX) / screenPerModel,
            ),
          )
          const height = Math.max(minHeight, rowTotal + (e.clientY - startY) / screenPerCss)
          guide.show(
            0,
            0,
            rect.width + (width - startTotal) * screenPerModel,
            tableHeight + (height - rowTotal) * screenPerCss,
          )
        }
        const onUp = (e: MouseEvent) => {
          if (!view.editable || view.state.doc !== initialDoc) return cancel()
          const edit = source?.read() ?? view.state
          if (edit.doc !== state.doc) return cancel()
          cleanup()
          const widths = widthsAt(e.clientX)
          const heights = heightsAt(e.clientY)
          const widthChanged = widths.some((width, index) => Math.abs(width - start[index]) > 0.01)
          const heightChanged = heights.some(
            (height, index) => Math.abs(height - rowHeights[index]) > 0.5,
          )
          hideHandle()
          if (!widthChanged && !heightChanged) return
          let gridTransaction: Transaction | undefined
          if (widthChanged)
            setTableGridAtCell(cellPos, widths)(edit, (next) => {
              gridTransaction = next
            })
          const tr = gridTransaction ?? edit.tr
          if (heightChanged) {
            const resizeRow = (position: number, index: number, chrome: number) => {
              const rule = edit.doc.nodeAt(position)?.attrs.heightRule
              tr.setNodeAttribute(
                position,
                'heightTwips',
                Math.round(Math.max(1, heights[index] - chrome) * 15),
              )
              tr.setNodeAttribute(position, 'heightRule', rule === 'exact' ? 'exact' : 'atLeast')
            }
            if (source) {
              const chrome = measuredChrome(table, source.rows, screenPerCss)
              source.rows.forEach((row, index) =>
                resizeRow(row.position, index, chrome.get(row.chrome) ?? 0),
              )
            } else {
              const chrome = new Map<string, number>()
              rows.forEach((row, index) => {
                const expression = row.tr.style.getPropertyValue('--doc-row-chrome')
                let value = chrome.get(expression)
                if (value === undefined) {
                  value = rowChromePx(row.tr, row.scale)
                  chrome.set(expression, value)
                }
                resizeRow(row.pos, index, value)
              })
            }
          }
          tr.setMeta(COMMIT_GEOMETRY, true)
          if (source) source.dispatch(tr)
          else view.dispatch(tr)
        }
        const onKey = (e: KeyboardEvent) => {
          if (e.key !== 'Escape') return
          e.preventDefault()
          e.stopPropagation()
          cancel()
        }
        stopDrag = cleanup
        window.addEventListener('blur', cancel)
        window.addEventListener('pointercancel', cancel)
        window.addEventListener('mousemove', onMove, true)
        window.addEventListener('mouseup', onUp)
        window.addEventListener('keydown', onKey, true)
      }

      // the handle floats outside the table's corner, so reaching it always
      // leaves the table box first — hide on a grace period, not instantly
      let hideTimer: number | null = null
      const cancelHide = () => {
        if (hideTimer !== null) window.clearTimeout(hideTimer)
        hideTimer = null
      }
      const scheduleHide = () => {
        cancelHide()
        hideTimer = window.setTimeout(() => {
          hideTimer = null
          hideHandle()
        }, 300)
      }
      const onScroll = () => {
        if (tablePos === null) return
        cancelHide()
        // Scroll delivery can follow a hover that already used the new geometry.
        const hit = pointer && document.elementFromPoint(pointer.x, pointer.y)
        if (
          stopDrag ||
          !view.editable ||
          !hit ||
          (!handle.contains(hit) &&
            !resizer.contains(hit) &&
            tablePosFromTarget(view, hit) !== tablePos)
        )
          hideHandle()
      }
      const onHandleMove = (event: MouseEvent) => {
        pointer = { x: event.clientX, y: event.clientY }
        event.stopPropagation()
      }

      view.dom.addEventListener('mousemove', onMouseMove)
      view.dom.addEventListener('mouseleave', scheduleHide)
      handle.addEventListener('mousemove', onHandleMove)
      handle.addEventListener('mouseenter', cancelHide)
      handle.addEventListener('mouseleave', scheduleHide)
      handle.addEventListener('mousedown', onMouseDown)
      handle.addEventListener('click', onClick)
      handle.addEventListener('dragstart', onDragStart)
      resizer.addEventListener('mousemove', onHandleMove)
      resizer.addEventListener('mouseenter', cancelHide)
      resizer.addEventListener('mouseleave', scheduleHide)
      resizer.addEventListener('mousedown', onResizeDown)
      document.addEventListener('scroll', onScroll, true)

      return {
        update(_view, prevState) {
          // any doc change invalidates the captured position; the next hover re-syncs
          if (!view.editable || prevState.doc !== view.state.doc) {
            const stop = stopDrag
            if (stop)
              queueMicrotask(() => {
                if (stopDrag === stop) stop()
              })
            hideHandle()
          }
        },
        destroy() {
          stopDrag?.()
          cancelHide()
          view.dom.removeEventListener('mousemove', onMouseMove)
          view.dom.removeEventListener('mouseleave', scheduleHide)
          document.removeEventListener('scroll', onScroll, true)
          handle.remove()
          resizer.remove()
        },
      }
    },
  })
}
