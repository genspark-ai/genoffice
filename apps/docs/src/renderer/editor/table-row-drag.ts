import { Plugin, PluginKey } from '@tiptap/pm/state'
import { rowBorderAt } from './table-border-hover'
import { columnResizingPluginKey } from '@tiptap/pm/tables'
import type { EditorView } from '@tiptap/pm/view'
import { displayedCanvasScale } from '../canvas-scale'

import { createDragGuide } from './drag-guide'
import { COMMIT_GEOMETRY } from './geometry-edit'

export const tableRowDragKey = new PluginKey('docTableRowDrag')

const MIN_ROW_PX = 4

interface RowTarget {
  tr: HTMLTableRowElement
  /** absolute pos of the docTableRow node */
  pos: number
}

function columnHandleLive(view: EditorView): boolean {
  const state = columnResizingPluginKey.getState(view.state) as
    { activeHandle: number; dragging: unknown } | undefined
  return !!state && (state.activeHandle >= 0 || !!state.dragging)
}

/** the new w:trHeight for a row drawn `startPx` tall after a pointer delta of `deltaPx` */
export function draggedRowHeightTwips(startPx: number, deltaPx: number): number {
  return Math.round(Math.max(MIN_ROW_PX, startPx + deltaPx) * 15)
}

/** Page bands and the extra space used to align fragments are canvas layout,
 * not part of the authored row. Read these once, at pointer down. */
export function rowDragGeometry(tr: HTMLTableRowElement) {
  const drawn = tr.getBoundingClientRect().height
  const canvas = tr.closest<HTMLElement>('.doc-zoom')
  const scale = canvas
    ? displayedCanvasScale(canvas)
    : (tr.offsetHeight && drawn / tr.offsetHeight) || 1
  const painted = canvas ? drawn / scale : tr.offsetHeight
  let extra = Number(tr.dataset.splitExtra) || 0
  for (const gap of tr.querySelectorAll('.page-gap-split-row, .page-gap-cell-spacer')) {
    if (gap.closest('tr') === tr) extra += gap.getBoundingClientRect().height / scale
  }
  return { height: painted - extra, extra, scale }
}

/** Measure the chrome from the same height expression used by the row CSS. */
export function rowChromePx(tr: HTMLElement, scale: number): number {
  const cell = tr.querySelector('td,th')
  if (!(cell instanceof HTMLElement) || !tr.style.getPropertyValue('--doc-row-chrome')) return 0
  const probe = tr.ownerDocument.createElement('div')
  probe.style.cssText = 'position:absolute;visibility:hidden;height:var(--doc-row-chrome)'
  cell.appendChild(probe)
  const chrome = probe.getBoundingClientRect().height / scale
  probe.remove()
  return Number.isFinite(chrome) ? chrome : 0
}

function startDrag(
  view: EditorView,
  event: MouseEvent,
  target: RowTarget,
  onEnd: () => void,
): () => void {
  const { tr, pos } = target
  const win = view.dom.ownerDocument.defaultView ?? window
  const initialDoc = view.state.doc
  const { height: startCss, scale: screenPerCss } = rowDragGeometry(tr)
  const chrome = rowChromePx(tr, screenPerCss)
  const rect = tr.getBoundingClientRect()
  const guide = createDragGuide(tr.ownerDocument, 'row', rect.left, rect.bottom, rect.width, 1)
  const startY = event.clientY
  const cssAt = (clientY: number) =>
    Math.max(MIN_ROW_PX, startCss + (clientY - startY) / screenPerCss)
  const cleanup = () => {
    guide.remove()
    onEnd()
    win.removeEventListener('mousemove', move, true)
    win.removeEventListener('mouseup', finish)
    win.removeEventListener('keydown', cancel, true)
    win.removeEventListener('blur', cleanup)
    win.removeEventListener('pointercancel', cleanup)
  }
  function move(moveEvent: MouseEvent) {
    if (!view.editable || view.state.doc !== initialDoc) return cleanup()
    if (moveEvent.buttons === 0) return finish(moveEvent)
    moveEvent.stopPropagation()
    guide.show(0, (cssAt(moveEvent.clientY) - startCss) * screenPerCss)
  }
  function finish(upEvent: MouseEvent) {
    if (!view.editable || view.state.doc !== initialDoc) return cleanup()
    cleanup()
    const deltaPx = (upEvent.clientY - startY) / screenPerCss
    if (Math.abs(deltaPx) < 0.5) return
    const row = view.state.doc.nodeAt(pos)
    if (!row || row.type.name !== 'docTableRow') return
    const heightRule = row.attrs.heightRule === 'exact' ? 'exact' : 'atLeast'
    const twips = Math.max(15, draggedRowHeightTwips(startCss, deltaPx) - Math.round(chrome * 15))
    view.dispatch(
      view.state.tr
        .setNodeAttribute(pos, 'heightTwips', twips)
        .setNodeAttribute(pos, 'heightRule', heightRule)
        .setMeta(COMMIT_GEOMETRY, true),
    )
  }
  function cancel(keyEvent: KeyboardEvent) {
    if (keyEvent.key !== 'Escape') return
    keyEvent.preventDefault()
    keyEvent.stopPropagation()
    cleanup()
  }
  win.addEventListener('mousemove', move, true)
  win.addEventListener('mouseup', finish)
  win.addEventListener('keydown', cancel, true)
  win.addEventListener('blur', cleanup)
  win.addEventListener('pointercancel', cleanup)
  event.preventDefault()
  return cleanup
}

/** Word's horizontal border drag: pulling a row's bottom border sets that row's height */
export function tableRowDrag(): Plugin {
  let stop: (() => void) | undefined
  return new Plugin({
    key: tableRowDragKey,
    view: () => ({
      update(view, previous) {
        if (!view.editable || view.state.doc !== previous.doc) stop?.()
      },
      destroy: () => stop?.(),
    }),
    props: {
      handleDOMEvents: {
        mousedown: (view, event) => {
          if (!view.editable || event.button !== 0 || event.shiftKey || columnHandleLive(view))
            return false
          const target = rowBorderAt(view, event)
          if (!target) return false
          stop?.()
          stop = startDrag(view, event, target, () => {
            stop = undefined
          })
          return true
        },
      },
    },
  })
}
