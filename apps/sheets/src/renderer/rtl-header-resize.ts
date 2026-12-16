/**
 * Column-width dragging on a mirrored (RTL) sheet. Univer's
 * HeaderResizeRenderController reads the grid in LTR terms: the handle on a
 * column's left edge belongs to the previous column, the handle on its right
 * edge to the column itself, and dragging right widens. Mirrored, the border
 * between two columns swaps sides, so the stock handle resizes the neighbour
 * and the stock drag runs backwards. These patches run after the stock
 * handlers and take over on RTL skeletons only.
 */
import { DeltaColumnWidthCommand } from '@univerjs/sheets'
import {
  getCoordByOffset,
  getTransformCoord,
  HeaderResizeRenderController,
} from '@univerjs/sheets-ui'
import { CURSOR_TYPE, SHEET_VIEWPORT_KEY, Vector2 } from '@univerjs/engine-render'

import { isRtlSkeleton } from './rtl-grid-mirror'

const COLUMN_HEADER_KEY = '__SpreadsheetColumnHeader__'
const HANDLE_SIZE = 12
const THUMB_SIZE = 4
const MINIMAL_OFFSET = 2

export interface RtlResizeTarget {
  readonly column: number
  /** Left of the resize handle, scene units. */
  readonly left: number
}

/**
 * The column whose width a pointer at `x` would change. `startX`/`endX` are
 * the MIRRORED span of the hovered `column`: its left edge is the end of the
 * column (border with `column + 1`), its right edge the border with
 * `column - 1`.
 */
export function rtlResizeTarget(params: {
  column: number
  startX: number
  endX: number
  x: number
  handle: number
}): RtlResizeTarget | null {
  const { column, startX, endX, x, handle } = params
  const half = handle / 2
  if (x >= startX && x <= startX + half) return { column, left: startX - half }
  if (x >= endX - half && x <= endX) {
    return column > 0 ? { column: column - 1, left: endX - half } : null
  }
  return null
}

export interface RtlResizeDrag {
  /** Width change to apply to the column. */
  readonly deltaWidth: number
  /** Pointer travelled far enough to count as a drag. */
  readonly started: boolean
}

/**
 * Width change for a drag of the resize line in scene space. Dragging left
 * widens the column. The line stays inside the viewport and the column keeps
 * at least the stock minimum width.
 */
export function rtlResizeDrag(params: {
  startX: number
  moveX: number
  cellStartX: number
  cellEndX: number
  viewLeft: number
}): RtlResizeDrag {
  const { startX, moveX, cellStartX, cellEndX, viewLeft } = params
  const raw = startX - moveX
  const maxWidthGrowth = cellStartX - viewLeft
  const minWidthChange = -(cellEndX - cellStartX) + MINIMAL_OFFSET
  return {
    deltaWidth: Math.max(Math.min(raw, maxWidthGrowth), minWidthChange),
    started: Math.abs(raw) >= MINIMAL_OFFSET,
  }
}

function currentSkeleton(controller: any): any {
  return controller._sheetSkeletonManagerService?.getCurrentParam?.()?.skeleton
}

export function patchHeaderResize(): void {
  const proto = HeaderResizeRenderController.prototype as any

  const origHover = proto._initialHover
  proto._initialHover = function (initialType = 0) {
    origHover.call(this, initialType)
    if (initialType !== 1) return
    const header = this._context.components.get(COLUMN_HEADER_KEY)
    if (!header) return
    const sub = header.onPointerMove$.subscribeEvent((evt: any) => {
      const skeleton = currentSkeleton(this)
      if (!isRtlSkeleton(skeleton) || !this._columnResizeRect) return
      const scene = this._context.scene
      const { startX, endX, column } = getCoordByOffset(evt.offsetX, evt.offsetY, scene, skeleton)
      const { x } = getTransformCoord(evt.offsetX, evt.offsetY, scene, skeleton)
      const { scaleX, scaleY } = scene.getAncestorScale()
      const handle = HANDLE_SIZE / Math.max(scaleX, scaleY)
      const target = rtlResizeTarget({ column, startX, endX, x, handle })
      if (!target) {
        this._columnResizeRect.hide()
        return
      }
      const config = skeleton.worksheet.getConfig?.()
      const configured = config?.columnHeader?.height
      const baseHeight =
        typeof configured === 'number' && configured > 0
          ? Math.min(configured, skeleton.columnHeaderHeight)
          : skeleton.columnHeaderHeight
      const gutter = Math.max(0, skeleton.columnHeaderHeightAndMarginTop - baseHeight)
      const size = baseHeight * 0.7
      this._currentColumn = target.column
      this._columnResizeRect.transformByState({
        left: target.left,
        top: gutter + baseHeight / 2 - size / 2,
      })
      this._columnResizeRect.setShapeProps({ size })
      this._columnResizeRect.show()
    })
    this._headerPointerSubs?.add(sub)
  }

  const origResize = proto._initialHoverResize
  proto._initialHoverResize = function (initialType = 0) {
    origResize.call(this, initialType)
    if (initialType !== 1 || !this._columnResizeRect) return
    this.disposeWithMe(
      this._columnResizeRect.onPointerDown$.subscribeEvent(() => {
        const skeleton = currentSkeleton(this)
        // Stock bailed out without subscribing, or the sheet is LTR.
        if (!isRtlSkeleton(skeleton) || !this._scenePointerMoveSub) return
        this._clearObserverEvent()
        const scene = this._context.scene
        const viewport = scene.getViewport(SHEET_VIEWPORT_KEY.VIEW_MAIN)
        const column = this._currentColumn
        // Mirrored span: the column's end edge is its left edge.
        const cell = skeleton.getNoMergeCellWithCoordByIndex(this._currentRow, column)
        const startPointerX = this._startOffsetX
        const rectLeft = this._columnResizeRect?.left ?? 0
        const { scaleX: startScaleX, scaleY: startScaleY } = scene.getAncestorScale()
        this._resizeHelperShape?.transformByState({
          left: cell.startX - THUMB_SIZE / Math.max(startScaleX, startScaleY) / 2,
        })
        let started = false
        let deltaWidth = 0
        this._scenePointerMoveSub = scene.onPointerMove$.subscribeEvent((moveEvt: any) => {
          const relative = scene.getCoordRelativeToViewport(
            Vector2.FromArray([this._startOffsetX, this._startOffsetY]),
          )
          const scrollXY = scene.getScrollXYInfoByViewport(relative, viewport)
          const { x: moveX } = getTransformCoord(moveEvt.offsetX, moveEvt.offsetY, scene, skeleton)
          const { scaleX, scaleY } = scene.getAncestorScale()
          const thumb = THUMB_SIZE / Math.max(scaleX, scaleY)
          const drag = rtlResizeDrag({
            startX: startPointerX,
            moveX,
            cellStartX: cell.startX,
            cellEndX: cell.endX,
            viewLeft: scrollXY.x,
          })
          deltaWidth = drag.deltaWidth
          started = started || drag.started
          if (!started) return
          this._resizeHelperShape?.transformByState({ left: cell.startX - deltaWidth - thumb / 2 })
          this._columnResizeRect?.transformByState({ left: rectLeft - deltaWidth + thumb / 2 })
          this._columnResizeRect?.show()
          scene.setCursor(CURSOR_TYPE.COLUMN_RESIZE)
        })
        this._scenePointerUpSub = scene.onPointerUp$.subscribeEvent(() => {
          this._clearObserverEvent()
          this._resizeHelperShape?.dispose()
          this._resizeHelperShape = null
          scene.enableObjectsEvent()
          if (!started) return
          scene.resetCursor()
          this._rowResizeRect?.hide()
          this._columnResizeRect?.hide()
          this._commandService.executeCommand(DeltaColumnWidthCommand.id, {
            deltaX: deltaWidth,
            anchorCol: column,
          })
        })
      }),
    )
  }
}
