/**
 * Excel `alignment horizontal="centerContinuous"` (Center Across Selection):
 * a cell's text centers across itself plus the run of trailing blank cells
 * that carry the same alignment, clipped at the run's edges, without merging.
 * Univer has no such alignment, so cells keep it as an `ht` value of their
 * own; the patches below hand Univer's painter CENTER + OVERFLOW and widen
 * the overflow rectangle (also the clip box) and the centering box to the
 * run, which is read from the sheet on every layout so edits move it.
 */
import { HorizontalAlign, WrapStrategy, type IStyleData } from '@univerjs/core'
import { Font, SpreadsheetSkeleton } from '@univerjs/engine-render'
import { ISheetClipboardService } from '@univerjs/sheets-ui'

import { centerAcrossRunEnd, isBlankCell, isCenterAcross } from './center-across'
import type { UniverRuntime } from './univer-state'

interface WorksheetLike {
  getCellRaw(row: number, column: number): Parameters<typeof isBlankCell>[0]
  getComposedCellStyleByCellData(row: number, column: number, cell: unknown): IStyleData
  getMergedCell(row: number, column: number): unknown
}

interface SkeletonLike {
  worksheet: WorksheetLike
  getColumnCount(): number
  intersectMergeRange(row: number, column: number): boolean
  appendToOverflowCache(row: number, column: number, start: number, end: number): void
  getCellWithCoordByIndex(row: number, column: number, header: boolean): { endX: number }
}

/// The CENTER twin handed to the painter for a center-across cell → the last
/// column of its run as of the last layout (absent before the overflow pass).
const runEnds = new WeakMap<object, number | undefined>()

function sheetRunEnd(skeleton: SkeletonLike, row: number, column: number): number {
  const worksheet = skeleton.worksheet
  return centerAcrossRunEnd(column, skeleton.getColumnCount() - 1, (next) => {
    const cell = worksheet.getCellRaw(row, next)
    if (!isBlankCell(cell) || worksheet.getMergedCell(row, next)) return false
    return isCenterAcross(worksheet.getComposedCellStyleByCellData(row, next, cell))
  })
}

/// The HTML another program pastes has no word for the alignment (a paste
/// inside the workbook reads the cells, not the HTML): say centered there.
export function installCenterAcrossCopy(runtime: UniverRuntime): { dispose(): void } {
  return runtime.univer
    .__getInjector()
    .get(ISheetClipboardService)
    .addClipboardHook({
      id: 'genoffice-center-across-copy',
      onCopyCellStyle: (row, column) => {
        const sheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheet()
        return isCenterAcross(sheet?.getComposedCellStyle(row, column))
          ? { style: 'text-align: center;' }
          : null
      },
    })
}

let installed = false

export function installCenterContinuousRender(): void {
  if (installed) return
  installed = true
  const skeletonProto = SpreadsheetSkeleton.prototype as any
  const origFontCache = skeletonProto._setFontStylesCache
  skeletonProto._setFontStylesCache = function (
    row: number,
    column: number,
    cell: unknown,
    style: IStyleData | undefined,
  ) {
    if (!isCenterAcross(style)) return origFontCache.call(this, row, column, cell, style)
    // Excel draws a wrapped center-across title on one line across the run.
    const renderStyle = { ...style, ht: HorizontalAlign.CENTER, tb: WrapStrategy.OVERFLOW }
    runEnds.set(renderStyle, undefined)
    return origFontCache.call(this, row, column, cell, renderStyle)
  }
  const origOverflow = skeletonProto._calculateOverflowCell
  skeletonProto._calculateOverflowCell = function (
    this: SkeletonLike,
    row: number,
    column: number,
    config: { style?: object | null },
  ) {
    if (!config.style || !runEnds.has(config.style) || this.intersectMergeRange(row, column)) {
      return origOverflow.call(this, row, column, config)
    }
    const end = sheetRunEnd(this, row, column)
    runEnds.set(config.style, end)
    // A run of one keeps Univer's centered overflow; a longer one bounds the
    // text on both sides whatever its width and type (numbers included).
    if (end === column) return origOverflow.call(this, row, column, config)
    this.appendToOverflowCache(row, column, column, end)
    return false
  }
  const fontProto = Font.prototype as any
  // Both text paths center within renderFontCtx's cell box (Text.drawWith
  // width / documents.resize width); stretch that box to the run so the
  // centering midpoint is the run's, not the anchor cell's.
  for (const method of ['_renderText', '_renderDocuments']) {
    const orig = fontProto[method]
    fontProto[method] = function (
      ctx: unknown,
      row: number,
      col: number,
      renderFontCtx: {
        startX: number
        endX: number
        fontCache?: { style?: object | null }
        spreadsheetSkeleton?: SkeletonLike
      },
      overflowCache: unknown,
    ) {
      const skeleton = renderFontCtx?.spreadsheetSkeleton
      const style = renderFontCtx?.fontCache?.style
      const end = style ? runEnds.get(style) : undefined
      if (end === undefined || end <= col || !skeleton) {
        return orig.call(this, ctx, row, col, renderFontCtx, overflowCache)
      }
      const savedEndX = renderFontCtx.endX
      const endCoord = skeleton.getCellWithCoordByIndex(row, end, false)
      // RTL mirroring swaps x coordinates; only widen a sane LTR box.
      if (endCoord && endCoord.endX > renderFontCtx.startX) renderFontCtx.endX = endCoord.endX
      try {
        return orig.call(this, ctx, row, col, renderFontCtx, overflowCache)
      } finally {
        renderFontCtx.endX = savedEndX
      }
    }
  }
}
