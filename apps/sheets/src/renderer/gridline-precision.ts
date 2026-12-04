import { BooleanNumber, SheetSkeleton } from '@univerjs/core'
import {
  FIX_ONE_PIXEL_BLUR_OFFSET,
  getColor,
  Spreadsheet,
  Viewport,
  type SpreadsheetSkeleton,
  type UniverRenderingContext2D,
} from '@univerjs/engine-render'

const SPARSE_ROW_SPAN = 4_096
const EXTRA_BOUND = 0.4
const MAX_EXTRA_ROWS = 64
const GRIDLINE_PRECISION_LIMIT = 2 ** 23

interface CacheCanvas {
  getPixelRatio(): number
  getContext(): UniverRenderingContext2D
  getCanvasEle(): HTMLCanvasElement
}

interface GridlineRenderer {
  _applyCache(
    cacheCanvas: CacheCanvas,
    ctx: UniverRenderingContext2D | undefined,
    sx?: number,
    sy?: number,
    sw?: number,
    sh?: number,
    dx?: number,
    dy?: number,
    dw?: number,
    dh?: number,
  ): void
  getSkeleton(): SpreadsheetSkeleton | undefined
  forceDisableGridlines: boolean
  isPrinting: boolean
  _drawAuxiliary(ctx: UniverRenderingContext2D): void
  _drawGapAreas(
    ctx: UniverRenderingContext2D,
    skeleton: SpreadsheetSkeleton,
    startRow: number,
    endRow: number,
    startColumn: number,
    endColumn: number,
    startX: number,
    endX: number,
    startY: number,
    endY: number,
  ): void
}

/// Hidden rows have the same accumulated height as their previous neighbor.
/// Jump over each run of equal positions in the sheet's physical coordinates.
function* boundaryRows(
  accumulation: readonly number[],
  start: number,
  end: number,
): Iterable<number> {
  let index = start
  while (index <= end) {
    const position = accumulation[index]!
    yield index
    index += 1
    if (accumulation[index] !== position) continue
    let low = index + 1
    let high = end + 1
    while (low < high) {
      const mid = low + Math.floor((high - low) / 2)
      if (accumulation[mid]! <= position) low = mid + 1
      else high = mid
    }
    index = low
  }
}

function* distinctBoundaries(
  accumulation: readonly number[],
  start: number,
  end: number,
): Iterable<number> {
  for (const row of boundaryRows(accumulation, start, end)) yield accumulation[row]!
}

/// A header size that puts the sheet on a whole device pixel: Univer offsets
/// the grid by the row-header width (and the column-header height) times the
/// zoom, and at Excel for Mac's 0.75 a 46px header lands on 34.5. The column
/// headers and the cached grid then round that half pixel apart, and every
/// gridline missed its header separator by a pixel, one way or the other
/// depending on the zoom and the screen. Snapping the size keeps both on the
/// same whole-pixel origin at every zoom.
export function wholePixelHeaderSize(size: number, scale: number, pixelRatio: number): number {
  const device = scale * pixelRatio
  if (!size || !(device > 0)) return size
  return Math.max(1, Math.round(size * device)) / device
}

function snapHeaderSizes(): void {
  const proto = SheetSkeleton.prototype as unknown as {
    _rowHeaderWidth: number
    _columnHeaderHeight: number
    worksheet?: { getZoomRatio?(): number }
  }
  // the skeleton's own scale stays 1; the zoom lives on the worksheet
  const deviceScale = (skeleton: typeof proto) => skeleton.worksheet?.getZoomRatio?.() || 1
  const pixelRatio = () => (typeof window === 'undefined' ? 1 : window.devicePixelRatio || 1)
  Object.defineProperty(proto, 'rowHeaderWidth', {
    configurable: true,
    get(this: typeof proto) {
      return wholePixelHeaderSize(this._rowHeaderWidth, deviceScale(this), pixelRatio())
    },
  })
  Object.defineProperty(proto, 'columnHeaderHeight', {
    configurable: true,
    get(this: typeof proto) {
      return wholePixelHeaderSize(this._columnHeaderHeight, deviceScale(this), pixelRatio())
    },
  })
}

/// The viewport caches the sheet with a margin of `bufferEdge` scene units
/// and copies the cache back from that margin. Scaled by the zoom the margin
/// can land between device pixels; the cache translation rounds it and the
/// copy does not, which moved every gridline a pixel off its header separator
/// at zooms like 110%. A margin snapped to whole device pixels keeps the two
/// in step.
function snapViewportBufferEdges(): void {
  const proto = Viewport.prototype as unknown as {
    calcViewportInfo(...args: unknown[]): { bufferEdgeX?: number; bufferEdgeY?: number } | null
    scene?: { scaleX?: number; scaleY?: number }
  }
  const original = proto.calcViewportInfo
  if (!original) return
  proto.calcViewportInfo = function (this: typeof proto, ...args: unknown[]) {
    const info = original.apply(this, args)
    if (!info) return info
    const pixelRatio = typeof window === 'undefined' ? 1 : window.devicePixelRatio || 1
    const scaleX = (this.scene?.scaleX || 1) * pixelRatio
    const scaleY = (this.scene?.scaleY || 1) * pixelRatio
    if (info.bufferEdgeX) info.bufferEdgeX = Math.round(info.bufferEdgeX * scaleX) / scaleX
    if (info.bufferEdgeY) info.bufferEdgeY = Math.round(info.bufferEdgeY * scaleY) / scaleY
    return info
  }
}

let installed = false

/** Keep one-pixel gridlines whole: distant ones drawn in viewport-local coordinates, and the
 * cached sheet copied to the screen on whole device pixels. */
export function installGridlinePrecision(): void {
  if (installed) return
  const prototype = Spreadsheet.prototype as unknown as GridlineRenderer
  const original = prototype._drawAuxiliary
  if (!original || !prototype._drawGapAreas) return
  installed = true
  snapHeaderSizes()
  snapViewportBufferEdges()
  // The viewport paints the sheet into a cache canvas and copies it to the
  // screen, unsmoothed, at the row-header width times the zoom: Excel for
  // Mac's 100% draws at 0.75, so a 46px header lands the copy on a half
  // device pixel (34.5). The GPU copies the quad as two triangles that round
  // that half pixel apart, and the one-pixel gridlines in the upper triangle
  // fell between pixels: vertical lines vanished in a diagonal staircase. The
  // copy keeps its size and lands on whole device pixels instead.
  const applyCache = prototype._applyCache
  if (applyCache) {
    prototype._applyCache = function (cacheCanvas, ctx, sx, sy, sw, sh, dx, dy, dw, dh) {
      if (!ctx) return
      const ratio = cacheCanvas.getPixelRatio()
      const whole = (v = 0) => Math.round(v * ratio) / ratio
      // the destination rounds down: the headers draw their own lines at the
      // same offset, and a half pixel rounded up put every gridline one
      // device pixel right of its header separator
      const down = (v = 0) => Math.floor(v * ratio + 1e-6) / ratio
      const width = whole(sw)
      const height = whole(sh)
      return applyCache.call(
        this,
        cacheCanvas,
        ctx,
        whole(sx),
        whole(sy),
        width,
        height,
        down(dx),
        down(dy),
        dw === sw ? width : whole(dw),
        dh === sh ? height : whole(dh),
      )
    }
  }
  prototype._drawAuxiliary = function (ctx) {
    const skeleton = this.getSkeleton()
    const segment = skeleton?.rowColumnSegment
    const rows = skeleton?.rowHeightAccumulation
    const columns = skeleton?.columnWidthAccumulation
    if (!skeleton || !segment || !rows?.length || !columns?.length || this.isPrinting)
      return original.call(this, ctx)
    if (skeleton.showGridlines === BooleanNumber.FALSE || this.forceDisableGridlines) return

    const rowCount = segment.endRow - segment.startRow + 1
    const sparse = rowCount > SPARSE_ROW_SPAN
    const rowPadding = Math.ceil(rowCount * EXTRA_BOUND)
    const extraRows = sparse ? Math.min(MAX_EXTRA_ROWS, rowPadding) : rowPadding
    const extraColumns = Math.ceil((segment.endColumn - segment.startColumn + 1) * EXTRA_BOUND)
    const startRow = Math.max(0, segment.startRow - extraRows)
    const endRow = Math.min(rows.length - 1, segment.endRow + extraRows)
    const startColumn = Math.max(0, segment.startColumn - extraColumns)
    const endColumn = Math.min(columns.length - 1, segment.endColumn + extraColumns)
    if (startRow > endRow || startColumn > endColumn) return
    const startX = columns[startColumn - 1] ?? 0
    const endX = columns[endColumn]!
    const startY = rows[startRow - 1] ?? 0
    const endY = rows[endRow]!
    const { a, d } = ctx.getTransform()
    const scaleX = Math.abs(a) || 1
    const scaleY = Math.abs(d) || 1
    if (
      Math.max(endY * Math.max(1, scaleY), endX * Math.max(1, scaleX)) < GRIDLINE_PRECISION_LIMIT
    ) {
      return original.call(this, ctx)
    }
    // The canvas rasterizer uses float32. At 2^23 it loses the half-device-
    // pixel offset of a one-pixel stroke if we send sheet coordinates.
    const originX = Math.round(startX * scaleX) / scaleX
    const originY = Math.round(startY * scaleY) / scaleY

    ctx.save()
    try {
      ctx.setLineWidthByPrecision(1)
      ctx.strokeStyle =
        skeleton.gridlinesColor ?? ctx.renderConfig.gridlinesColor ?? getColor([214, 216, 219])
      ctx.translate(originX, originY)
      ctx.translateWithPrecisionRatio(FIX_ONE_PIXEL_BLUR_OFFSET, FIX_ONE_PIXEL_BLUR_OFFSET)
      ctx.beginPath()
      const horizontal = (y: number) => {
        ctx.moveToByPrecision(startX - originX, y - originY)
        ctx.lineToByPrecision(endX - originX, y - originY)
      }
      const vertical = (x: number) => {
        ctx.moveToByPrecision(x - originX, startY - originY)
        ctx.lineToByPrecision(x - originX, endY - originY)
      }
      horizontal(startY)
      for (const y of distinctBoundaries(rows, startRow, endRow)) {
        if (y > startY) horizontal(y)
      }
      vertical(startX)
      for (const x of distinctBoundaries(columns, startColumn, endColumn)) {
        if (x > startX) vertical(x)
      }
      ctx.stroke()

      const merged = skeleton.worksheet
        .getMergedCellRange(startRow, startColumn, endRow, endColumn)
        .filter((range) => rows[range.endRow]! > (rows[range.startRow - 1] ?? 0))
      for (const range of [...merged, ...skeleton.overflowCache.toNativeArray()]) {
        const x = (columns[range.startColumn - 1] ?? 0) - originX
        const y = (rows[range.startRow - 1] ?? 0) - originY
        const width = (columns[range.endColumn] ?? columns.at(-1)!) - originX - x
        const height = (rows[range.endRow] ?? rows.at(-1)!) - originY - y
        ctx.clearRectByPrecision(x, y, width, height)
        ctx.beginPath()
        ctx.rectByPrecision(x, y, width, height)
        ctx.stroke()
      }
      ctx.translate(-originX, -originY)
      this._drawGapAreas(
        ctx,
        skeleton,
        startRow,
        endRow,
        startColumn,
        endColumn,
        startX,
        endX,
        startY,
        endY,
      )
    } finally {
      ctx.restore()
    }
  }
}
