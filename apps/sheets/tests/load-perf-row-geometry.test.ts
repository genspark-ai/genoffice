import { SheetSkeleton, type IRowData } from '@univerjs/core'
import { INTERCEPTOR_POINT, SheetInterceptorService } from '@univerjs/sheets'
import { SheetsFilterService } from '@univerjs/sheets-filter'
import { TableManager } from '@univerjs/sheets-table'
import { describe, expect, it, vi } from 'vitest'

import { installSparseRowGeometry } from '../src/renderer/load-perf-patches'

type Rows = Record<number, IRowData | undefined>
interface Geometry {
  rowTotalHeight: number
  rowHeightAccumulation: number[]
}
type Generate = (this: unknown, rowCount: number, rows: Rows, defaultHeight: number) => Geometry

const prototype = SheetSkeleton.prototype as unknown as { _generateRowMatrixCache: Generate }
const univerGenerate = prototype._generateRowMatrixCache
installSparseRowGeometry()
const patchedGenerate = prototype._generateRowMatrixCache

const LARGE = 100_000
const STOCK_HANDLERS = [{ priority: 100 }, {}]

function layout(
  options: {
    handlers?: readonly { priority?: number }[]
    filterModel?: object | null
    tables?: readonly object[]
    rowGaps?: object
  } = {},
) {
  const getRowFiltered = vi.fn(() => false)
  const services = new Map<unknown, unknown>([
    [
      SheetInterceptorService,
      {
        _interceptorsByName: new Map([
          [INTERCEPTOR_POINT.ROW_FILTERED, options.handlers ?? STOCK_HANDLERS],
        ]),
      },
    ],
    [SheetsFilterService, { getFilterModel: () => options.filterModel ?? null }],
    [TableManager, { getTablesBySubunitId: () => options.tables ?? [] }],
  ])
  const gapConfig = options.rowGaps ? { rowGaps: options.rowGaps } : {}
  return {
    getRowFiltered,
    self: {
      worksheet: { getRowFiltered, getUnitId: () => 'unit', getSheetId: () => 'sheet' },
      _injector: { get: (token: unknown) => services.get(token) },
      gapConfig,
      _gapConfig: gapConfig,
    },
  }
}

const SPARSE_ROWS: Rows = {
  0: { h: 30 },
  7: { h: 24, ah: 41 },
  8: { h: 24, ah: 41, ia: 1 },
  9: { h: 24, ah: 41, ia: 0 },
  10: { ah: 0 },
  500: { h: 60, hd: 1 },
  501: { hd: 1 },
  502: {},
  [LARGE - 1]: { h: 12 },
}

describe('sparse row geometry on large sheets', () => {
  it('replaces the row accumulation method', () => {
    expect(patchedGenerate).not.toBe(univerGenerate)
  })

  it('matches the stock accumulation for custom, auto and hidden rows without asking per row', () => {
    const fast = layout()
    const patched = patchedGenerate.call(fast.self, LARGE, SPARSE_ROWS, 19)
    const stock = univerGenerate.call(layout().self, LARGE, SPARSE_ROWS, 19)

    expect(patched.rowTotalHeight).toBe(stock.rowTotalHeight)
    expect(patched.rowHeightAccumulation).toEqual(stock.rowHeightAccumulation)
    expect(fast.getRowFiltered).not.toHaveBeenCalled()
  })

  it('ignores row records outside the sheet', () => {
    const rows: Rows = { 3: { h: 50 }, [LARGE]: { h: 99 }, [LARGE + 40]: { hd: 1 } }
    const patched = patchedGenerate.call(layout().self, LARGE, rows, 20)
    const stock = univerGenerate.call(layout().self, LARGE, rows, 20)
    expect(patched.rowHeightAccumulation).toEqual(stock.rowHeightAccumulation)
    expect(patched.rowTotalHeight).toBe(stock.rowTotalHeight)
  })

  it('reuses the uniform result until the row count or default height changes', () => {
    const { self } = layout()
    const first = patchedGenerate.call(self, LARGE, {}, 20)
    expect(patchedGenerate.call(self, LARGE, {}, 20)).toBe(first)
    expect(patchedGenerate.call(self, LARGE, {}, 21)).not.toBe(first)
    expect(patchedGenerate.call(self, LARGE + 1, {}, 20)).not.toBe(first)
    expect(patchedGenerate.call(self, LARGE, { 5: { h: 40 } }, 20)).not.toBe(first)
    expect(first.rowTotalHeight).toBe(LARGE * 20)
  })

  it.each([
    ['a sheet under the size threshold', LARGE - 1, {}],
    ['a sheet with a filter', LARGE, { filterModel: {} }],
    ['a sheet with a table', LARGE, { tables: [{}] }],
    ['row gaps', LARGE, { rowGaps: { 4: 10 } }],
    ['an added row-filter interceptor', LARGE, { handlers: [...STOCK_HANDLERS, {}] }],
    ['reprioritized row-filter interceptors', LARGE, { handlers: [{ priority: 50 }, {}] }],
  ])('leaves %s to the stock per-row path', (_name, rowCount, options) => {
    const { self, getRowFiltered } = layout(options)
    patchedGenerate.call(self, rowCount, { 2: { h: 33 } }, 20)
    expect(getRowFiltered).toHaveBeenCalledTimes(rowCount)
  })
})
