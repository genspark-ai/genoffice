/**
 * Faster cell reads for formula references. A range argument (SUM(F$1:F7000))
 * becomes an array of value objects (BaseReferenceObject.toArrayValueObject),
 * one per cell, and Univer 0.25 spends most of a recalculation there:
 *
 * - Every array is kept in FORMULA_REF_TO_ARRAY_CACHE, an LRU of 10,000
 *   ranges whatever their size. A running total over 7,000 rows keeps all
 *   7,000 of its ranges, 24.5 million value objects, alive until the
 *   calculation ends, and the garbage collector walks them again and again.
 *   Here the cached ranges stay under a million cells together (the least
 *   recently used go first); a range used by many formulas, such as a lookup
 *   table, is still built once.
 * - The array is built in one loop that finds the sheet's cell stores once,
 *   not once per cell, and looks each style's number format up once.
 *
 * - getCellData builds two ObjectMatrix wrappers over the sheet's array-formula
 *   ranges on every call, though it only consults them for a cell that holds
 *   an array formula's value. A running total over 7,000 rows reads 24.5
 *   million cells: 49 million throwaway objects, and seconds of garbage
 *   collection. They are built here only when that branch is reached.
 * - getCellValueObject looks a number cell's style up for its number format;
 *   a cell with no style (and no style an interceptor added) has none, so the
 *   lookup is skipped.
 *
 * Both return exactly what the originals do.
 */
import { isNullCell, ObjectMatrix } from '@univerjs/core'
import {
  ArrayValueObject,
  BaseReferenceObject,
  FORMULA_REF_TO_ARRAY_CACHE,
  NullValueObject,
  NumberValueObject,
} from '@univerjs/engine-formula'

type Cell = { s?: unknown; interceptorStyle?: unknown; t?: unknown } | null | undefined
type RangeMap = ConstructorParameters<typeof ObjectMatrix<Range>>[0]
interface Range {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}
interface CellMatrix {
  getValue(row: number, column: number): Cell
}

interface ValueObjectLike {
  isNumber(): boolean
  getValue(): unknown
}

interface ReferenceReads {
  getCellData(row: number, column: number): Cell
  getCellValueObject(cell: NonNullable<Cell>): ValueObjectLike
  _getPatternByCell(cell: NonNullable<Cell>): string
  getCurrentActiveSheetData(): { cellData: CellMatrix } | undefined
  getCurrentRuntimeSheetData(): CellMatrix | undefined
  getCurrentActiveArrayFormulaCellData(): CellMatrix | undefined
  getCurrentRuntimeActiveArrayFormulaCellData(): CellMatrix | undefined
  getCurrentActiveArrayFormulaRange(): RangeMap | undefined
  getCurrentRuntimeActiveArrayFormulaRange(): RangeMap | undefined
  getRuntimeFeatureCellValue(row: number, column: number): Cell
  toArrayValueObject(useCache?: boolean): unknown
  iterator(callback: unknown): void
  getRangePosition(): Range
  getUnitId(): string
  getSheetId(): string
  getCellPattern(unitId: string, sheetId: string, row: number, column: number): string
  _checkIfWorksheetMiss(): boolean
  _getBlankArrayValueObject(): unknown
  _forcedUnitId?: string
  _defaultUnitId?: string
  _forcedSheetId?: string
  _defaultSheetId?: string
  _runtimeFeatureCellData?: Record<string, Record<string, Record<string, CellMatrix>> | undefined>
}

const REQUIRED = [
  'getCellData',
  'getCellValueObject',
  '_getPatternByCell',
  'getCurrentActiveSheetData',
  'getCurrentRuntimeSheetData',
  'getCurrentActiveArrayFormulaCellData',
  'getCurrentRuntimeActiveArrayFormulaCellData',
  'getCurrentActiveArrayFormulaRange',
  'getCurrentRuntimeActiveArrayFormulaRange',
  'getRuntimeFeatureCellValue',
  'toArrayValueObject',
  'iterator',
  'getRangePosition',
  'getUnitId',
  'getSheetId',
  'getCellPattern',
  '_checkIfWorksheetMiss',
  '_getBlankArrayValueObject',
] as const

/** BaseReferenceObject.getCellData, with the range matrices built on demand */
function getCellData(this: ReferenceReads, row: number, column: number): Cell {
  const runtime =
    this.getCurrentRuntimeSheetData()?.getValue(row, column) ||
    this.getCurrentRuntimeActiveArrayFormulaCellData()?.getValue(row, column) ||
    this.getRuntimeFeatureCellValue(row, column)
  if (runtime) return runtime
  const arrayCell = this.getCurrentActiveArrayFormulaCellData()?.getValue(row, column)
  if (arrayCell) {
    const ranges = new ObjectMatrix<Range>(this.getCurrentActiveArrayFormulaRange())
    const runtimeRanges = new ObjectMatrix<Range>(this.getCurrentRuntimeActiveArrayFormulaRange())
    let inRuntimeArrayFormulaRange = false
    ranges.forValue((rangeRow, rangeColumn, range) => {
      if (
        row >= range.startRow &&
        row <= range.endRow &&
        column >= range.startColumn &&
        column <= range.endColumn &&
        runtimeRanges.getValue(rangeRow, rangeColumn)
      ) {
        inRuntimeArrayFormulaRange = true
        return false
      }
    })
    return inRuntimeArrayFormulaRange ? null : arrayCell
  }
  return this.getCurrentActiveSheetData()?.cellData.getValue(row, column)
}

/** most cells the cached range arrays hold together */
export const CACHED_RANGE_CELLS_MAX = 1_000_000

interface RangeCache {
  get(key: string): unknown
  set(key: string, value: unknown): void
  delete(key: string): void
  clear(): void
}

/**
 * The cells each cached range holds, least recently used first, so the cache
 * can be kept under CACHED_RANGE_CELLS_MAX. The cache's own clear() (at every
 * calculation) empties it too.
 */
class RangeCacheBudget {
  private readonly sizes = new Map<string, number>()
  private cells = 0

  constructor(private readonly cache: RangeCache) {}

  touch(key: string): void {
    const size = this.sizes.get(key)
    if (size === undefined) return
    this.sizes.delete(key)
    this.sizes.set(key, size)
  }

  add(key: string, size: number): void {
    const old = this.sizes.get(key)
    if (old !== undefined) {
      this.sizes.delete(key)
      this.cells -= old
    }
    this.sizes.set(key, size)
    this.cells += size
    // the newest range stays even when it alone is over the budget
    for (const [oldest, oldestSize] of this.sizes) {
      if (this.cells <= CACHED_RANGE_CELLS_MAX || oldest === key) break
      this.sizes.delete(oldest)
      this.cells -= oldestSize
      this.cache.delete(oldest)
    }
  }

  reset(): void {
    this.sizes.clear()
    this.cells = 0
  }
}

/** number formats by style id, for one array build (styles can change between calculations) */
let patternsInBuild: Map<string, string> | null = null

export function installReferenceReadFastPath(): { dispose(): void } {
  const proto = BaseReferenceObject.prototype as unknown as ReferenceReads
  const cache = FORMULA_REF_TO_ARRAY_CACHE as unknown as RangeCache
  // renamed upstream: keep the stock reads
  if (
    REQUIRED.some((name) => typeof proto[name] !== 'function') ||
    typeof cache?.delete !== 'function' ||
    typeof cache.clear !== 'function'
  )
    return { dispose() {} }
  const originalGetCellData = proto.getCellData
  const originalPattern = proto._getPatternByCell
  const originalToArray = proto.toArrayValueObject
  const originalClear = cache.clear
  const baseIterator = proto.iterator
  const budget = new RangeCacheBudget(cache)

  const patternByCell = function (this: ReferenceReads, cell: NonNullable<Cell>): string {
    // no style id or object, and none an interceptor added: no number format
    if (cell.s == null && !cell.interceptorStyle) return ''
    if (patternsInBuild && typeof cell.s === 'string' && !cell.interceptorStyle) {
      let pattern = patternsInBuild.get(cell.s)
      if (pattern === undefined) {
        pattern = originalPattern.call(this, cell)
        patternsInBuild.set(cell.s, pattern)
      }
      return pattern
    }
    return originalPattern.call(this, cell)
  }

  /** BaseReferenceObject.toArrayValueObject, built in one loop and cached under the budget */
  const toArrayValueObject = function (this: ReferenceReads, useCache = true): unknown {
    // MultiAreaReferenceObject and other iterators of their own keep the stock build
    if (this.iterator !== baseIterator) return originalToArray.call(this, useCache)
    const { startRow, endRow, startColumn, endColumn } = this.getRangePosition()
    const unitId = this.getUnitId()
    const sheetId = this.getSheetId()
    const key = `${unitId}_${sheetId}_${startRow}_${endRow}_${startColumn}_${endColumn}`
    const cached = cache.get(key)
    if (cached && useCache) {
      budget.touch(key)
      return cached
    }
    const rowSize = endRow - startRow + 1
    const columnSize = endColumn - startColumn + 1
    if (rowSize < 0 || columnSize < 0) return this._getBlankArrayValueObject()
    // a missing sheet or a reference off the grid: the stock build answers with its error
    if (this._checkIfWorksheetMiss() || startRow < 0 || startColumn < 0)
      return originalToArray.call(this, useCache)

    const sheet = this.getCurrentActiveSheetData()?.cellData
    const runtime = this.getCurrentRuntimeSheetData()
    const runtimeArray = this.getCurrentRuntimeActiveArrayFormulaCellData()
    const arrayCells = this.getCurrentActiveArrayFormulaCellData()
    const features: CellMatrix[] = []
    for (const data of Object.values(this._runtimeFeatureCellData ?? {})) {
      const cells = data?.[unitId]?.[sheetId]
      if (cells != null) features.push(cells)
    }
    const patternUnit = (this._forcedUnitId || this._defaultUnitId) as string
    const patternSheet = (this._forcedSheetId || this._defaultSheetId) as string

    const rows: unknown[][] = new Array(rowSize)
    patternsInBuild = new Map()
    try {
      for (let r = startRow; r <= endRow; r++) {
        const row: unknown[] = new Array(columnSize)
        rows[r - startRow] = row
        for (let c = startColumn; c <= endColumn; c++) {
          let cell: Cell = runtime?.getValue(r, c) || runtimeArray?.getValue(r, c)
          if (!cell && features.length > 0) cell = this.getRuntimeFeatureCellValue(r, c)
          if (!cell) {
            // a cell under an array formula: the stock lookup decides which value shows
            cell = arrayCells?.getValue(r, c) ? this.getCellData(r, c) : sheet?.getValue(r, c)
          }
          if (isNullCell(cell as Parameters<typeof isNullCell>[0])) {
            row[c - startColumn] = NullValueObject.create()
            continue
          }
          let value = this.getCellValueObject(cell as NonNullable<Cell>)
          if (r === startRow && c === startColumn) {
            const pattern = this.getCellPattern(patternUnit, patternSheet, r, c)
            if (pattern && value.isNumber())
              value = NumberValueObject.create(Number(value.getValue()), pattern)
          }
          row[c - startColumn] = value
        }
      }
    } finally {
      patternsInBuild = null
    }
    const array = ArrayValueObject.create({
      calculateValueList: rows as never,
      rowCount: rows.length,
      columnCount: rows[0]?.length || 0,
      unitId,
      sheetId,
      row: startRow,
      column: startColumn,
    })
    if (useCache) {
      cache.set(key, array)
      budget.add(key, rowSize * columnSize)
    }
    return array
  }

  const clear = function (this: RangeCache): void {
    budget.reset()
    originalClear.call(this)
  }

  proto.getCellData = getCellData
  proto._getPatternByCell = patternByCell
  proto.toArrayValueObject = toArrayValueObject
  cache.clear = clear
  return {
    dispose() {
      if (proto.getCellData === getCellData) proto.getCellData = originalGetCellData
      if (proto._getPatternByCell === patternByCell) proto._getPatternByCell = originalPattern
      if (proto.toArrayValueObject === toArrayValueObject)
        proto.toArrayValueObject = originalToArray
      if (cache.clear === clear) cache.clear = originalClear
    },
  }
}
