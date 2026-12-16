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
import { CellValueType, isNullCell, isTextFormat, ObjectMatrix } from '@univerjs/core'
import {
  ArrayValueObject,
  BaseReferenceObject,
  ErrorType,
  ErrorValueObject,
  ERROR_TYPE_SET,
  FORMULA_REF_TO_ARRAY_CACHE,
  IFunctionService,
  NullValueObject,
  NumberValueObject,
  type BaseValueObject,
} from '@univerjs/engine-formula'

import type { UniverRuntime } from './univer-state'

type Cell =
  | { s?: unknown; interceptorStyle?: unknown; t?: unknown; v?: unknown; p?: unknown }
  | null
  | undefined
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
  isError(): boolean
  isString(): boolean
  isBoolean(): boolean
  isNull(): boolean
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

/**
 * Reads one reference's cells the way BaseReferenceObject.getCellData does,
 * with the sheet's cell stores found once. Null for a reference the stock
 * reads must answer: a missing sheet or a reference off the grid. Callers
 * keep reference types with an iterator of their own
 * (MultiAreaReferenceObject) on the stock reads.
 */
function cellReader(ref: ReferenceReads): ((row: number, column: number) => Cell) | null {
  const { startRow, startColumn } = ref.getRangePosition()
  if (ref._checkIfWorksheetMiss() || startRow < 0 || startColumn < 0) return null
  const unitId = ref.getUnitId()
  const sheetId = ref.getSheetId()
  const sheet = ref.getCurrentActiveSheetData()?.cellData
  const runtime = ref.getCurrentRuntimeSheetData()
  const runtimeArray = ref.getCurrentRuntimeActiveArrayFormulaCellData()
  const arrayCells = ref.getCurrentActiveArrayFormulaCellData()
  let hasFeatures = false
  for (const data of Object.values(ref._runtimeFeatureCellData ?? {})) {
    if (data?.[unitId]?.[sheetId] != null) hasFeatures = true
  }
  return (r, c) => {
    let cell: Cell = runtime?.getValue(r, c) || runtimeArray?.getValue(r, c)
    if (!cell && hasFeatures) cell = ref.getRuntimeFeatureCellValue(r, c)
    if (!cell) {
      // a cell under an array formula: the stock lookup decides which value shows
      cell = arrayCells?.getValue(r, c) ? ref.getCellData(r, c) : sheet?.getValue(r, c)
    }
    return cell
  }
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
    const read = cellReader(this)
    // a missing sheet or a reference off the grid: the stock build answers with its error
    if (!read) return originalToArray.call(this, useCache)
    const patternUnit = (this._forcedUnitId || this._defaultUnitId) as string
    const patternSheet = (this._forcedSheetId || this._defaultSheetId) as string

    const rows: unknown[][] = new Array(rowSize)
    patternsInBuild = new Map()
    try {
      for (let r = startRow; r <= endRow; r++) {
        const row: unknown[] = new Array(columnSize)
        rows[r - startRow] = row
        for (let c = startColumn; c <= endColumn; c++) {
          const cell = read(r, c)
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

/**
 * SUM, COUNT and AVERAGE over a plain range, without the range's array of
 * value objects. A running total over 7,000 rows otherwise builds 24.5
 * million value objects and as many intermediate sums, and a third of the
 * recalculation is garbage collection.
 *
 * The functions take their range arguments as references here; each becomes a
 * stand-in whose sum() and count() fold the cells as ArrayValueObject's do,
 * so the functions' own calculate runs unchanged: argument order, error
 * precedence, and the order and rounding of every addition (Univer's plus
 * falls back to decimal arithmetic past the safe integers) stay Univer's.
 * Anything the fold cannot classify exactly goes back to the stock array.
 */
const FOLDED_FUNCTIONS = ['SUM', 'COUNT', 'AVERAGE'] as const

/** the fold of one range, as ArrayValueObject.sum() and .count() answer */
interface RangeFold {
  sum: BaseValueObject
  count: number
}

/** a cell's part in the fold: its number, an error, nothing, or "use the stock array" */
const ABORT = Symbol('abort')
type CellPart = number | BaseValueObject | null | typeof ABORT

function cellPart(ref: ReferenceReads, cell: Cell): CellPart {
  if (isNullCell(cell as Parameters<typeof isNullCell>[0])) return null
  const data = cell as NonNullable<Cell>
  if (data.p == null) {
    const value = data.v
    if (typeof value === 'number' && (data.t === CellValueType.NUMBER || data.t == null)) {
      if (!Number.isFinite(value)) return ErrorValueObject.create(ErrorType.NUM)
      if (data.t === CellValueType.NUMBER && isTextFormat(ref._getPatternByCell(data))) return null
      return value
    }
    if (
      typeof value === 'string' &&
      (data.t === CellValueType.STRING || data.t === CellValueType.FORCE_STRING) &&
      !ERROR_TYPE_SET.has(value as ErrorType)
    )
      return null
  }
  const object = ref.getCellValueObject(data)
  if (object.isError()) return object as unknown as BaseValueObject
  if (object.isNumber()) return Number(object.getValue())
  if (object.isString() || object.isBoolean() || object.isNull()) return null
  // an array literal held as text: the stock sum answers for it
  return ABORT
}

/** NumberValueObject.plusBy for two finite numbers: a number, or the error it answers */
function plusExact(a: number, b: number): number | BaseValueObject {
  const sum = a + b
  if (Number.isSafeInteger(sum)) return sum
  const result = NumberValueObject.create(a).plusBy(b) as unknown as BaseValueObject
  return result.isError() ? result : Number(result.getValue())
}

function foldRange(ref: ReferenceReads): RangeFold | null {
  const { startRow, endRow, startColumn, endColumn } = ref.getRangePosition()
  if (endRow < startRow || endColumn < startColumn) return null
  const read = cellReader(ref)
  if (!read) return null
  let total = 0
  // ArrayValueObject.sum: the first error cell ends it; an overflow turns the
  // running total into #NUM!, and adding to an error gives #VALUE!
  let sumError: BaseValueObject | null = null
  let totalError: BaseValueObject | null = null
  let count = 0
  const outer = patternsInBuild
  patternsInBuild ??= new Map()
  try {
    for (let r = startRow; r <= endRow; r++) {
      for (let c = startColumn; c <= endColumn; c++) {
        const part = cellPart(ref, read(r, c))
        if (part === null) continue
        if (part === ABORT) return null
        if (typeof part !== 'number') {
          sumError ??= part
          continue
        }
        count++
        if (sumError) continue
        if (totalError) {
          totalError = ErrorValueObject.create(ErrorType.VALUE) as unknown as BaseValueObject
          continue
        }
        const next = plusExact(total, part)
        if (typeof next === 'number') total = next
        else totalError = next
      }
    }
  } finally {
    patternsInBuild = outer
  }
  return {
    sum: sumError ?? totalError ?? (NumberValueObject.create(total) as unknown as BaseValueObject),
    count,
  }
}

/** what SUM, COUNT and AVERAGE ask of an array argument, answered from a fold */
class FoldedRange {
  constructor(private readonly fold: RangeFold) {}
  isArray(): boolean {
    return true
  }
  isReferenceObject(): boolean {
    return false
  }
  isError(): boolean {
    return false
  }
  isString(): boolean {
    return false
  }
  isBoolean(): boolean {
    return false
  }
  isNull(): boolean {
    return false
  }
  sum(): BaseValueObject {
    return this.fold.sum
  }
  count(): BaseValueObject {
    return NumberValueObject.create(this.fold.count) as unknown as BaseValueObject
  }
}

interface FoldableExecutor {
  needsReferenceObject: boolean
  calculate(...variants: unknown[]): unknown
}

export function installRangeAggregateFastPath(runtime: UniverRuntime): { dispose(): void } {
  const proto = BaseReferenceObject.prototype as unknown as ReferenceReads
  if (REQUIRED.some((name) => typeof proto[name] !== 'function')) return { dispose() {} }
  const baseIterator = proto.iterator
  const toArgument = (variant: unknown): unknown => {
    const ref = variant as ReferenceReads & { isReferenceObject?: () => boolean }
    if (typeof ref?.isReferenceObject !== 'function' || !ref.isReferenceObject()) return variant
    const fold = ref.iterator === baseIterator ? foldRange(ref) : null
    return fold ? new FoldedRange(fold) : ref.toArrayValueObject()
  }
  let functionService: IFunctionService
  try {
    functionService = runtime.univer.__getInjector().get(IFunctionService)
  } catch {
    return { dispose() {} }
  }
  const restore: (() => void)[] = []
  for (const name of FOLDED_FUNCTIONS) {
    const executor = functionService.getExecutor(name) as unknown as FoldableExecutor | undefined
    // a replaced or reference-taking implementation keeps its own reads
    if (!executor || executor.needsReferenceObject !== false) continue
    if (typeof executor.calculate !== 'function') continue
    const original = executor.calculate
    const own = Object.prototype.hasOwnProperty.call(executor, 'calculate')
    const calculate = function (this: unknown, ...variants: unknown[]): unknown {
      return original.apply(this, variants.map(toArgument))
    }
    executor.needsReferenceObject = true
    executor.calculate = calculate
    restore.push(() => {
      if (executor.calculate !== calculate) return
      executor.needsReferenceObject = false
      if (own) executor.calculate = original
      else delete (executor as Partial<FoldableExecutor>).calculate
    })
  }
  return {
    dispose() {
      for (const undo of restore) undo()
    },
  }
}
