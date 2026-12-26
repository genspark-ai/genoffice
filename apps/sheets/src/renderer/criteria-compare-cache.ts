/**
 * COUNTIF/SUMIFS-family criteria compares reuse the inverted-index cache
 * once a column has been compared before. The cached '=' fast path
 * materializes only exact-key matches, and the number-sensitive repair pass
 * (filterSameValueObjectResult) maps only materialized slots — so a criteria
 * Univer coerced to a number ("2026-06" → date serial 46174) matches nothing
 * on a text column from the second evaluation on: the first SUMIFS in a
 * budget sheet is right and every later one is 0. Force the dense compare
 * path whenever a non-string '=' criteria meets a column whose cache holds
 * string keys; same-type compares keep the cache fast path.
 *
 * The cache also mixes up values, so a repeated compare can differ from the
 * first one: a zero counts as empty and an empty text as 0, the text "5" shares
 * the key of 5, and '=' leaves out the errors. With 0 in A1, only the first of
 * two formulas like IF(A1="","",A1*2) was right. A single cell doesn't need the
 * cache at all, and in a range, the cells it can't tell apart are compared again.
 */
import {
  ArrayValueObject,
  CELL_INVERTED_INDEX_CACHE,
  ERROR_TYPE_SET,
} from '@univerjs/engine-formula'

type BatchOperatorValue = (
  this: SheetArrayLike,
  valueObject: CriteriaLike,
  column: number,
  result: (unknown[] | undefined)[],
  batchOperatorType: unknown,
  operator?: string,
  isCaseSensitive?: boolean,
) => void

interface CriteriaLike {
  isString?(): boolean
  isError?(): boolean
  isNumber?(): boolean
  getValue?(): unknown
}

interface CellLike extends CriteriaLike {
  compare(criteria: CriteriaLike, operator: string, isCaseSensitive?: boolean): unknown
}

interface SheetArrayLike {
  getUnitId(): string
  getSheetId(): string
  getCurrentColumn(): number
  getCurrentRow(): number
  getRowCount(): number
  getValueOrDefault(row: number, column: number): CellLike | null | undefined
}

interface InvertedIndexCacheLike {
  canUseCache(
    unitId: string,
    sheetId: string,
    column: number,
    startRow: number,
    endRow: number,
  ): { rowsInCache: unknown[]; rowsNotInCache: unknown[] }
  getCellValuePositions(
    unitId: string,
    sheetId: string,
    column: number,
  ): ReadonlyMap<unknown, unknown> | null | undefined
}

/// Keys are only ever added to a column's cache map (clear() replaces the
/// map object), so a verdict memoized by map identity stays valid until the
/// key count changes — a filled-down COUNTIF over an all-number column must
/// not rescan every distinct key per cell.
const keyKinds = new WeakMap<object, { size: number; strings: boolean; errors: boolean }>()

function cachedKeyKinds(
  cache: InvertedIndexCacheLike,
  array: SheetArrayLike,
  column: number,
): { strings: boolean; errors: boolean } {
  const keyed = cache.getCellValuePositions(
    array.getUnitId(),
    array.getSheetId(),
    column + array.getCurrentColumn(),
  )
  if (!keyed) return { strings: false, errors: false }
  const memo = keyKinds.get(keyed)
  if (memo && memo.size === keyed.size) return memo
  const errorLiterals = ERROR_TYPE_SET as ReadonlySet<string>
  const kinds = { size: keyed.size, strings: false, errors: false }
  for (const key of keyed.keys()) {
    if (typeof key !== 'string') continue
    // Error literals are stored in lower case like every string.
    if (errorLiterals.has(key.toUpperCase())) kinds.errors = true
    else kinds.strings = true
    if (kinds.strings && kinds.errors) break
  }
  keyKinds.set(keyed, kinds)
  return kinds
}

/// Whether a repeated compare has to read the cells instead of the cache.
function needsCells(
  cache: InvertedIndexCacheLike,
  array: SheetArrayLike,
  column: number,
  criteria: CriteriaLike,
  operator: string,
): boolean {
  if (array.getRowCount() === 1 || criteria.isError?.()) return true
  const kinds = cachedKeyKinds(cache, array, column)
  if (kinds.errors) return true
  if (operator !== '=' || criteria.isString?.()) return false
  // a blank cell is also equal to FALSE
  return kinds.strings || !criteria.isNumber?.()
}

/// A text that shares its cache key with a number ("5") or with the blank cells ("").
const isNumberLikeText = (value: CriteriaLike): boolean =>
  value.isString?.() === true && !Number.isNaN(Number(value.getValue?.()))

export function installCriteriaCompareCacheFix(): { dispose(): void } {
  const proto = ArrayValueObject.prototype as unknown as Record<
    '_batchOperatorValue',
    BatchOperatorValue | undefined
  >
  const original = proto._batchOperatorValue
  // Renamed upstream: degrade to stock behavior — repeat compares on mixed
  // columns would regress again, but nothing crashes.
  if (typeof original !== 'function') return { dispose() {} }
  const cache = CELL_INVERTED_INDEX_CACHE as unknown as InvertedIndexCacheLike
  const patched: BatchOperatorValue = function (
    valueObject,
    column,
    result,
    batchOperatorType,
    operator,
    isCaseSensitive,
  ) {
    const compare = (): void =>
      original.call(this, valueObject, column, result, batchOperatorType, operator, isCaseSensitive)
    if (!operator || !valueObject) return compare()
    if (needsCells(cache, this, column, valueObject, operator)) {
      const canUseCache = cache.canUseCache
      cache.canUseCache = () => ({ rowsInCache: [], rowsNotInCache: [] })
      try {
        return compare()
      } finally {
        cache.canUseCache = canUseCache
      }
    }
    const firstRow = this.getCurrentRow()
    const { rowsInCache } = cache.canUseCache(
      this.getUnitId(),
      this.getSheetId(),
      column + this.getCurrentColumn(),
      firstRow,
      firstRow + this.getRowCount() - 1,
    )
    compare()
    if (rowsInCache.length === 0) return
    // For '=', the cache returns every cell that can match. Only for a plain text, all of them do.
    const matchesUnsure =
      operator === '=' && (!valueObject.isString?.() || isNumberLikeText(valueObject))
    result.forEach((cells, row) => {
      if (cells?.[column] === undefined) return
      const cell = this.getValueOrDefault(row, column)
      if (cell && !cell.isError?.() && (matchesUnsure || isNumberLikeText(cell)))
        cells[column] = cell.compare(valueObject, operator, isCaseSensitive)
    })
  }
  proto._batchOperatorValue = patched
  return {
    dispose() {
      if (proto._batchOperatorValue === patched) proto._batchOperatorValue = original
    },
  }
}
