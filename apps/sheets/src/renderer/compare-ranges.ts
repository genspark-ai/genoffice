/**
 * Display-text comparison of two cell ranges for WPS-style data comparison
 * (genoffice#3556): highlight duplicate values and find rows that exist in
 * one range but not the other.
 *
 * Keys follow Excel's duplicateValues semantics (cf-duplicate-key.ts):
 * numbers fold to 15 significant digits, booleans to TRUE/FALSE, rich text
 * uses its dataStream, and text compares case-insensitively by default.
 */
import { BooleanNumber, CellValueType, type ICellData } from '@univerjs/core'

function generalNumberText(value: number): string {
  if (!Number.isFinite(value)) return String(value)
  return String(Number(value.toPrecision(15)))
}

/** Display key of one cell, or null for a blank cell. */
export function compareDisplayKey(
  cell: ICellData | null | undefined,
  caseSensitive = false,
): string | null {
  if (!cell) return null
  let value: unknown = cell.v
  if (value === null || value === undefined || value === '') {
    const stream = cell.p?.body?.dataStream?.replace(/\r\n$/, '')
    if (!stream) return null
    value = stream
  }
  let text: string
  if (cell.t === CellValueType.BOOLEAN) {
    text = cell.v === BooleanNumber.TRUE || cell.v === true ? 'TRUE' : 'FALSE'
  } else if (typeof value === 'number') {
    text = generalNumberText(value)
  } else if (typeof value === 'boolean') {
    text = value ? 'TRUE' : 'FALSE'
  } else {
    text = String(value).trim()
    if (text === '') return null
  }
  return caseSensitive ? text : text.toUpperCase()
}

/** Key of one row across the compared columns; null when the whole row is blank. */
export function compareRowKey(
  cells: readonly (ICellData | null | undefined)[],
  caseSensitive = false,
): string | null {
  const parts = cells.map((cell) => compareDisplayKey(cell, caseSensitive))
  return parts.every((part) => part === null) ? null : parts.join('\u0000')
}

export interface RangeComparison {
  /** 0-based row offsets whose key is absent from the other range */
  onlyInA: number[]
  onlyInB: number[]
  /** 0-based row offsets whose key appears in the other range */
  commonA: number[]
  commonB: number[]
  /** distinct keys present in each range (blank rows skipped) */
  keysA: Set<string>
  keysB: Set<string>
  keyA: Array<string | null>
  keyB: Array<string | null>
}

/**
 * Compare two rectangular cell matrices row by row. `skipRows` skips the
 * leading header rows (their offsets stay out of the result arrays).
 */
export function compareRangeMatrices(
  a: readonly (readonly (ICellData | null | undefined)[])[],
  b: readonly (readonly (ICellData | null | undefined)[])[],
  options: { caseSensitive?: boolean; skipRows?: number } = {},
): RangeComparison {
  const caseSensitive = options.caseSensitive ?? false
  const skipRows = options.skipRows ?? 0
  const keyA = a.map((row) => compareRowKey(row, caseSensitive))
  const keyB = b.map((row) => compareRowKey(row, caseSensitive))
  const keysA = new Set<string>()
  const keysB = new Set<string>()
  const onlyInA: number[] = []
  const onlyInB: number[] = []
  const commonA: number[] = []
  const commonB: number[] = []
  keyA.forEach((key, i) => {
    if (i >= skipRows && key !== null) keysA.add(key)
  })
  keyB.forEach((key, i) => {
    if (i >= skipRows && key !== null) keysB.add(key)
  })
  keyA.forEach((key, i) => {
    if (i < skipRows || key === null) return
    ;(keysB.has(key) ? commonA : onlyInA).push(i)
  })
  keyB.forEach((key, i) => {
    if (i < skipRows || key === null) return
    ;(keysA.has(key) ? commonB : onlyInB).push(i)
  })
  return { onlyInA, onlyInB, commonA, commonB, keysA, keysB, keyA, keyB }
}

export interface RangeRowSpan {
  /** worksheet id: rows on different sheets never collide even at the same row number */
  sheetId: string
  startRow: number
  rows: number
  /** leading header rows to leave untouched */
  skipRows?: number
}

export interface CompareVisibility {
  /** offsets within range A / B to hide */
  hideA: number[]
  hideB: number[]
  /** offsets within range A / B to show (clears previously hidden rows) */
  showA: number[]
  showB: number[]
}

/**
 * Exact row visibility from a whole-row comparison, for hiding rows instead of
 * filtering on the first column alone (genoffice#3556): duplicate first-column
 * values with different remaining columns must not keep unrelated rows.
 *
 * On disjoint ranges each row follows its own keep set. Where the two ranges
 * share rows (side-by-side comparison), differences keep the union and matches
 * the intersection so the shared row has one unambiguous visibility.
 */
export function compareVisibility(
  a: RangeRowSpan,
  b: RangeRowSpan,
  result: RangeComparison,
  mode: 'filterDiff' | 'filterCommon',
): CompareVisibility {
  const keepA = new Set(mode === 'filterDiff' ? result.onlyInA : result.commonA)
  const keepB = new Set(mode === 'filterDiff' ? result.onlyInB : result.commonB)
  const keyOf = (r: RangeRowSpan, row: number) => `${r.sheetId}:${row}`
  const sameSheet = a.sheetId === b.sheetId
  const shared = new Set<number>()
  if (sameSheet && a.startRow < b.startRow + b.rows && b.startRow < a.startRow + a.rows) {
    for (let i = 0; i < a.rows; i++) {
      const j = a.startRow + i - b.startRow
      if (b.startRow <= a.startRow + i && j >= 0 && j < b.rows) shared.add(i)
    }
  }
  const hidden = new Set<string>()
  const shown = new Set<string>()
  for (let i = a.skipRows ?? 0; i < a.rows; i++) {
    const row = a.startRow + i
    const keep = shared.has(i)
      ? mode === 'filterDiff'
        ? keepA.has(i) || keepB.has(row - b.startRow)
        : keepA.has(i) && keepB.has(row - b.startRow)
      : keepA.has(i)
    ;(keep ? shown : hidden).add(keyOf(a, row))
  }
  for (let i = b.skipRows ?? 0; i < b.rows; i++) {
    const row = b.startRow + i
    const k = keyOf(b, row)
    if (hidden.has(k) || shown.has(k)) continue // A already decided this shared row
    ;(keepB.has(i) ? shown : hidden).add(k)
  }
  const pick = (r: RangeRowSpan, set: Set<string>): number[] => {
    const out: number[] = []
    for (let i = r.skipRows ?? 0; i < r.rows; i++)
      if (set.has(keyOf(r, r.startRow + i))) out.push(i)
    return out
  }
  return {
    hideA: pick(a, hidden),
    hideB: pick(b, hidden),
    showA: pick(a, shown),
    showB: pick(b, shown),
  }
}
