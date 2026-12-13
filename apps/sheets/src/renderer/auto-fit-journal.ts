/**
 * Auto-fitted row heights in the save request (genspark-ai/genoffice#3174).
 *
 * Auto-fit (double-click a row border, "Fit to content") turns the row's auto
 * height on; Univer then computes the height lazily, at render, onto the row's
 * `ah`, and nothing records it. The journal kept only the "auto height on"
 * reset, with no height, so the row reopened at the default.
 *
 * The tracker remembers the rows the user auto-fitted this session (shifted
 * with inserted, removed and moved rows). Each save request is given their
 * current height (fittedHeightOps), saved as Excel stores an auto-fitted row:
 * `ht` without `customHeight` (`auto: true`), which the loader reads back as an
 * auto-sized row with a cached height. The ops go into the request being built
 * and never into the journal, so repeated saves (recovery saves, a cancelled
 * Save As, a failed save) do not grow it. Turning auto height off again for such
 * a row (undo) restores its explicit height through the journal, once.
 */

export interface RowSizeOp {
  readonly kind: 'set-row-size'
  readonly start: number
  readonly end: number
  /** points; null = the sheet default */
  readonly size: number | null
  /** an auto-fitted height: written as `ht` without `customHeight` */
  readonly auto?: true
}

/** Excel's tallest row, in points: a taller fitted row is saved at this height */
export const MAX_ROW_HEIGHT_PT = 409.5

/** the row shifts the journal records for inserted, removed and moved rows */
export type RowShiftOp =
  | { readonly kind: 'insert-rows' | 'remove-rows'; readonly index: number; readonly count: number }
  | {
      readonly kind: 'move-rows'
      readonly index: number
      readonly count: number
      readonly before: number
    }

export class AutoFitTracker {
  /** sheet id → rows auto-fitted by the user, not yet turned back off */
  private readonly rows = new Map<string, Set<number>>()

  private setFor(sheetId: string): Set<number> {
    let set = this.rows.get(sheetId)
    if (!set) {
      set = new Set()
      this.rows.set(sheetId, set)
    }
    return set
  }

  /** the user turned auto height on for these rows */
  fitted(sheetId: string, rows: Iterable<number>): void {
    const set = this.setFor(sheetId)
    for (const row of rows) set.add(row)
  }

  /**
   * Auto height turned off for these rows (undo of an auto-fit, or an explicit
   * height): for the ones that had been auto-fitted, the op restoring their
   * explicit height, read by `explicitHeight` (points; null when none).
   */
  unfitted(
    sheetId: string,
    rows: Iterable<number>,
    explicitHeight: (row: number) => number | null,
  ): RowSizeOp[] {
    const set = this.rows.get(sheetId)
    if (!set) return []
    const ops: RowSizeOp[] = []
    for (const row of rows) {
      if (!set.delete(row)) continue
      ops.push({ kind: 'set-row-size', start: row, end: row, size: explicitHeight(row) })
    }
    return ops
  }

  /** keep the tracked rows on their content when rows are inserted, removed or moved */
  applyStructuralOp(sheetId: string, op: RowShiftOp | { readonly kind: string }): void {
    const set = this.rows.get(sheetId)
    if (!set || set.size === 0) return
    const shift = op as RowShiftOp
    if (shift.kind !== 'insert-rows' && shift.kind !== 'remove-rows' && shift.kind !== 'move-rows')
      return
    const next = new Set<number>()
    for (const row of set) {
      const moved = shiftRow(row, shift)
      if (moved !== null) next.add(moved)
    }
    this.rows.set(sheetId, next)
  }

  /**
   * The save request's ops for the auto-fitted rows still in auto mode: their
   * computed height (row data `ia` auto flag, `ah` pixels), clamped to Excel's
   * tallest row, with adjacent rows of the same height merged into one run. A
   * row whose height was never computed (never rendered) is left as saved.
   */
  fittedHeightOps(
    readRow: (sheetId: string, row: number) => unknown,
    toPoints: (pixels: number) => number,
  ): Array<RowSizeOp & { readonly sheetId: string }> {
    const out: Array<RowSizeOp & { readonly sheetId: string }> = []
    for (const [sheetId, rows] of this.rows) {
      let run: { start: number; end: number; size: number } | null = null
      const flush = () => {
        if (run) out.push({ sheetId, kind: 'set-row-size', ...run, auto: true })
        run = null
      }
      for (const row of [...rows].sort((a, b) => a - b)) {
        const data = readRow(sheetId, row) as { ia?: unknown; ah?: unknown } | null | undefined
        const ah = data?.ah
        if (data?.ia !== 1 || typeof ah !== 'number' || !(ah > 0)) {
          flush()
          continue
        }
        const size = Math.min(toPoints(ah), MAX_ROW_HEIGHT_PT)
        if (run && run.end === row - 1 && run.size === size) run.end = row
        else {
          flush()
          run = { start: row, end: row, size }
        }
      }
      flush()
    }
    return out
  }

  /** a reloaded or replaced workbook starts clean */
  clear(): void {
    this.rows.clear()
  }
}

/** where `row` lands after `op`; null when the row was removed */
export function shiftRow(row: number, op: RowShiftOp): number | null {
  if (op.kind === 'insert-rows') return row >= op.index ? row + op.count : row
  if (op.kind === 'remove-rows') {
    if (row < op.index) return row
    return row < op.index + op.count ? null : row - op.count
  }
  if (op.kind !== 'move-rows') return row
  // move-rows: the block [index, index + count) goes in front of `before`
  const { index, count, before } = op
  const end = index + count
  if (row >= index && row < end)
    return before > index ? row + (before - end) : row - (index - before)
  if (before > index && row >= end && row < before) return row - count
  if (before < index && row >= before && row < index) return row + count
  return row
}

/// one tracker per loaded workbook state: a reload starts clean
const trackers = new WeakMap<object, AutoFitTracker>()

export function autoFitTrackerFor(state: object): AutoFitTracker {
  let tracker = trackers.get(state)
  if (!tracker) {
    tracker = new AutoFitTracker()
    trackers.set(state, tracker)
  }
  return tracker
}

/** points for a row height in pixels, as the journal stores row sizes */
export const rowPixelsToPoints = (pixels: number): number => Math.round(pixels * 0.75 * 100) / 100
