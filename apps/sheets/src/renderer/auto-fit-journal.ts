/**
 * Auto-fitted row heights in the save journal (genspark-ai/genoffice#3174).
 *
 * Auto-fit (double-click a row border, "Fit to content") turns the row's auto
 * height on, then Univer computes the height in a second, derived mutation
 * (`set-worksheet-row-auto-height`) that the journal does not record, since it
 * also fires for every ordinary edit. The file therefore kept only the
 * "auto height on" reset, with no height, and the row reopened at the default.
 *
 * The tracker remembers the rows the user auto-fitted this session. Univer
 * computes their height lazily, at render, onto the row's `ah`; at save the
 * tracker reads it back (currentHeights) and it is saved as Excel stores an
 * auto-fitted row: `ht` without `customHeight` (`auto: true`), which the loader
 * reads back as an auto-sized row with a cached height. Turning auto height off
 * again for such a row (undo) restores its explicit height.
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

  /**
   * Univer computed auto heights (pixels): the save ops for the rows the user
   * auto-fitted; heights computed for any other row are not the user's edit.
   */
  computed(
    sheetId: string,
    heights: ReadonlyArray<{ row: number; autoHeight?: number }>,
    toPoints: (pixels: number) => number,
  ): RowSizeOp[] {
    const set = this.rows.get(sheetId)
    if (!set) return []
    const ops: RowSizeOp[] = []
    for (const { row, autoHeight } of heights) {
      if (!set.has(row) || typeof autoHeight !== 'number' || !(autoHeight > 0)) continue
      ops.push({
        kind: 'set-row-size',
        start: row,
        end: row,
        size: toPoints(autoHeight),
        auto: true,
      })
    }
    return ops
  }

  /**
   * At save: the computed height of every auto-fitted row still in auto mode,
   * read from its row data (`ia` auto flag, `ah` computed height in pixels).
   * A row whose height was never computed (never rendered) is left as saved.
   */
  currentHeights(
    readRow: (sheetId: string, row: number) => unknown,
    toPoints: (pixels: number) => number,
  ): Array<{ sheetId: string; op: RowSizeOp }> {
    const out: Array<{ sheetId: string; op: RowSizeOp }> = []
    for (const [sheetId, rows] of this.rows) {
      for (const row of rows) {
        const data = readRow(sheetId, row) as { ia?: unknown; ah?: unknown } | null | undefined
        const auto = data?.ia
        const ah = data?.ah
        if (auto !== 1 || typeof ah !== 'number' || !(ah > 0)) continue
        out.push({
          sheetId,
          op: { kind: 'set-row-size', start: row, end: row, size: toPoints(ah), auto: true },
        })
      }
    }
    return out
  }

  /** a reloaded or replaced workbook starts clean */
  clear(): void {
    this.rows.clear()
  }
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

export const ROW_AUTO_HEIGHT_MUTATION = 'sheet.mutation.set-worksheet-row-auto-height'
