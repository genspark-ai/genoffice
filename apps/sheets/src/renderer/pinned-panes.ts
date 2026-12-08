import type { IRange } from '@univerjs/core'

import type { LazyWorkbookState } from './univer-state'

/// The rows and columns a streamed sheet keeps on screen while the main pane
/// scrolls, so they must stay loaded: the sheet's freeze (rows and columns
/// from the first one), or the panes of a View ▸ Split, whose top and left
/// panes show a block of rows and columns that can start anywhere.
export interface PinnedPanes {
  readonly frozenRows: number
  readonly frozenColumns: number
  /// the first pinned row and column; a freeze starts at 0
  readonly firstRow?: number
  readonly firstColumn?: number
  /// the panes are a split's, not the sheet's freeze
  readonly split?: boolean
}

/** a band of lines, both ends included */
export type Band = readonly [first: number, last: number]

/** the pinned rows, or null */
export function pinnedRowBand(panes: PinnedPanes | null | undefined): Band | null {
  if (!panes || panes.frozenRows <= 0) return null
  const first = Math.max(0, panes.firstRow ?? 0)
  return [first, first + panes.frozenRows - 1]
}

/** the pinned columns, or null */
export function pinnedColumnBand(panes: PinnedPanes | null | undefined): Band | null {
  if (!panes || panes.frozenColumns <= 0) return null
  const first = Math.max(0, panes.firstColumn ?? 0)
  return [first, first + panes.frozenColumns - 1]
}

/**
 * The panes a split draws as Univer's freeze: the frozen block is the
 * `ySplit` rows before `startRow` (the `xSplit` columns before `startColumn`).
 */
export function panesOfFreeze(freeze: {
  startRow?: number
  startColumn?: number
  ySplit?: number
  xSplit?: number
}): PinnedPanes {
  const rows = Math.max(0, freeze.ySplit ?? 0)
  const columns = Math.max(0, freeze.xSplit ?? 0)
  return {
    frozenRows: rows,
    frozenColumns: columns,
    firstRow: rows > 0 ? Math.max(0, (freeze.startRow ?? rows) - rows) : 0,
    firstColumn: columns > 0 ? Math.max(0, (freeze.startColumn ?? columns) - columns) : 0,
    split: true,
  }
}

/** `from..to` without `band`: up to two pieces */
function outside(from: number, to: number, band: Band | null): Band[] {
  if (!band || band[1] < from || band[0] > to) return [[from, to]]
  const pieces: Band[] = []
  if (band[0] > from) pieces.push([from, band[0] - 1])
  if (band[1] < to) pieces.push([band[1] + 1, to])
  return pieces
}

/**
 * The parts of `range` a window move may clear: neither in a pinned row nor
 * in a pinned column, since those stay on screen while the window moves.
 */
export function unpinnedParts(range: IRange, panes: PinnedPanes | null | undefined): IRange[] {
  const rows = outside(range.startRow, range.endRow, pinnedRowBand(panes))
  const columns = outside(range.startColumn, range.endColumn, pinnedColumnBand(panes))
  return rows.flatMap(([startRow, endRow]) =>
    columns.map(([startColumn, endColumn]) => ({
      ...range,
      startRow,
      endRow,
      startColumn,
      endColumn,
    })),
  )
}

/**
 * Whether a viewport window `from..to` already loads a pinned band. A band
 * from the first line is loaded by any window reaching into it, as the window
 * always has (the top of the sheet loads first); a split's band elsewhere
 * must lie within the window.
 */
export function windowLoadsBand(band: Band, from: number, to: number): boolean {
  return band[0] === 0 ? from <= band[1] : band[0] >= from && band[1] <= to
}

/// The most pinned lines a strip fetch reads: a freeze's few header lines,
/// or a split's pane, which is at most a window across.
export function pinnedStripLimit(panes: PinnedPanes | null | undefined): number {
  return panes?.split ? 240 : 8
}

/// The split panes of each streamed workbook's sheets, by Univer sheet id.
/// Kept beside the workbook state, not in the file model: a split is a view
/// and never becomes the sheet's freeze.
const splitPanes = new WeakMap<LazyWorkbookState, Map<string, PinnedPanes>>()

/** records (or, with null, clears) the split panes a sheet shows */
export function setSplitPanes(
  state: LazyWorkbookState,
  sheetId: string,
  panes: PinnedPanes | null,
): void {
  let bySheet = splitPanes.get(state)
  if (!panes) {
    bySheet?.delete(sheetId)
    return
  }
  if (!bySheet) splitPanes.set(state, (bySheet = new Map()))
  bySheet.set(sheetId, panes)
}

/**
 * What a sheet keeps on screen: its split panes while split (the split takes
 * the freeze's place on screen), otherwise its freeze.
 */
export function pinnedPanes(
  state: LazyWorkbookState,
  sheetId: string,
  sheet: { readonly freeze: { frozenRows: number; frozenColumns: number } | null },
): PinnedPanes | null {
  return splitPanes.get(state)?.get(sheetId) ?? sheet.freeze
}
