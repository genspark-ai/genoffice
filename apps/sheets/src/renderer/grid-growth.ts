import { IRenderManagerService } from '@univerjs/engine-render'
import { SheetSkeletonManagerService } from '@univerjs/sheets-ui'

import type { UniverRuntime } from './univer-state'

/// Grows a worksheet's grid as the viewport approaches its edge.
///
/// The grid a sheet is created with is sized to its data (see
/// MINIMUM_SHEET_COLUMN_COUNT / MINIMUM_SHEET_ROW_COUNT in univer-sync), so a
/// blank workbook stops being scrollable a few columns past the last cell. This
/// grows it while the user works instead, the way Excel does: scrolling right
/// keeps revealing columns, because reaching the edge extends the grid before
/// the next scroll would have stopped at it.
///
/// The growth is a view concern only, so it must stay out of both histories:
/// it writes no journal entry and never reaches the snapshot, so the grid a
/// file declares on save is still the used range — the same split the engine
/// already makes for a <dimension> that runs to the last column (workbook.rs
/// declared_extent) — and it is dispatched as a mutation, so it pushes no undo
/// entry either. Scrolling is a view action: a pristine blank sheet that grew
/// past column F on a scroll must leave the Undo button disabled, or the first
/// Ctrl+Z after typing at AA1 shrinks the grid back instead of undoing the
/// edit.

/// Univer's last valid column and row index (0-based). The .xlsx grid caps at
/// 16384 x 1048576, so growth stops here rather than past it.
const LAST_COLUMN_INDEX = 16_383
const LAST_ROW_INDEX = 1_048_575

/// How close the viewport's first column/row gets to the edge before the grid
/// extends. The extension is only visible once the user reaches it, so a
/// viewport parked at the edge would otherwise sit against a dead border.
const COLUMN_LOOKAHEAD = 20
const ROW_LOOKAHEAD = 200

/// How much one extension adds. A column is a fraction of a screen wide and a
/// row is a couple of lines tall, so the axes need different steps to cover the
/// same distance.
const COLUMN_STEP = 26

/// How many shown columns / rows the grid keeps past the last one on screen.
/// The lookahead above counts from the first: a viewport wider than it (a
/// zoomed-out sheet, a wide window, Excel for Mac's denser 100%) would
/// otherwise show the grid's end with nothing past it.
const COLUMN_MARGIN = 6
const ROW_MARGIN = 50
const ROW_STEP = 200

/// How far past the grid a hidden run of rows is followed looking for rows that
/// show. Columns are followed to the last one (16384 checks at most); rows stop
/// here, so a sheet with every row past its data hidden costs a bounded walk.
const ROW_SCAN_LIMIT = 65_536

/// Polls (250 ms each) a settled viewport waits before it is scanned again.
const SETTLED_RECHECK_TICKS = 8

export interface GridEdge {
  /// first visible column and row, 0-based (Univer's own indices)
  readonly startColumn: number
  readonly startRow: number
  /// the grid's present size, in columns and rows
  readonly columnCount: number
  readonly rowCount: number
  /// whether a column / row shows. A hidden one takes no room on screen, so it
  /// is no lookahead at all: a file that hides G:Z inside the first 26 columns
  /// would otherwise end its grid at F, with nothing to scroll toward. Absent,
  /// every column and row counts as shown.
  readonly isColumnVisible?: (column: number) => boolean
  readonly isRowVisible?: (row: number) => boolean
  /// last column and row on screen, when known: the grid keeps a margin past them
  readonly endColumn?: number
  readonly endRow?: number
}

/** where the lookahead is counted from: the first line on screen, or later when the
 *  screen shows more lines than the lookahead and the grid must reach past its end */
function lookaheadFrom(start: number, end: number | undefined, lookahead: number, margin: number) {
  return end === undefined ? start : Math.max(start, end + margin - lookahead)
}

export interface GridGrowth {
  readonly columnCount: number
  readonly rowCount: number
}

/**
 * The grid size the viewport at `edge` needs, or null when it already has one.
 *
 * Growth is self-limiting: the caller's new size puts the viewport back outside
 * the lookahead, so a burst of scroll events extends the grid once rather than
 * once per event.
 */
export function nextGridGrowth(edge: GridEdge): GridGrowth | null {
  const columnCount = grownCount(
    lookaheadFrom(edge.startColumn, edge.endColumn, COLUMN_LOOKAHEAD, COLUMN_MARGIN),
    edge.columnCount,
    COLUMN_LOOKAHEAD,
    COLUMN_STEP,
    LAST_COLUMN_INDEX + 1,
    LAST_COLUMN_INDEX + 1,
    edge.isColumnVisible,
  )
  const rowCount = grownCount(
    lookaheadFrom(edge.startRow, edge.endRow, ROW_LOOKAHEAD, ROW_MARGIN),
    edge.rowCount,
    ROW_LOOKAHEAD,
    ROW_STEP,
    LAST_ROW_INDEX + 1,
    ROW_SCAN_LIMIT,
    edge.isRowVisible,
  )
  if (columnCount === edge.columnCount && rowCount === edge.rowCount) return null
  return { columnCount, rowCount }
}

/**
 * How many of the lines from `start` up to `count` show, counted only as far
 * as `limit`: the walk stops there, so a long grid costs one lookahead.
 */
export function visibleAhead(
  start: number,
  count: number,
  limit: number,
  isVisible?: (index: number) => boolean,
): number {
  if (!isVisible) return Math.max(0, Math.min(limit, count - start))
  let shown = 0
  for (let index = Math.max(0, start); index < count && shown < limit; index++) {
    if (isVisible(index)) shown++
  }
  return shown
}

/**
 * One axis: how far the grid must reach for the viewport to have its lookahead
 * of lines that actually show, in whole steps, up to the sheet's ceiling. A
 * hidden run past the edge can need several steps, taken at once: a sheet
 * opened with G:Z hidden has no further scroll event to take the next one.
 *
 * The scan for shown lines stops `maxScan` past the grid. A run hidden to the
 * very end (the "hide every unused column" look) has nothing past it to show,
 * so it leaves the grid as it is instead of growing it toward the ceiling.
 */
function grownCount(
  start: number,
  count: number,
  lookahead: number,
  step: number,
  ceiling: number,
  maxScan: number,
  isVisible: (index: number) => boolean = () => true,
): number {
  const scanEnd = Math.min(ceiling, count + maxScan)
  let shown = 0
  let lastShown = -1
  for (let index = Math.max(0, start); index < scanEnd && shown <= lookahead; index++) {
    if (!isVisible(index)) continue
    shown++
    lastShown = index
  }
  const needed = lastShown + 1
  if (needed <= count) return count
  return Math.min(ceiling, count + Math.ceil((needed - count) / step) * step)
}

interface ScrollCommandParams {
  readonly sheetViewStartColumn?: number
  readonly sheetViewStartRow?: number
}

interface SkeletonLike {
  readonly scrollX: number
  getColWidth(index: number): number
}

interface SkeletonManagerLike {
  getCurrentSkeleton(): SkeletonLike | null
  reCalculate(): void
}

interface RenderUnitLike {
  with<T>(token: unknown): T
}

interface InjectorLike {
  get<T>(token: unknown): T
}

/** Univer's scroll command: the one carrying the viewport's first row/column. */
const SET_SCROLL_COMMAND = 'sheet.operation.set-scroll'
const SET_ACTIVE_SHEET_OPERATION = 'sheet.operation.set-worksheet-active'

/**
 * Grows the active sheet's grid as its viewport nears the edge.
 *
 * The viewport arrives through Univer's scroll command rather than a scroll
 * service: SheetScrollManagerService is declared in @univerjs/sheets-ui but is
 * not registered in this build, so asking the injector for it throws. The
 * command is dispatched on every scroll — wheel, scrollbar, keyboard — and
 * carries sheetViewStartColumn/Row directly, so no pixel-to-index conversion
 * is needed.
 *
 * Two triggers, because neither alone covers everything:
 *   - the command subscription, which is the real signal
 *   - a slow poll, for a scroll the command path does not cover, and because
 *     the render unit only exists a moment after install
 *
 * The poll reads the viewport from the skeleton rather than the command stream,
 * so it can answer before any scroll command has arrived. Its early bail reads
 * the command stream's lastColumn to skip the width walk, which narrows the
 * poll: a scroll the command path genuinely misses now goes ungrown until a
 * later command moves lastColumn. The command fires on wheel, scrollbar and
 * keyboard alike, so that miss is rare.
 *
 * Returns a disposer.
 */
/** the last column and row the viewport shows, when the render unit can tell */
function visibleEnd(worksheet: unknown): { endColumn?: number; endRow?: number } {
  try {
    const range = (
      worksheet as { getVisibleRange?(): { endColumn: number; endRow: number } }
    ).getVisibleRange?.()
    return range ? { endColumn: range.endColumn, endRow: range.endRow } : {}
  } catch {
    // no render unit yet
    return {}
  }
}

export function installGridGrowth(runtime: UniverRuntime): () => void {
  let disposed = false
  // The render unit appears after install, so resolve it per use and cache only
  // once it resolves: a cached miss would pin the growth off forever.
  let skeletonManager: SkeletonManagerLike | null = null

  const currentSkeletonManager = (): SkeletonManagerLike | null => {
    if (skeletonManager) return skeletonManager
    try {
      const workbook = runtime.univerAPI.getActiveWorkbook()
      if (!workbook) return null
      const injector = (
        runtime.univer as unknown as { __getInjector(): InjectorLike }
      ).__getInjector()
      const render = injector
        .get<{ getRenderById(id: string): RenderUnitLike | null }>(IRenderManagerService)
        .getRenderById(workbook.getId())
      if (!render) return null
      skeletonManager = render.with<SkeletonManagerLike>(SheetSkeletonManagerService)
      return skeletonManager
    } catch {
      return null
    }
  }

  const growIfNearEdge = (startColumn: number, startRow: number): boolean => {
    if (disposed) return false
    const worksheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
    if (!worksheet) return false
    const sheet = worksheet.getSheet()
    const end = visibleEnd(worksheet)
    const growth = nextGridGrowth({
      startColumn,
      startRow,
      ...end,
      columnCount: worksheet.getMaxColumns(),
      rowCount: worksheet.getMaxRows(),
      isColumnVisible: (column) => sheet.getColVisible(column),
      isRowVisible: (row) => sheet.getRowVisible(row),
    })
    if (!growth) return false
    // Dispatch the mutations directly. The facade's setColumnCount/setRowCount
    // run SetWorksheetColumnCountCommand / SetWorksheetRowCountCommand, and both
    // handlers call undoRedoService.pushUndoRedo, so every lookahead step would
    // otherwise leave an undo step behind. The mutation handlers call
    // worksheet.setColumnCount / setRowCount and stop there, so the grid grows
    // with the undo stack untouched.
    const unitId = sheet.getUnitId()
    const subUnitId = worksheet.getSheetId()
    if (growth.columnCount !== worksheet.getMaxColumns()) {
      runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-worksheet-column-count', {
        unitId,
        subUnitId,
        columnCount: growth.columnCount,
      })
    }
    if (growth.rowCount !== worksheet.getMaxRows()) {
      runtime.univerAPI.syncExecuteCommand('sheet.mutation.set-worksheet-row-count', {
        unitId,
        subUnitId,
        rowCount: growth.rowCount,
      })
    }
    // the skeleton caches the row/column sizes it was built with
    currentSkeletonManager()?.reCalculate()
    return true
  }

  let lastColumn = 0
  let lastRow = 0
  /// where the poll last found nothing to grow
  let settledSpot: string | null = null
  let settledTicks = 0

  /**
   * The first column the viewport shows, read from the skeleton: walk the
   * column widths until they cover the scrolled distance. Independent of the
   * command stream, so it also answers when no scroll command has arrived.
   */
  const firstVisibleColumn = (skeleton: SkeletonLike, columnCount: number): number => {
    let x = 0
    for (let i = 0; i < columnCount; i++) {
      x += skeleton.getColWidth(i)
      if (x > skeleton.scrollX) return i
    }
    return Math.max(0, columnCount - 1)
  }

  const onCommand = runtime.univerAPI.onCommandExecuted(
    (command: { id?: string; params?: unknown }) => {
      if (command?.id === SET_ACTIVE_SHEET_OPERATION) {
        // The viewport position belongs to the sheet it was scrolled on.
        lastColumn = 0
        lastRow = 0
        return
      }
      if (command?.id !== SET_SCROLL_COMMAND) return
      const params = command.params as ScrollCommandParams | undefined
      if (!params) return
      lastColumn = params.sheetViewStartColumn ?? lastColumn
      lastRow = params.sheetViewStartRow ?? lastRow
      growIfNearEdge(lastColumn, lastRow)
    },
  )

  // Backstop: a viewport move the command stream does not carry, and the
  // window between install and the render unit existing.
  const timer = window.setInterval(() => {
    if (disposed) return
    const worksheet = runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()
    if (!worksheet) return
    const columnCount = worksheet.getMaxColumns()
    const sheet = worksheet.getSheet()
    // Walking the widths costs one getColWidth per column, and this runs four
    // times a second, so return while the last scroll command put the viewport
    // well inside the grid: the walk could only confirm there is nothing to
    // grow. This trades backstop coverage for the walk — see the note above.
    // Only shown lines count: a sheet that opens with its last columns hidden
    // has no scroll command to wait for, so this is where it grows.
    const end = visibleEnd(worksheet)
    const columnsAhead = visibleAhead(
      lookaheadFrom(lastColumn, end.endColumn, COLUMN_LOOKAHEAD, COLUMN_MARGIN),
      columnCount,
      COLUMN_LOOKAHEAD + 1,
      (column) => sheet.getColVisible(column),
    )
    const rowsAhead = visibleAhead(
      lookaheadFrom(lastRow, end.endRow, ROW_LOOKAHEAD, ROW_MARGIN),
      worksheet.getMaxRows(),
      ROW_LOOKAHEAD + 1,
      (row) => sheet.getRowVisible(row),
    )
    if (columnsAhead > COLUMN_LOOKAHEAD && rowsAhead > ROW_LOOKAHEAD) return
    // before the render unit exists the viewport is where the last command left it
    const skeleton = currentSkeletonManager()?.getCurrentSkeleton()
    const startColumn = skeleton ? firstVisibleColumn(skeleton, columnCount) : lastColumn
    // a sheet hidden to its end stays short of its lookahead for good: once the
    // scan found nothing to grow there, it is not repeated four times a second
    // the last line on screen and the shown lines ahead are part of the spot: a
    // resize, a zoom or a hide changes them with the scroll position unmoved
    const spot = [
      worksheet.getSheetId(),
      columnCount,
      worksheet.getMaxRows(),
      startColumn,
      lastRow,
      end.endColumn,
      end.endRow,
      columnsAhead,
      rowsAhead,
    ].join(':')
    // columns unhidden past the grid's end change none of those, so a settled
    // spot is looked at again every couple of seconds
    if (spot === settledSpot && ++settledTicks < SETTLED_RECHECK_TICKS) return
    settledTicks = 0
    settledSpot = growIfNearEdge(startColumn, lastRow) ? null : spot
  }, 250)

  return () => {
    disposed = true
    window.clearInterval(timer)
    onCommand?.dispose?.()
  }
}
