/**
 * Where each sheet was left, as the file keeps it: the first sheetView's
 * top-left cell and selection, and the tab the workbook opens on. Read when a
 * workbook opens, and written back by a save for the sheets whose position
 * moved (genoffice#3345).
 */
import { RANGE_TYPE } from '@univerjs/core'
import type { IRange } from '@univerjs/core'
import type { ISelectionWithStyle } from '@univerjs/sheets'
import { columnLabel, parseAddress, parseRange } from '@genoffice/xlsx-gateway/domain/cell-address'

import { MAX_PATCH_ENTRY_BYTES, MAX_SQREF_LENGTH, type WorkbookFile } from '../shared/desktop-api'
import type { SheetView, WorkbookView } from './save-view-carry'

type SheetMeta = WorkbookFile['sheets'][number]

const LAST_ROW = 1_048_575
const LAST_COLUMN = 16_383
// grid kept past a restored corner, so that it can be the corner
const VIEWPORT_ROWS = 100
const VIEWPORT_COLUMNS = 30

export interface ViewPosition {
  topLeftCell?: string
  selection?: { activeCell: string; sqref: string }
}

export interface SheetViewPositionState extends ViewPosition {
  sheetId: string
  tabSelected?: boolean
}

interface Cell {
  row: number
  column: number
}

function cellAt(reference: string | undefined): Cell | null {
  if (reference === undefined) return null
  try {
    const cell = parseAddress(reference)
    return cell.row <= LAST_ROW && cell.column <= LAST_COLUMN ? cell : null
  } catch {
    return null
  }
}

function rangesAt(sqref: string | undefined): IRange[] | null {
  if (sqref === undefined) return null
  try {
    const ranges = sqref
      .trim()
      .split(/\s+/)
      .map((part) => parseRange(part))
    return ranges.every((range) => range.endRow <= LAST_ROW && range.endColumn <= LAST_COLUMN)
      ? ranges
      : null
  } catch {
    return null
  }
}

const a1 = (row: number, column: number): string => `${columnLabel(column)}${row + 1}`

const holds = (range: IRange, cell: Cell): boolean =>
  cell.row >= range.startRow &&
  cell.row <= range.endRow &&
  cell.column >= range.startColumn &&
  cell.column <= range.endColumn

function rangeType(range: IRange): RANGE_TYPE {
  const allRows = range.startRow === 0 && range.endRow === LAST_ROW
  const allColumns = range.startColumn === 0 && range.endColumn === LAST_COLUMN
  if (allRows && allColumns) return RANGE_TYPE.ALL
  if (allRows) return RANGE_TYPE.COLUMN
  return allColumns ? RANGE_TYPE.ROW : RANGE_TYPE.NORMAL
}

/** The view a sheet opens in, or null when the file says nothing usable about it. */
export function sheetViewFromFile(sheet: SheetMeta): SheetView | null {
  const position = sheet.viewPosition
  if (!position) return null
  const frozenRows = sheet.freeze?.frozenRows ?? 0
  const frozenColumns = sheet.freeze?.frozenColumns ?? 0
  const listed = rangesAt(position.sqref)
  const active = cellAt(position.activeCell) ?? {
    row: listed?.at(-1)?.startRow ?? 0,
    column: listed?.at(-1)?.startColumn ?? 0,
  }
  const ranges = listed?.some((range) => holds(range, active))
    ? listed
    : [
        {
          startRow: active.row,
          endRow: active.row,
          startColumn: active.column,
          endColumn: active.column,
        },
      ]
  // the primary cell rides the last selection, as it does after a Ctrl+click
  const home = ranges.filter((range) => holds(range, active)).at(-1) as IRange
  const ordered = [...ranges.filter((range) => range !== home), home]
  const selections: ISelectionWithStyle[] = ordered.map((range, index) => ({
    range: { ...range, rangeType: rangeType(range) },
    primary:
      index === ordered.length - 1
        ? {
            startRow: active.row,
            endRow: active.row,
            startColumn: active.column,
            endColumn: active.column,
            actualRow: active.row,
            actualColumn: active.column,
            isMerged: false,
            isMergedMainCell: false,
          }
        : null,
    style: null,
  }))
  // a mirrored sheet counts its columns from the other edge: it opens at its own origin
  const corner = sheet.rightToLeft ? null : cellAt(position.topLeftCell)
  const scroll = sheet.rightToLeft
    ? null
    : {
        sheetViewStartRow: Math.max(0, (corner?.row ?? 0) - frozenRows),
        sheetViewStartColumn: Math.max(0, (corner?.column ?? 0) - frozenColumns),
        offsetX: 0,
        offsetY: 0,
      }
  return {
    selections,
    scroll,
    anchor: {
      row: (scroll?.sheetViewStartRow ?? 0) + frozenRows,
      column: (scroll?.sheetViewStartColumn ?? 0) + frozenColumns,
    },
  }
}

/** Null when no sheet of the file says where it was left: the workbook opens as it always did. */
export function workbookViewFromFile(file: WorkbookFile): WorkbookView | null {
  const sheets = new Map<string, SheetView>()
  for (const sheet of file.sheets) {
    const view = sheetViewFromFile(sheet)
    if (view) sheets.set(sheet.id, view)
  }
  if (sheets.size === 0) return null
  const opened = [file.sheets[file.activeTab], ...file.sheets].find(
    (sheet) => sheet && !sheet.hidden,
  )
  return opened ? { activeSheetId: opened.id, sheets } : null
}

/** The grid a sheet needs for the place it was left at to be on it. */
export function viewPositionExtent(sheet: SheetMeta): { rows: number; columns: number } {
  const view = sheetViewFromFile(sheet)
  if (!view) return { rows: 0, columns: 0 }
  // a whole row or column reaches the sheet's last edge and needs none of it
  const reach = (start: number, end: number, last: number): number =>
    (end >= last ? start : end) + 1
  const ranges = view.selections.map((selection) => selection.range)
  const active = view.selections.find((selection) => selection.primary)?.primary
  return {
    rows: Math.min(
      LAST_ROW + 1,
      Math.max(
        ...ranges.map((range) => reach(range.startRow, range.endRow, LAST_ROW)),
        (active?.endRow ?? 0) + 1,
        view.scroll ? view.anchor.row + VIEWPORT_ROWS : 0,
      ),
    ),
    columns: Math.min(
      LAST_COLUMN + 1,
      Math.max(
        ...ranges.map((range) => reach(range.startColumn, range.endColumn, LAST_COLUMN)),
        (active?.endColumn ?? 0) + 1,
        view.scroll ? view.anchor.column + VIEWPORT_COLUMNS : 0,
      ),
    ),
  }
}

/** What a sheet's live view is in the file's terms; a part that cannot be told is left out. */
export function viewPositionOf(view: SheetView, rightToLeft: boolean): ViewPosition {
  const position: ViewPosition = {}
  if (view.scroll && !rightToLeft) position.topLeftCell = a1(view.anchor.row, view.anchor.column)
  const primary = view.selections.find((selection) => selection.primary)?.primary
  const onSheet = (range: IRange): boolean =>
    [range.startRow, range.endRow, range.startColumn, range.endColumn].every(
      (edge) => Number.isInteger(edge) && edge >= 0,
    ) &&
    range.endRow <= LAST_ROW &&
    range.endColumn <= LAST_COLUMN
  if (primary && view.selections.every((selection) => onSheet(selection.range))) {
    const activeCell = a1(primary.actualRow, primary.actualColumn)
    const sqref = view.selections
      .map(({ range }) => {
        const start = a1(range.startRow, range.startColumn)
        const end = a1(range.endRow, range.endColumn)
        return start === end ? start : `${start}:${end}`
      })
      .join(' ')
    position.selection = {
      activeCell,
      sqref: sqref.length <= MAX_SQREF_LENGTH ? sqref : activeCell,
    }
  }
  return position
}

function positionInFile(sheet: SheetMeta | undefined): Required<ViewPosition> {
  const stored = sheet?.viewPosition
  const activeCell = stored?.activeCell ?? 'A1'
  return {
    topLeftCell:
      stored?.topLeftCell ?? a1(sheet?.freeze?.frozenRows ?? 0, sheet?.freeze?.frozenColumns ?? 0),
    selection: { activeCell, sqref: stored?.sqref ?? activeCell },
  }
}

/**
 * Only the sheets whose place differs from the file's, so a save rewrites no
 * other part. What the file says of a sheet in `rewritten` no longer holds.
 */
export function viewPositionStates(
  file: WorkbookFile,
  view: WorkbookView | null,
  rewritten: ReadonlySet<string> = new Set(),
  tabsChanged = false,
): SheetViewPositionState[] {
  if (!view) return []
  const states: SheetViewPositionState[] = []
  for (const [sheetId, sheetView] of view.sheets) {
    const sheet = file.sheets.find((candidate) => candidate.id === sheetId)
    // a part this large is never rewritten for a view alone
    if ((sheet?.sourceXmlBytes ?? 0) > MAX_PATCH_ENTRY_BYTES) continue
    const live = viewPositionOf(sheetView, sheet?.rightToLeft === true)
    const stored = positionInFile(sheet)
    const moved =
      rewritten.has(sheetId) ||
      (live.topLeftCell !== undefined && live.topLeftCell !== stored.topLeftCell) ||
      (live.selection !== undefined &&
        (live.selection.activeCell !== stored.selection.activeCell ||
          live.selection.sqref !== stored.selection.sqref))
    const opensHere = sheetId === view.activeSheetId && sheet?.hidden !== true
    // the file's tab index no longer names this sheet once tabs are added, removed or moved
    const tabMoved =
      opensHere !== (sheet?.viewPosition?.tabSelected === true) || (opensHere && tabsChanged)
    if (!moved && !tabMoved) continue
    states.push({
      sheetId,
      ...(moved ? live : {}),
      ...(tabMoved ? { tabSelected: opensHere } : {}),
    })
  }
  return states.filter((state) => Object.keys(state).length > 1)
}

/** Folds the view positions into the page-setup states a save sends, one entry per sheet. */
export function withViewPositions<T extends { sheetId: string }>(
  pageSetupStates: readonly T[],
  positions: readonly SheetViewPositionState[],
): (T | SheetViewPositionState)[] {
  const bySheet = new Map(positions.map((position) => [position.sheetId, position]))
  const merged: (T | SheetViewPositionState)[] = pageSetupStates.map((state) => {
    const position = bySheet.get(state.sheetId)
    bySheet.delete(state.sheetId)
    return position ? { ...state, ...position } : state
  })
  return [...merged, ...bySheet.values()]
}
