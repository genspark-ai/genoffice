/**
 * A save swaps the workbook for a fresh Univer unit over the written file.
 * Where the reader was — the open sheet, and every sheet's selection and
 * scroll position — is taken from the old unit and put into the new one as
 * it is created, so the first frame after a save already shows the same view.
 */
import { ICommandService, LifecycleService, LifecycleStages, Tools } from '@univerjs/core'
import { IRenderManagerService } from '@univerjs/engine-render'
import {
  SelectionMoveType,
  SetSelectionsOperation,
  SheetsSelectionsService,
} from '@univerjs/sheets'
import type { ISelectionWithStyle } from '@univerjs/sheets'
import { SheetScrollManagerService } from '@univerjs/sheets-ui'
import type { IScrollState } from '@univerjs/sheets-ui'

import type { UniverRuntime } from './univer-state'

export interface SheetView {
  selections: ISelectionWithStyle[]
  scroll: IScrollState | null
  /** the cell scrollToCell takes to show the same top-left corner again */
  anchor: { row: number; column: number }
}

export interface WorkbookView {
  activeSheetId: string
  sheets: Map<string, SheetView>
}

/**
 * The selections as they fit a grid of this size, or null when they cannot be
 * kept: the reopened sheet is as large as the file says, and the old one may
 * have grown past that under the reader.
 */
export function selectionsWithinGrid(
  selections: readonly ISelectionWithStyle[],
  rowCount: number,
  columnCount: number,
): ISelectionWithStyle[] | null {
  if (!selections.some((selection) => selection.primary)) return null
  const fitted: ISelectionWithStyle[] = []
  for (const selection of selections) {
    const { range, primary } = selection
    if (range.startRow >= rowCount || range.startColumn >= columnCount) return null
    if (primary && (primary.endRow >= rowCount || primary.endColumn >= columnCount)) return null
    fitted.push({
      ...selection,
      range: {
        ...range,
        endRow: Math.min(range.endRow, rowCount - 1),
        endColumn: Math.min(range.endColumn, columnCount - 1),
      },
    })
  }
  return fitted
}

function scrollStates(runtime: UniverRuntime, unitId: string): SheetScrollManagerService | null {
  try {
    return (
      runtime.univer
        .__getInjector()
        .get(IRenderManagerService)
        .getRenderById(unitId)
        ?.with(SheetScrollManagerService) ?? null
    )
  } catch {
    // no scroll render controller yet (the unit is still booting)
    return null
  }
}

/** Null when the view cannot be read: it is cosmetic and must never block the save. */
export function captureWorkbookView(runtime: UniverRuntime | null): WorkbookView | null {
  try {
    return readWorkbookView(runtime)
  } catch {
    return null
  }
}

function readWorkbookView(runtime: UniverRuntime | null): WorkbookView | null {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  const active = workbook?.getActiveSheet()
  if (!runtime || !workbook || !active) return null
  const unitId = workbook.getId()
  const selections = runtime.univer
    .__getInjector()
    .get(SheetsSelectionsService)
    .getWorkbookSelections(unitId)
  const scrolls = scrollStates(runtime, unitId)
  const sheets = new Map<string, SheetView>()
  for (const sheet of workbook.getSheets()) {
    const sheetId = sheet.getSheetId()
    const own = selections.getSelectionsOfWorksheet(sheetId)
    const scroll = scrolls?.getScrollStateByParam({ unitId, sheetId }) ?? null
    const primary = own.find((selection) => selection.primary)?.primary
    const freeze = sheet.getSheet().getFreeze()
    sheets.set(sheetId, {
      selections: Tools.deepClone(own),
      scroll: scroll ? { ...scroll } : null,
      anchor: scroll
        ? {
            row: scroll.sheetViewStartRow + freeze.ySplit,
            column: scroll.sheetViewStartColumn + freeze.xSplit,
          }
        : { row: primary?.actualRow ?? 0, column: primary?.actualColumn ?? 0 },
    })
  }
  return { activeSheetId: active.getSheetId(), sheets }
}

type GridSize = (sheetId: string) => { rows: number; columns: number } | null

/** Runs between creating the unit and its first frame. */
export function installWorkbookView(
  runtime: UniverRuntime,
  unitId: string,
  view: WorkbookView,
  gridSize: GridSize,
): void {
  const selections = runtime.univer
    .__getInjector()
    .get(SheetsSelectionsService)
    .getWorkbookSelections(unitId)
  for (const [sheetId, sheetView] of view.sheets) {
    const size = gridSize(sheetId)
    if (!size) continue
    const fitted = selectionsWithinGrid(sheetView.selections, size.rows, size.columns)
    if (fitted) selections.setSelectionsOfWorksheet(sheetId, fitted)
  }
  installScrollStates(runtime, unitId, view, gridSize)
}

export function installScrollStates(
  runtime: UniverRuntime,
  unitId: string,
  view: WorkbookView,
  gridSize: GridSize,
): void {
  const scrolls = scrollStates(runtime, unitId)
  if (!scrolls) return
  for (const [sheetId, sheetView] of view.sheets) {
    const size = gridSize(sheetId)
    if (
      size &&
      sheetView.scroll &&
      sheetView.scroll.sheetViewStartRow < size.rows &&
      sheetView.scroll.sheetViewStartColumn < size.columns
    ) {
      scrolls.setValidScrollState({ unitId, sheetId, ...sheetView.scroll })
    }
  }
}

/**
 * A unit can scroll once the lifecycle is Rendered. Every workbook after a
 * renderer's first is created past that; the first one is created before it.
 */
export function scrollsBeforeRendered(runtime: UniverRuntime, later: () => void): boolean {
  const lifecycle = runtime.univer.__getInjector().get(LifecycleService)
  if (lifecycle.stage >= LifecycleStages.Rendered) return false
  void lifecycle
    .onStage(LifecycleStages.Rendered)
    .then(later)
    .catch(() => undefined)
  return true
}

export function reannounceSelections(
  runtime: UniverRuntime,
  unitId: string,
  sheetId: string,
): void {
  const injector = runtime.univer.__getInjector()
  const selections = injector
    .get(SheetsSelectionsService)
    .getWorkbookSelections(unitId)
    .getSelectionsOfWorksheet(sheetId)
  if (selections.length === 0) return
  injector.get(ICommandService).syncExecuteCommand(SetSelectionsOperation.id, {
    unitId,
    subUnitId: sheetId,
    type: SelectionMoveType.MOVE_END,
    selections: Tools.deepClone(selections),
  })
}
