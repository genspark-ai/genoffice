/**
 * The two places where the grid does not take a cell's picture (cell-picture.ts)
 * along with the rest of it by itself: content written over it, and a merge.
 */
import { CellModeEnum, ICommandService, IUniverInstanceService, ObjectMatrix } from '@univerjs/core'
import type { ICellData, IRange, Workbook, Worksheet } from '@univerjs/core'
import {
  AddWorksheetMergeCommand,
  MoveRangeMutation,
  ReorderRangeMutation,
  SetRangeValuesMutation,
  SetRangeValuesUndoMutationFactory,
  SheetInterceptorService,
} from '@univerjs/sheets'
import type { ISetRangeValuesMutationParams } from '@univerjs/sheets'

import { cellPicture, customWithPicture, onlyPicture, PICTURE_PLACEHOLDER } from './cell-picture'
import { journalSuppression, type UniverRuntime } from './univer-state'

const CONTENT_KEYS = ['v', 'f', 'si', 'p'] as const

/// Merged cells keep the first content among them. Univer looks for it by
/// value alone, so what it does to the pictures is set right here.
function mergedPictures(sheet: Worksheet, ranges: readonly IRange[]): ObjectMatrix<ICellData> {
  const patches = new ObjectMatrix<ICellData>()
  for (const { startRow, startColumn, endRow, endColumn } of ranges) {
    let first: { picture: string | undefined } | undefined
    sheet
      .getMatrixWithMergedCells(startRow, startColumn, endRow, endColumn, CellModeEnum.Raw)
      .forValue((row, column, cell) => {
        const picture = cellPicture(cell)
        if (picture === undefined && !sheet.cellHasValue(cell)) return
        first ??= { picture }
        if (picture !== undefined) patches.setValue(row, column, onlyPicture(cell, undefined))
      })
    if (first?.picture === undefined) continue
    const host = sheet.getCellRaw(startRow, startColumn)
    patches.setValue(startRow, startColumn, onlyPicture(host, first.picture))
  }
  return patches
}

/// Whether a write puts other content into the cell. The cell editor sends the
/// old `custom` back with what was typed, so the content decides; only the
/// placeholder of a picture past the display cap goes together with one.
function replacesPicture(cell: ICellData): boolean {
  if (cell.custom === undefined) return CONTENT_KEYS.some((key) => key in cell)
  return CONTENT_KEYS.some((key) => (cell[key] ?? '') !== '' && cell[key] !== PICTURE_PLACEHOLDER)
}

interface Merge {
  readonly unitId: string
  readonly subUnitId: string
  readonly ranges: readonly IRange[]
}

/// Typing, pasting or filling over a picture replaces it: such a write names
/// the new content only, and Univer would leave `custom` as it was. `changed`
/// runs when the pictures on screen may have moved.
export function installCellPictures(
  runtime: UniverRuntime,
  changed: () => void,
): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const commands = injector.get(ICommandService)
  const instances = injector.get(IUniverInstanceService)
  let touched = false
  const before = commands.beforeCommandExecuted((command) => {
    if (command.id !== SetRangeValuesMutation.id) return
    const { unitId, subUnitId, cellValue } = command.params as ISetRangeValuesMutationParams
    const sheet = instances.getUnit<Workbook>(unitId)?.getSheetBySheetId(subUnitId)
    new ObjectMatrix(cellValue ?? {}).forValue((row, column, cell) => {
      const current = sheet?.getCellRaw(row, column)
      const held = cellPicture(current)
      // Ctrl+Enter sends the picture of the active cell along to the others.
      const pictured = held !== undefined || cellPicture(cell) !== undefined
      const replaced = pictured && !!cell && replacesPicture(cell)
      const after = cell && cell.custom === undefined ? held : cellPicture(cell)
      if (replaced || after !== held) touched = true
      // One cell object can stand for a whole range, so this cell gets its own.
      if (replaced) {
        const custom = customWithPicture(cell.custom ?? current?.custom, undefined)
        cellValue![row]![column] = { ...cell, custom }
      }
    })
  })
  const after = commands.onCommandExecuted(({ id }) => {
    const moved = id === MoveRangeMutation.id || id === ReorderRangeMutation.id
    if (!moved && !(touched && id === SetRangeValuesMutation.id)) return
    touched = false
    if (!journalSuppression.active) changed()
  })
  const merge = injector.get(SheetInterceptorService).interceptCommand({
    getMutations: ({ id, params }) => {
      const { unitId, subUnitId, ranges } = (params ?? {}) as Partial<Merge>
      const sheet =
        id === AddWorksheetMergeCommand.id && unitId && subUnitId
          ? instances.getUnit<Workbook>(unitId)?.getSheetBySheetId(subUnitId)
          : undefined
      const patches = sheet && ranges ? mergedPictures(sheet, ranges) : undefined
      if (!unitId || !subUnitId || !patches?.getSizeOf()) return { undos: [], redos: [] }
      const write = { unitId, subUnitId, cellValue: patches.getMatrix() }
      const restore = SetRangeValuesUndoMutationFactory(injector, write)
      return {
        redos: [{ id: SetRangeValuesMutation.id, params: write }],
        undos: [{ id: SetRangeValuesMutation.id, params: restore }],
      }
    },
  })
  return {
    dispose() {
      before.dispose()
      after.dispose()
      merge.dispose()
    },
  }
}
