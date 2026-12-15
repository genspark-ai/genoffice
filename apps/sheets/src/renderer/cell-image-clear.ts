/**
 * A picture placed in a cell is that cell's content (Excel): whatever clears
 * or replaces the content takes the picture with it. Univer knows nothing of
 * these pictures, so each way a cell loses its content gets one extra
 * mutation here, riding the same undo entry as the edit itself.
 */
import { CommandType, ICommandService, IUniverInstanceService } from '@univerjs/core'
import type { IMutationInfo, IRange } from '@univerjs/core'
import {
  AddWorksheetMergeCommand,
  AUTO_FILL_APPLY_TYPE,
  AUTO_FILL_HOOK_TYPE,
  ClearSelectionAllCommand,
  ClearSelectionContentCommand,
  getSheetCommandTarget,
  IAutoFillService,
  MoveRangeCommand,
  SetRangeValuesCommand,
  SheetInterceptorService,
  SheetsSelectionsService,
} from '@univerjs/sheets'
import type { IDiscreteRange } from '@univerjs/sheets'
import { COPY_TYPE, ISheetClipboardService, PREDEFINED_HOOK_NAME_PASTE } from '@univerjs/sheets-ui'

import {
  cellImageClearTargets,
  setCellImagesCleared,
  type CellImageClearTargets,
} from './edit-journal'
import { CELL_IMAGE_CLEAR_MUTATION } from './undo-carry'
import { journalSuppression, type LazyWorkbookState, type UniverRuntime } from './univer-state'

export interface CellImageClearHost {
  state(): LazyWorkbookState | null
  /// The journal changed: recount pending edits and redraw the pictures.
  changed(state: LazyWorkbookState): void
}

export interface CellImageClearParams extends CellImageClearTargets {
  readonly unitId: string
  readonly subUnitId: string
  readonly cleared: boolean
}

type Covers = (row: number, column: number) => boolean
type Mutations = { undos: IMutationInfo[]; redos: IMutationInfo[] }

const CONTENT_KEYS = ['v', 'f', 'si', 'p', 't']
const FORMAT_ONLY_PASTES: readonly string[] = [
  PREDEFINED_HOOK_NAME_PASTE.SPECIAL_PASTE_FORMAT,
  PREDEFINED_HOOK_NAME_PASTE.SPECIAL_PASTE_COL_WIDTH,
]

function none(): Mutations {
  return { undos: [], redos: [] }
}

export function rangesCover(ranges: readonly IRange[]): Covers {
  return (row, column) =>
    ranges.some(
      (range) =>
        row >= range.startRow &&
        row <= range.endRow &&
        column >= range.startColumn &&
        column <= range.endColumn,
    )
}

function discreteCover(range: IDiscreteRange | IRange): Covers {
  if (!('rows' in range)) return rangesCover([range])
  const rows = new Set(range.rows)
  const columns = new Set(range.cols)
  return (row, column) => rows.has(row) && columns.has(column)
}

/// The cells of a set-range-values matrix whose content the write replaces;
/// a patch carrying only style keys leaves the picture alone.
export function cellValueCover(cellValue: unknown): Covers {
  return (row, column) => {
    if (typeof cellValue !== 'object' || cellValue === null) return false
    const cells = (cellValue as Record<number, unknown>)[row]
    if (typeof cells !== 'object' || cells === null || !(column in cells)) return false
    const patch = (cells as Record<number, unknown>)[column]
    if (patch === null) return true
    return typeof patch === 'object' && CONTENT_KEYS.some((key) => key in (patch as object))
  }
}

/// A merge keeps its top-left cell's content only.
function mergeCover(ranges: readonly IRange[]): Covers {
  const inside = rangesCover(ranges)
  return (row, column) =>
    inside(row, column) &&
    !ranges.some((range) => range.startRow === row && range.startColumn === column)
}

/// The mutation pair that clears the pictures in the covered cells of one
/// sheet, empty when none of them holds a picture.
export function cellImageClearMutations(
  host: CellImageClearHost,
  unitId: string,
  subUnitId: string,
  covers: Covers,
): Mutations {
  const state = host.state()
  if (!state || journalSuppression.active || unitId !== `file-${state.file.sha256}`) return none()
  const fileImages = state.file.sheets.find((sheet) => sheet.id === subUnitId)?.cellImages ?? []
  const targets = cellImageClearTargets(state.editJournal, subUnitId, fileImages, covers)
  if (!targets) return none()
  const mutation = (cleared: boolean): IMutationInfo<CellImageClearParams> => ({
    id: CELL_IMAGE_CLEAR_MUTATION,
    params: { unitId, subUnitId, ...targets, cleared },
  })
  return { redos: [mutation(true)], undos: [mutation(false)] }
}

export function applyCellImageClear(host: CellImageClearHost, params: CellImageClearParams): void {
  const state = host.state()
  // A step from before a save reload names pictures of the previous file.
  if (!state || params.unitId !== `file-${state.file.sha256}`) return
  setCellImagesCleared(state.editJournal, params.subUnitId, params, params.cleared)
  host.changed(state)
}

export function installCellImageClear(
  runtime: UniverRuntime,
  host: CellImageClearHost,
): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const instances = injector.get(IUniverInstanceService)
  const selections = injector.get(SheetsSelectionsService)

  const command = injector.get(ICommandService).registerCommand({
    id: CELL_IMAGE_CLEAR_MUTATION,
    type: CommandType.MUTATION,
    handler: (_accessor, params?: CellImageClearParams) => {
      if (params) applyCellImageClear(host, params)
      return true
    },
  })

  const interceptor = injector.get(SheetInterceptorService).interceptCommand({
    getMutations: ({ id, params }) => {
      const given = (params ?? {}) as {
        unitId?: string
        subUnitId?: string
        toSubUnitId?: string
        fromSubUnitId?: string
        ranges?: IRange[]
        toRange?: IRange
        cellValue?: unknown
      }
      const target = getSheetCommandTarget(instances, {
        ...(given.unitId === undefined ? {} : { unitId: given.unitId }),
        ...(given.subUnitId === undefined ? {} : { subUnitId: given.subUnitId }),
      })
      if (!target) return none()
      const { unitId, subUnitId, worksheet } = target
      if (id === ClearSelectionContentCommand.id || id === ClearSelectionAllCommand.id) {
        const ranges =
          given.ranges ?? selections.getCurrentSelections().map((selection) => selection.range)
        const inside = rangesCover(ranges)
        // Univer's clear skips the rows a filter hides.
        return cellImageClearMutations(
          host,
          unitId,
          subUnitId,
          (row, column) => inside(row, column) && !worksheet.getRowFiltered(row),
        )
      }
      // Univer hands interceptors the matrix it built from the command's
      // `value` and `range`, never the raw command params.
      if (id === SetRangeValuesCommand.id) {
        return cellImageClearMutations(host, unitId, subUnitId, cellValueCover(given.cellValue))
      }
      if (id === MoveRangeCommand.id && given.toRange) {
        return cellImageClearMutations(
          host,
          unitId,
          given.toSubUnitId ?? given.fromSubUnitId ?? subUnitId,
          rangesCover([given.toRange]),
        )
      }
      if (id === AddWorksheetMergeCommand.id && given.ranges) {
        return cellImageClearMutations(host, unitId, subUnitId, mergeCover(given.ranges))
      }
      return none()
    },
  })

  const paste = injector.get(ISheetClipboardService).addClipboardHook({
    id: 'genoffice-cell-image-clear',
    onPasteCells: (pasteFrom, pasteTo, _data, payload) => {
      if (FORMAT_ONLY_PASTES.includes(payload.pasteType)) return none()
      const pasted = cellImageClearMutations(
        host,
        pasteTo.unitId,
        pasteTo.subUnitId,
        discreteCover(pasteTo.range),
      )
      if (payload.copyType !== COPY_TYPE.CUT || !pasteFrom) return pasted
      const cut = cellImageClearMutations(
        host,
        pasteFrom.unitId,
        pasteFrom.subUnitId,
        discreteCover(pasteFrom.range),
      )
      return { redos: [...pasted.redos, ...cut.redos], undos: [...pasted.undos, ...cut.undos] }
    },
    // Univer's plain-text writer fills the target's first cell only (several
    // lines become rich text there); text split into cells takes onPasteCells.
    onPastePlainText: (pasteTo) => {
      const [row] = pasteTo.range.rows
      const [column] = pasteTo.range.cols
      return cellImageClearMutations(
        host,
        pasteTo.unitId,
        pasteTo.subUnitId,
        (cellRow, cellColumn) => cellRow === row && cellColumn === column,
      )
    },
  })

  const fill = injector.get(IAutoFillService).addHook({
    id: 'genoffice.cell-image-clear',
    type: AUTO_FILL_HOOK_TYPE.APPEND,
    onFillData: (location, _direction, applyType) =>
      applyType === AUTO_FILL_APPLY_TYPE.ONLY_FORMAT
        ? none()
        : cellImageClearMutations(
            host,
            location.unitId,
            location.subUnitId,
            discreteCover(location.target),
          ),
  })

  return {
    dispose() {
      command.dispose()
      interceptor.dispose()
      paste.dispose()
      fill.dispose()
    },
  }
}
