/**
 * While Insert Function / Function Arguments is open, the target cell shows
 * the formula being built, as Excel and WPS do (genspark-ai/genoffice#3172):
 * `=` as soon as the catalog opens, then `=SUM(A1:A3)` as the arguments are
 * filled. It is drawn only: a cell-content interceptor replaces what the cell
 * displays, so the stored cell, its formula and the undo history are
 * untouched, and the canvas keeps it in place through scrolling, zoom and
 * frozen panes. OK writes the formula through the normal path; Cancel or
 * closing the dialog simply stops drawing it.
 */
import { CellValueType, InterceptorEffectEnum } from '@univerjs/core'
import type { ICellDataForSheetInterceptor, Nullable } from '@univerjs/core'
import { IRenderManagerService } from '@univerjs/engine-render'
import { INTERCEPTOR_POINT, SheetInterceptorService } from '@univerjs/sheets'
import { SheetSkeletonManagerService } from '@univerjs/sheets-ui'

import { formulaPreviewSuspended } from './formula-preview-suspend'
import type { UniverRuntime } from './univer-state'

export interface PreviewCell {
  readonly unitId: string
  readonly sheetId: string
  readonly row: number
  readonly col: number
}

export interface FormulaPreview {
  /** draw `formula` in the cell, replacing any previous preview */
  show(cell: PreviewCell, formula: string): void
  /** stop drawing the preview; the cell shows its own content again */
  clear(): void
  dispose(): void
}

/** What the cell displays while previewing: the formula as plain text, nothing computed or formatted */
export function previewCellContent(
  cell: Nullable<ICellDataForSheetInterceptor>,
  formula: string,
): ICellDataForSheetInterceptor {
  const shown: ICellDataForSheetInterceptor = {
    ...(cell ?? {}),
    v: formula,
    t: CellValueType.STRING,
    p: null,
  }
  // the cell's own formula would let a later handler put its text back
  delete shown.f
  delete shown.si
  return shown
}

export function installFormulaPreview(runtime: UniverRuntime): FormulaPreview {
  const injector = runtime.univer.__getInjector()
  let current: { cell: PreviewCell; formula: string } | null = null

  const interceptor = injector
    .get(SheetInterceptorService)
    .intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
      // First in the chain (handlers run from the highest priority down, and
      // next() only marks the chain to continue): the preview text is what the
      // later handlers receive in place of the cell's own content.
      priority: 10_000,
      effect: InterceptorEffectEnum.Value | InterceptorEffectEnum.Style,
      handler: (cell, location, next) => {
        const out = next(cell)
        const preview = current
        if (
          !preview ||
          formulaPreviewSuspended() ||
          location.row !== preview.cell.row ||
          location.col !== preview.cell.col ||
          location.subUnitId !== preview.cell.sheetId ||
          location.unitId !== preview.cell.unitId
        ) {
          return out
        }
        return previewCellContent(out, preview.formula)
      },
    })

  const redraw = (cell: PreviewCell): void => {
    try {
      const render = injector.get(IRenderManagerService).getRenderById(cell.unitId)
      const skeleton = render?.with(SheetSkeletonManagerService).getCurrentSkeleton()
      skeleton?.resetRangeCache([
        { startRow: cell.row, endRow: cell.row, startColumn: cell.col, endColumn: cell.col },
      ])
      render?.mainComponent?.makeDirty(true)
      render?.scene?.makeDirty(true)
    } catch {
      // the workbook is being replaced: nothing on screen to refresh
    }
  }

  return {
    show(cell, formula) {
      const previous = current?.cell
      current = { cell, formula }
      if (previous && !sameCell(previous, cell)) redraw(previous)
      redraw(cell)
    },
    clear() {
      const previous = current?.cell
      current = null
      if (previous) redraw(previous)
    },
    dispose() {
      this.clear()
      interceptor.dispose()
    },
  }
}

const sameCell = (a: PreviewCell, b: PreviewCell): boolean =>
  a.unitId === b.unitId && a.sheetId === b.sheetId && a.row === b.row && a.col === b.col
