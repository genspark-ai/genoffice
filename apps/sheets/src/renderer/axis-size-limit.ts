/**
 * Excel never lets a row exceed 409.5 pt or a column 255 characters, whatever
 * sets the size. Every write to a row or column size reaches the grid as one
 * of the mutations below (border drag, paste, auto-fit, undo and redo, AI
 * edits, the file loader), so their sizes are capped before they run: the
 * grid, the edit journal and the saved file then all carry the same number.
 */
import { ICommandService } from '@univerjs/core'

import { pixelsToCharacterWidth } from './app-constants'
import type { UniverRuntime } from './univer-state'

export const EXCEL_MAX_ROW_HEIGHT_PT = 409.5
export const EXCEL_MAX_COL_WIDTH_CHARS = 255
export const MAX_ROW_HEIGHT_PX = (EXCEL_MAX_ROW_HEIGHT_PT * 96) / 72

type Sizes = number | Record<string, unknown> | null | undefined

const over = (value: unknown, max: number): boolean => typeof value === 'number' && value > max

function capSizes(holder: Record<string, Sizes>, key: string, max: number): void {
  const sizes = holder[key]
  if (typeof sizes === 'number') {
    if (sizes > max) holder[key] = max
  } else if (sizes) {
    for (const line of Object.keys(sizes)) if (over(sizes[line], max)) sizes[line] = max
  }
}

function capLines(lines: unknown, keys: readonly string[], max: number): void {
  if (!lines || typeof lines !== 'object') return
  for (const line of Object.values(lines as Record<string, unknown>)) {
    if (!line || typeof line !== 'object') continue
    const data = line as Record<string, unknown>
    for (const key of keys) if (over(data[key], max)) data[key] = max
  }
}

/// Caps the sizes a row/column mutation is about to write, in place.
export function capAxisSizeMutation(
  id: string,
  params: unknown,
  maxColumnWidthPx: () => number,
): void {
  if (!params || typeof params !== 'object') return
  const p = params as Record<string, Sizes>
  switch (id) {
    case 'sheet.mutation.set-worksheet-row-height':
      capSizes(p, 'rowHeight', MAX_ROW_HEIGHT_PX)
      break
    case 'sheet.mutation.set-worksheet-row-auto-height':
      capLines(p.rowsAutoHeightInfo, ['autoHeight'], MAX_ROW_HEIGHT_PX)
      break
    case 'sheet.mutation.set-row-data':
      capLines(p.rowData, ['h', 'ah'], MAX_ROW_HEIGHT_PX)
      break
    case 'sheet.mutation.insert-row':
      capLines(p.rowInfo, ['h', 'ah'], MAX_ROW_HEIGHT_PX)
      break
    case 'sheet.mutation.set-worksheet-col-width':
      capSizes(p, 'colWidth', maxColumnWidthPx())
      break
    case 'sheet.mutation.set-col-data':
      capLines(p.columnData, ['w'], maxColumnWidthPx())
      break
    case 'sheet.mutation.insert-col':
      capLines(p.colInfo, ['w'], maxColumnWidthPx())
      break
  }
}

export function installAxisSizeLimit(runtime: UniverRuntime, maxColumnWidthPx: () => number): void {
  const commandService = runtime.univer.__getInjector().get(ICommandService)
  commandService.beforeCommandExecuted((command) => {
    capAxisSizeMutation(command.id, command.params, maxColumnWidthPx)
  })
}

/// Grid pixels as the file stores them: points for a row, characters for a
/// column. A size of no pixels saves as the smallest the save accepts.
export function axisFileSize(axis: 'row' | 'column', pixels: number): number {
  return axis === 'row'
    ? Math.min(Math.max(Math.round(pixels * 0.75 * 100) / 100, 0.75), EXCEL_MAX_ROW_HEIGHT_PT)
    : Math.min(pixelsToCharacterWidth(pixels), EXCEL_MAX_COL_WIDTH_CHARS)
}
