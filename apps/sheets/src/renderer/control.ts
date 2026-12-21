import type { FWorkbook, FWorksheet } from '@univerjs/sheets/facade'

import {
  isBackward,
  viewError,
  viewOk,
  viewTimes,
  type ViewRequest,
} from '@genoffice/ui/view-control'
import { clampZoomPercent, stepZoomPercent } from './zoom-range'

/** Request/reply the shell relays from `genoffice open --range`, `genoffice selection` and voice control. */
export type ControlRequest =
  | { cmd: 'goto'; target: { kind: string; sheet?: string; range?: string } }
  | { cmd: 'selection' }
  | { cmd: 'view'; view: ViewRequest }

/** What moving the view needs from the app: the paging and zoom its own keys and ribbon run. */
export interface SheetsViewHost {
  /** `page-row:1`, `page-col:-1`, `zoom:120`: a screen of rows or columns with the active cell, as PageDown does */
  ribbon: (command: string) => void
  /** Ctrl+Home and Ctrl+End */
  edge: (edge: 'start' | 'end') => Promise<void>
  zoomPercent: () => number
}

export type ControlReply =
  | { status: 'ok'; result: Record<string, unknown> }
  | { status: 'not_ready' }
  | {
      status: 'error'
      error: { reason: string; message: string; detail?: Record<string, unknown> }
    }

const A1_RANGE = /^\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?$/
const MAX_SELECTION_VALUES = 200

/** `Sheet1!B2:D5` → { sheet: 'Sheet1', range: 'B2:D5' }; quotes around the sheet name are dropped. */
export function splitSheetRange(spec: string): { sheet?: string; range: string } | null {
  const bang = spec.lastIndexOf('!')
  const sheet = bang >= 0 ? spec.slice(0, bang).replace(/^'(.*)'$/, '$1') : undefined
  const range = (bang >= 0 ? spec.slice(bang + 1) : spec).trim().toUpperCase()
  if (!A1_RANGE.test(range)) return null
  return sheet ? { sheet, range } : { range }
}

const findSheet = (workbook: FWorkbook, name: string): FWorksheet | undefined =>
  workbook.getSheetByName(name) ??
  workbook.getSheets().find((s) => s.getSheetName().toLowerCase() === name.toLowerCase())

function viewSheets(
  view: ViewRequest,
  workbook: FWorkbook,
  host: SheetsViewHost,
): ControlReply | Promise<ControlReply> {
  const where = (): string => {
    const cell = workbook.getActiveRange()?.getA1Notation()
    return `sheet ${workbook.getActiveSheet().getSheetName()}${cell ? `, cell ${cell}` : ''}`
  }
  if ('page' in view) {
    return viewError('unsupported', 'a workbook has no pages: name a worksheet or a cell')
  }
  if ('zoom' in view) {
    const now = host.zoomPercent()
    const percent =
      view.zoom === 'fit'
        ? 100
        : typeof view.zoom === 'number'
          ? clampZoomPercent(view.zoom)
          : stepZoomPercent(now, view.zoom === 'in' ? 1 : -1)
    host.ribbon(`zoom:${percent}`)
    return viewOk(percent !== now, `zoom ${percent}%`)
  }
  if ('sheet' in view) {
    const sheet = findSheet(workbook, view.sheet)
    if (!sheet) {
      return viewError('sheet_not_found', `no worksheet named ${view.sheet}`, {
        sheets: workbook.getSheets().map((s) => s.getSheetName()),
      })
    }
    const moved = workbook.getActiveSheet().getSheetName() !== sheet.getSheetName()
    if (moved) workbook.setActiveSheet(sheet)
    return viewOk(moved, `sheet ${sheet.getSheetName()}`)
  }
  // PageDown belongs to the cell editor while it is open, and the app's paging leaves it alone
  if ((workbook as unknown as { isCellEditing?(): boolean }).isCellEditing?.()) {
    return viewError('unsupported', 'a cell is being edited: finish or cancel the edit first')
  }
  // paging moves the active cell: before the sheet has one there is nothing to page from
  if (!workbook.getActiveRange()) return { status: 'not_ready' }
  const before = where()
  const landed = (): ControlReply => viewOk(where() !== before, where())
  if (view.step === 'start' || view.step === 'end') return host.edge(view.step).then(landed)
  const axis = view.step === 'left' || view.step === 'right' ? 'col' : 'row'
  const command = `page-${axis}:${isBackward(view.step) ? -1 : 1}`
  for (let n = viewTimes(view.times); n > 0; n--) host.ribbon(command)
  return landed()
}

export function handleSheetsControl(
  req: ControlRequest,
  workbook: FWorkbook | null | undefined,
  fileLoaded: boolean,
  host?: SheetsViewHost,
): ControlReply | Promise<ControlReply> {
  // a pre-warmed spare view has a placeholder workbook mounted before the file is in
  if (!workbook || !fileLoaded) return { status: 'not_ready' }
  if (req.cmd === 'view') {
    if (!host) return { status: 'not_ready' }
    try {
      // throws until the sheet's render controllers exist
      workbook.getActiveSheet().getVisibleRange()
      return viewSheets(req.view, workbook, host)
    } catch {
      return { status: 'not_ready' }
    }
  }
  if (req.cmd === 'selection') {
    const sheet = workbook.getActiveSheet()
    try {
      sheet.getVisibleRange()
    } catch {
      return { status: 'not_ready' }
    }
    const range = workbook.getActiveRange()
    if (!range) return { status: 'ok', result: { none: true, sheet: sheet.getSheetName() } }
    const cells = range.getWidth() * range.getHeight()
    return {
      status: 'ok',
      result: {
        sheet: sheet.getSheetName(),
        range: range.getA1Notation(),
        ...(cells <= MAX_SELECTION_VALUES ? { values: range.getValues() } : { cells }),
      },
    }
  }
  const { sheet: sheetName, range: rangeSpec } = req.target
  const parsed = rangeSpec ? splitSheetRange(rangeSpec) : null
  if (!parsed) {
    return {
      status: 'error',
      error: {
        reason: 'invalid_argument',
        message: `--range must look like B2:D5 or Sheet1!B2:D5, got ${rangeSpec}`,
      },
    }
  }
  const wanted = sheetName ?? parsed.sheet
  const names = workbook.getSheets().map((s) => s.getSheetName())
  const sheet = wanted ? findSheet(workbook, wanted) : workbook.getActiveSheet()
  if (!sheet) {
    return {
      status: 'error',
      error: {
        reason: 'sheet_not_found',
        message: `no worksheet named ${wanted}`,
        detail: { sheets: names },
      },
    }
  }
  try {
    workbook.setActiveSheet(sheet)
    // throws until the sheet's render controllers exist; before that Univer's own
    // mount-time selection would land on top of ours
    sheet.getVisibleRange()
    const range = sheet.getRange(parsed.range)
    range.activate()
    const active = workbook.getActiveRange()
    if (!active || active.getA1Notation() !== range.getA1Notation()) return { status: 'not_ready' }
    scrollIntoView(sheet, range.getRow(), range.getColumn())
    return {
      status: 'ok',
      result: { sheet: sheet.getSheetName(), range: range.getA1Notation() },
    }
  } catch {
    // Univer services are still registering while the workbook boots; the shell asks again
    return { status: 'not_ready' }
  }
}

/** Best effort: the scroll render controller is not registered while a sheet is still booting. */
function scrollIntoView(sheet: FWorksheet, row: number, column: number, attempt = 0): void {
  try {
    sheet.scrollToCell(row, column)
  } catch {
    if (attempt < 10) setTimeout(() => scrollIntoView(sheet, row, column, attempt + 1), 100)
  }
}
