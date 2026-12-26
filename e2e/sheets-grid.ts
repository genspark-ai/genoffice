import type { Page } from '@playwright/test'

export interface ScreenRect {
  x: number
  y: number
  width: number
  height: number
}

/**
 * Where a cell (0-based) is on screen, asked of the grid engine. Fixed pixel offsets do not
 * hold: 100% draws at a ratio of 0.75 on a Mac and 1 elsewhere, and a workbook brings its own
 * column widths. The spec must set GENOFFICE_DEBUG_HOOKS=1 before it launches the app.
 */
export async function cellRect(page: Page, row: number, column: number): Promise<ScreenRect> {
  return page.evaluate(
    ([r, c]) => {
      interface Sheet {
        getZoom(): number
        getFreeze(): { startRow: number; startColumn: number; xSplit: number; ySplit: number }
        getScrollState(): {
          sheetViewStartRow: number
          sheetViewStartColumn: number
          offsetX: number
          offsetY: number
        }
        getRange(
          row: number,
          column: number,
          rows: number,
          columns: number,
        ): {
          getCellRect(): DOMRect
        }
      }
      const debug = (
        window as unknown as {
          __genofficeDebug?: {
            univerAPI: { getActiveWorkbook(): { getActiveSheet(): Sheet } }
          }
        }
      ).__genofficeDebug
      if (!debug) throw new Error('cellRect needs GENOFFICE_DEBUG_HOOKS=1 before launch')
      const canvas = [...document.querySelectorAll('canvas')]
        .map((element) => element.getBoundingClientRect())
        .find((rect) => rect.width > 500 && rect.height > 300)
      if (!canvas) throw new Error('worksheet canvas not found')

      const sheet = debug.univerAPI.getActiveWorkbook().getActiveSheet()
      const sceneRect = (atRow: number, atColumn: number): DOMRect =>
        sheet.getRange(atRow, atColumn, 1, 1).getCellRect()
      // the engine's rect is unscaled and as if never scrolled; frozen lines do not scroll
      const cell = sceneRect(r, c)
      const first = sceneRect(0, 0)
      const scroll = sheet.getScrollState()
      const scrolledTo = sceneRect(scroll.sheetViewStartRow, scroll.sheetViewStartColumn)
      const freeze = sheet.getFreeze()
      const scrollX =
        freeze.xSplit > 0 && c < freeze.startColumn ? 0 : scrolledTo.x - first.x + scroll.offsetX
      const scrollY =
        freeze.ySplit > 0 && r < freeze.startRow ? 0 : scrolledTo.y - first.y + scroll.offsetY
      const ratio = sheet.getZoom()
      return {
        x: canvas.x + (cell.x - scrollX) * ratio,
        y: canvas.y + (cell.y - scrollY) * ratio,
        width: cell.width * ratio,
        height: cell.height * ratio,
      }
    },
    [row, column] as const,
  )
}

/** The middle of a cell (0-based) on screen: the point to press. */
export async function cellCentre(
  page: Page,
  row: number,
  column: number,
): Promise<{ x: number; y: number }> {
  const rect = await cellRect(page, row, column)
  return { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2 }
}

/** Press the middle of a cell (0-based). */
export async function pressCell(
  page: Page,
  row: number,
  column: number,
  options?: Parameters<Page['mouse']['click']>[2],
): Promise<void> {
  const { x, y } = await cellCentre(page, row, column)
  await page.mouse.click(x, y, options)
}

/** Where the worksheet canvas starts on screen: the corner above the row headers. */
export async function gridOrigin(page: Page): Promise<{ x: number; y: number }> {
  const grid = await page.evaluate(() => {
    for (const canvas of document.querySelectorAll('canvas')) {
      const rect = canvas.getBoundingClientRect()
      if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
    }
    return null
  })
  if (!grid) throw new Error('worksheet canvas not found')
  return grid
}

/** A column's header (0-based) on screen, for a sheet that is not scrolled down. */
export async function columnHeaderRect(page: Page, column: number): Promise<ScreenRect> {
  const origin = await gridOrigin(page)
  const top = await cellRect(page, 0, column)
  return { x: top.x, y: origin.y, width: top.width, height: top.y - origin.y }
}

/** A row's header (0-based) on screen, for a sheet that is not scrolled sideways. */
export async function rowHeaderRect(page: Page, row: number): Promise<ScreenRect> {
  const origin = await gridOrigin(page)
  const first = await cellRect(page, row, 0)
  return { x: origin.x, y: first.y, width: first.x - origin.x, height: first.height }
}

/** The fill handle of a selection whose bottom right cell (0-based) is given. */
export async function fillHandle(
  page: Page,
  row: number,
  column: number,
): Promise<{ x: number; y: number }> {
  const rect = await cellRect(page, row, column)
  return { x: rect.x + rect.width, y: rect.y + rect.height }
}
