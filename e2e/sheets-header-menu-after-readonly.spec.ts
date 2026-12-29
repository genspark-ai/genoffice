import { test, expect } from '@playwright/test'
import { mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

// the preload exposes window.__genofficeDebug only under this env var
process.env.GENOFFICE_DEBUG_HOOKS = '1'

interface DebugSheet {
  getZoom(): number
  getRange(
    row: number,
    column: number,
    rows: number,
    columns: number,
  ): {
    getCellRect(): { x: number; y: number; width: number; height: number }
    getRawValues(): unknown[][]
  }
}

type DebugWindow = Window & {
  __genofficeDebug: {
    univerAPI: {
      getActiveWorkbook(): {
        setEditable(value: boolean): void
        getActiveSheet(): DebugSheet
        getActiveRange(): { getRange(): { startRow: number; startColumn: number } } | null
      }
    }
  }
}

async function cellPoint(sheets: Page, row: number, column: number) {
  const grid = await sheets.evaluate(() => {
    for (const canvas of document.querySelectorAll('canvas')) {
      const rect = canvas.getBoundingClientRect()
      if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
    }
    return null
  })
  if (!grid) throw new Error('worksheet canvas not found')
  const cell = await sheets.evaluate(
    ([row, column]) => {
      const sheet = (window as unknown as DebugWindow).__genofficeDebug.univerAPI
        .getActiveWorkbook()
        .getActiveSheet()
      return { rect: sheet.getRange(row, column, 1, 1).getCellRect(), zoom: sheet.getZoom() }
    },
    [row, column],
  )
  return {
    x: grid.x + (cell.rect.x + cell.rect.width / 2) * cell.zoom,
    y: grid.y + (cell.rect.y + cell.rect.height / 2) * cell.zoom,
    headerY: grid.y + 10 * cell.zoom,
  }
}

const setEditable = (sheets: Page, editable: boolean) =>
  sheets.evaluate((editable) => {
    ;(window as unknown as DebugWindow).__genofficeDebug.univerAPI
      .getActiveWorkbook()
      .setEditable(editable)
  }, editable)

test('sheets: the column-header menu is usable after a formula-bar click on a read-only workbook', async () => {
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-header-menu-e2e-'))
  const launched = await launchShell({ onboardingSeen: true, videoDir: 'sheets-header-menu' })
  try {
    await launched.app.evaluate(({ app }, dir) => {
      app.setPath('documents', dir)
    }, scratch)
    await launched.page.locator('.quick-card').nth(1).click()
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    await sheets.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
      timeout: 30_000,
    })
    await sheets.waitForTimeout(1_500)

    const cell = await cellPoint(sheets, 1, 1)
    await sheets.mouse.click(cell.x, cell.y)

    // The state a large workbook is in while its sheet protection is read.
    await setEditable(sheets, false)
    const bar = (await sheets.locator('[data-u-comp="formula-bar"]').boundingBox())!
    await sheets.mouse.click(bar.x + bar.width / 2, bar.y + bar.height / 2)
    await setEditable(sheets, true)
    // A second click on the cell clicked above opens its editor, and closing
    // that editor resets the focus state this test is about.
    const elsewhere = await cellPoint(sheets, 8, 3)
    await sheets.mouse.click(elsewhere.x, elsewhere.y)
    await expect
      .poll(() =>
        sheets.evaluate(() => {
          const range = (window as unknown as DebugWindow).__genofficeDebug.univerAPI
            .getActiveWorkbook()
            .getActiveRange()
            ?.getRange()
          return range ? [range.startRow, range.startColumn] : null
        }),
      )
      .toEqual([8, 3])

    const column = await cellPoint(sheets, 0, 2)
    await sheets.mouse.click(column.x, column.headerY, { button: 'right' })
    const remove = sheets.getByRole('button', { name: 'Delete Selected Column' })
    await expect(remove).toBeVisible()
    await expect(remove).toBeEnabled()
    await expect(sheets.getByRole('button', { name: 'Hide Selected Column' })).toBeEnabled()
    await expect(sheets.getByRole('button', { name: 'Fit for data' })).toBeEnabled()
    await expect(sheets.getByText('cols left')).toBeVisible()
    await expect(
      sheets
        .locator('button:disabled, [aria-disabled="true"]')
        .filter({ hasText: /cols (left|right)/ }),
    ).toHaveCount(0)
    await sheets.keyboard.press('Escape')

    await sheets.mouse.click(cell.x, cell.y)
    await sheets.keyboard.type('42')
    await sheets.keyboard.press('Enter')
    await expect
      .poll(() =>
        sheets.evaluate(() =>
          (window as unknown as DebugWindow).__genofficeDebug.univerAPI
            .getActiveWorkbook()
            .getActiveSheet()
            .getRange(1, 1, 1, 1)
            .getRawValues(),
        ),
      )
      .toEqual([[42]])
  } finally {
    await closeAndSaveVideo(launched, 'sheets-header-menu')
  }
})
