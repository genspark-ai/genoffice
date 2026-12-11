/**
 * Insert Function shows the formula being built in its target cell
 * (genspark-ai/genoffice#3172), as Excel and WPS do: `=` while the catalog is
 * open, the call as the arguments are filled. It is drawn only: the stored
 * cell stays empty until OK, and Cancel leaves it as it was.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

process.env.GENOFFICE_DEBUG_HOOKS = '1'

/** run `body` with the active worksheet facade as `sheet` */
const debugSheet = (sheets: Page, body: string) =>
  sheets.evaluate((source) => {
    const debug = (
      window as unknown as {
        __genofficeDebug: { univerAPI: { getActiveWorkbook(): { getActiveSheet(): unknown } } }
      }
    ).__genofficeDebug
    const sheet = debug.univerAPI.getActiveWorkbook().getActiveSheet()
    return new Function('sheet', source)(sheet) as unknown
  }, body)

/** what A5 displays (the interceptor chain applied) and what it stores */
const a5 = (sheets: Page) =>
  debugSheet(
    sheets,
    `const shown = sheet.getSheet().getCell(4, 0)
     return { shown: shown?.v ?? null, formula: sheet.getRange(4, 0, 1, 1).getFormulas()[0][0] ?? '' }`,
  ) as Promise<{ shown: unknown; formula: string }>

test('the target cell shows the formula while Insert Function is open', async () => {
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-fn-preview-'))
  const launched = await launchShell({ onboardingSeen: true, videoDir: 'sheets-function-preview' })
  try {
    const { app, page } = launched
    await app.evaluate(({ app: electronApp }, dir) => {
      electronApp.setPath('documents', dir)
    }, scratch)
    await page.locator('.quick-card').nth(1).click()
    const sheets = await waitForPageWithUrl(app, '://sheets/')
    await sheets.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
      timeout: 30_000,
    })
    await sheets.waitForTimeout(1_500)
    const grid = await sheets.evaluate(() => {
      for (const canvas of document.querySelectorAll('canvas')) {
        const rect = canvas.getBoundingClientRect()
        if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
      }
      return null
    })
    if (!grid) throw new Error('worksheet canvas not found')
    await debugSheet(sheets, 'return sheet.getRange(0, 0, 3, 1).setValues([[1], [2], [3]])')
    await sheets.mouse.click(grid.x + 46 + 43, grid.y + 24 + 12)
    await debugSheet(sheets, 'sheet.getRange(4, 0, 1, 1).activate()')

    // the catalog is open: the cell shows "=", the stored cell is still empty
    await sheets.keyboard.press('Shift+F3')
    const insert = sheets.locator('.insert-function-dialog')
    await expect(insert).toBeVisible()
    await expect.poll(() => a5(sheets)).toEqual({ shown: '=', formula: '' })
    await sheets.screenshot({ path: test.info().outputPath('catalog.png') })

    // Cancel: the cell is as it was
    await insert.locator('.dialog-actions .secondary').click()
    await expect(insert).toBeHidden()
    await expect.poll(() => a5(sheets)).toEqual({ shown: null, formula: '' })

    // again, through to Function Arguments: the call follows the arguments
    await sheets.keyboard.press('Shift+F3')
    await expect(insert).toBeVisible()
    await insert.locator('input').first().fill('SUM')
    await insert
      .locator('.fn-row')
      .filter({ hasText: /^SUM\(/ })
      .first()
      .click()
    await insert.locator('.dialog-actions .primary-action').click()
    const args = sheets.locator('.function-args-dialog')
    await expect(args).toBeVisible()
    await expect.poll(() => a5(sheets)).toEqual({ shown: '=SUM()', formula: '' })
    await args.locator('#fn-arg-0').fill('A1:A3')
    await expect.poll(() => a5(sheets)).toEqual({ shown: '=SUM(A1:A3)', formula: '' })
    await sheets.screenshot({ path: test.info().outputPath('arguments.png') })

    // OK writes the formula; the cell shows its result
    await args.locator('.dialog-actions .primary-action').click()
    await expect(args).toBeHidden()
    await expect.poll(() => a5(sheets)).toEqual({ shown: 6, formula: '=SUM(A1:A3)' })
    await sheets.screenshot({ path: test.info().outputPath('written.png') })
  } finally {
    await closeAndSaveVideo(launched, 'sheets-function-preview')
  }
})
