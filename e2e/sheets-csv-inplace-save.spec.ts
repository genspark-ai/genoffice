import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { readdirSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { pressCell } from './sheets-grid'

// sheets-grid asks the grid engine where a cell is; exposed only under this env var
process.env.GENOFFICE_DEBUG_HOOKS = '1'

async function waitForWorkbook(page: Page): Promise<void> {
  await page.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
    timeout: 30_000,
  })
  await page.waitForTimeout(1_500)
}

test.describe('sheets: a CSV keeps its identity through Save', () => {
  test('blank-line CSV opens with one friendly notice and an open action', async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-empty-csv-e2e-'))
    const csvSource = join(scratch, 'empty.csv')
    await writeFile(csvSource, '\r\n'.repeat(5_927))

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-empty-csv',
      openFile: csvSource,
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await expect(sheets.locator('.csv-empty-notice')).toBeVisible({ timeout: 30_000 })
      await expect(sheets.getByText('The CSV file has no data.')).toHaveCount(1)
      await expect(
        sheets.locator('.csv-empty-notice').getByRole('button', { name: /^Open Workbook/ }),
      ).toBeVisible()
      const shell = await waitForPageWithUrl(launched.app, 'shell/out')
      await expect(shell.locator('.tab-title').filter({ hasText: 'empty.csv' })).toBeVisible()
      await expect(sheets.locator('.status-msg')).not.toContainText('Error invoking')
      await expect(sheets.locator('.status-bar')).not.toContainText('Error invoking')
    } finally {
      await closeAndSaveVideo(launched, 'sheets-empty-csv')
    }
  })

  test('Cmd+S writes the edit back to the original .csv', async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-csv-save-e2e-'))
    const csvSource = join(scratch, 'data.csv')
    await writeFile(csvSource, 'name,amount\r\nalpha,10\r\n')

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-csv-inplace-save',
      openFile: csvSource,
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await waitForWorkbook(sheets)

      await pressCell(sheets, 0, 0)
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('A1')
      await sheets.keyboard.type('Hello', { delay: 50 })
      await sheets.keyboard.press('Enter')

      // Answer the "keep this format?" question with the default: Continue as CSV.
      await launched.app.evaluate(({ dialog }) => {
        dialog.showMessageBox = (async () => ({
          response: 0,
          checkboxChecked: false,
        })) as never
      })

      // Save may be refused politely until the preload finishes — retry.
      await expect(async () => {
        await launched.app.evaluate(({ webContents }) => {
          const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
          wc?.send('menu:action', 'save')
        })
        const bytes = await readFile(csvSource)
        expect(bytes.subarray(3).toString('utf8')).toContain('Hello')
      }).toPass({ timeout: 30_000, intervals: [2_000] })

      const bytes = await readFile(csvSource)
      expect([bytes[0], bytes[1], bytes[2]]).toEqual([0xef, 0xbb, 0xbf])
      const text = bytes.subarray(3).toString('utf8')
      expect(text).toContain('Hello,amount')
      expect(text).toContain('alpha,10')
      // No Save As detour: the folder holds only the .csv, no stray .xlsx.
      expect(readdirSync(scratch)).toEqual(['data.csv'])
    } finally {
      await closeAndSaveVideo(launched, 'sheets-csv-inplace-save')
    }
  })
})
