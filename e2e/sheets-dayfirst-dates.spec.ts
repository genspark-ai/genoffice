import { test, expect } from '@playwright/test'
import { execSync } from 'node:child_process'
import { mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, screenshotPath } from './helpers'

/**
 * Day-first regions (Brazil, most of Europe): a typed 10/12/2026 is
 * 10 December, 20/12/2026 is a date (not text), and the cell format follows
 * the region's order; the saved file keeps plain serials with a date format.
 */
test.describe('sheets: day-first date entry', () => {
  test('a dd/mm/yyyy region types dates day-first and saves correct serials', async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-sheets-dayfirst-'))
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-dayfirst-dates',
      env: { GENOFFICE_NUMBER_LOCALE: 'pt-BR' },
    })
    try {
      const { app, page } = launched
      await app.evaluate(({ app: electronApp }, dir) => {
        electronApp.setPath('documents', dir)
      }, scratch)
      const workbook = join(scratch, 'dayfirst.xlsx')
      await app.evaluate(({ dialog }, target) => {
        dialog.showSaveDialog = async () => ({ canceled: false, filePath: target })
      }, workbook)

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
      await sheets.mouse.click(grid.x + 46 + 43, grid.y + 24 + 12)
      const nameBox = sheets.locator('[data-u-comp="defined-name"] input')
      await expect(nameBox).toHaveValue('A1')
      // 10/12/2026 = 10 December (ambiguous day), 20/12/2026 only parses
      // day-first, 10/12 has no year, 12/20/2026 falls back month-first
      for (const typed of ['10/12/2026', '20/12/2026', '10/12', '12/20/2026']) {
        await sheets.keyboard.type(typed, { delay: 40 })
        await sheets.keyboard.press('Enter')
      }
      await expect(nameBox).toHaveValue('A5')

      // re-entering the date cell shows its day-first text and commits unchanged
      await sheets.mouse.click(grid.x + 46 + 43, grid.y + 24 + 12)
      await expect(nameBox).toHaveValue('A1')
      await sheets.keyboard.press('F2')
      await sheets.screenshot({ path: screenshotPath('sheets-dayfirst-dates-editing') })
      await sheets.keyboard.press('Enter')
      await sheets.waitForTimeout(1_000)
      await sheets.screenshot({ path: screenshotPath('sheets-dayfirst-dates-typed') })

      await app.evaluate(({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        wc?.send('menu:action', 'save')
      })
      await expect(() => {
        const xml = execSync(`unzip -p "${workbook}" xl/worksheets/sheet1.xml`).toString()
        const styles = execSync(`unzip -p "${workbook}" xl/styles.xml`).toString()
        const cell = (ref: string) =>
          new RegExp(`<c r="${ref}"[^>]*>(.*?)</c>`).exec(xml)?.[1] ?? ''
        // 2026-12-10 = 46366, 2026-12-20 = 46376 (1900 date system)
        expect(cell('A1')).toBe('<v>46366</v>')
        expect(cell('A2')).toBe('<v>46376</v>')
        // day/month without a year lands on 10 December of the current year
        const dec10 = Date.UTC(new Date().getFullYear(), 11, 10) / 86400000 + 25569
        expect(cell('A3')).toBe(`<v>${dec10}</v>`)
        // the month-first text still parses as its own date, never swapped
        expect(cell('A4')).toBe('<v>46376</v>')
        // the region short date maps back to the locale-reactive builtin 14
        const a1Style = /<c r="A1" s="(\d+)"/.exec(xml)?.[1]
        expect(a1Style).toBeTruthy()
        const xfs = [...styles.matchAll(/<xf [^>]*numFmtId="(\d+)"[^>]*applyNumberFormat="1"/g)]
        expect(xfs.length).toBeGreaterThan(0)
        expect(styles).toContain('numFmtId="14"')
      }).toPass({ timeout: 15_000 })
    } finally {
      await closeAndSaveVideo(launched, 'sheets-dayfirst-dates')
    }
  })
})
