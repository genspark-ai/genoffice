import { test, expect } from '@playwright/test'
import { copyFile, mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import type { Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { pressCell } from './sheets-grid'

// sheets-grid asks the grid engine where a cell is; exposed only under this env var
process.env.GENOFFICE_DEBUG_HOOKS = '1'

const FIXTURE = resolve(__dirname, '../apps/sheets/fixtures/generated/compatibility-basic.xlsx')

async function waitForWorkbook(page: Page, sheetName = 'Sheet1'): Promise<void> {
  await page.waitForFunction((name) => document.body.textContent?.includes(name), sheetName, {
    timeout: 30_000,
  })
  await page.waitForTimeout(1_500)
}

// The tab row cannot compress below its labels and used to outgrow a card of
// fixed width in locales with long ones (fr). The dialog is as wide as its
// content, so nothing may paint past its padding edge.
for (const lang of ['fr', 'en']) {
  test(`sheets: Format Cells dialog content stays inside the card (${lang})`, async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-fmtcells-e2e-'))
    const workbook = join(scratch, 'format-cells.xlsx')
    await copyFile(FIXTURE, workbook)

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: `sheets-format-cells-overflow-${lang}`,
      openFile: workbook,
      lang,
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await waitForWorkbook(sheets)

      // focus a grid cell, then open the dialog with its shortcut
      await pressCell(sheets, 0, 0)
      await sheets.waitForTimeout(400)
      await sheets.keyboard.press('Control+1')
      await sheets.waitForSelector('.cell-format-dialog', { timeout: 10_000 })

      // the currency category renders the widest pane (sample, symbol
      // dropdown, negative-numbers list)
      await sheets.locator('.fc-categories button').nth(2).click()
      await sheets.waitForTimeout(300)

      const report = await sheets.evaluate(() => {
        const card = document.querySelector('.cell-format-dialog')
        if (!card) return null
        const rect = card.getBoundingClientRect()
        const style = getComputedStyle(card)
        const innerRight =
          rect.right - parseFloat(style.paddingRight) - parseFloat(style.borderRightWidth)
        const parts: Record<string, number> = {}
        for (const [name, selector] of [
          ['tabs', '.dlg-tabs'],
          ['sample', '.fc-sample output'],
          ['negativesList', '.fc-negatives'],
          ['actions', '.modal-actions'],
        ] as const) {
          const el = card.querySelector(selector)
          if (el) parts[name] = el.getBoundingClientRect().right
        }
        return { innerRight, parts }
      })
      expect(report).not.toBeNull()
      const { innerRight, parts } = report!
      expect(Object.keys(parts)).toContain('tabs')
      for (const [name, right] of Object.entries(parts)) {
        expect(right, `${name} paints past the dialog card`).toBeLessThanOrEqual(innerRight + 1)
      }
    } finally {
      await closeAndSaveVideo(launched)
    }
  })
}
