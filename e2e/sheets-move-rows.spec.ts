import { test, expect } from '@playwright/test'
import { execSync } from 'node:child_process'
import { copyFile, mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import type { Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, screenshotPath } from './helpers'
import { pressCell, rowHeaderRect, type ScreenRect } from './sheets-grid'

// sheets-grid asks the grid engine where a cell is; exposed only under this env var
process.env.GENOFFICE_DEBUG_HOOKS = '1'

const FIXTURE = resolve(__dirname, '../apps/sheets/fixtures/generated/compatibility-basic.xlsx')

async function waitForWorkbook(page: Page): Promise<void> {
  await page.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
    timeout: 30_000,
  })
  await page.waitForTimeout(3_000)
}

/** what A1:A4 hold now */
function columnA(page: Page): Promise<unknown[]> {
  return page.evaluate(() => {
    interface Sheet {
      getRange(a1: string): { getValues(): unknown[][] }
    }
    const { univerAPI } = (
      window as unknown as {
        __genofficeDebug: { univerAPI: { getActiveWorkbook(): { getActiveSheet(): Sheet } } }
      }
    ).__genofficeDebug
    return univerAPI
      .getActiveWorkbook()
      .getActiveSheet()
      .getRange('A1:A4')
      .getValues()
      .map((row) => row[0])
  })
}

test.describe('sheets: whole-row move', () => {
  test('drag-moving a row persists the new order and undo restores it', async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-moverows-e2e-'))
    const workbook = join(scratch, 'move.xlsx')
    await copyFile(FIXTURE, workbook)

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-move-rows',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await waitForWorkbook(sheets)

      for (const [rowIndex, value] of ['one', 'two', 'three', 'four'].entries()) {
        await pressCell(sheets, rowIndex, 0)
        await sheets.keyboard.type(value, { delay: 30 })
        await sheets.keyboard.press('Enter')
      }

      const dragRowDown = async () => {
        // just above a row's lower edge: the drop goes below the row under the pointer
        const lowerPart = (rect: ScreenRect) => rect.y + rect.height * 0.9
        const row2 = await rowHeaderRect(sheets, 1)
        const row4 = await rowHeaderRect(sheets, 3)
        const header2 = { x: row2.x + row2.width / 2, y: row2.y + row2.height / 2 }
        await sheets.mouse.click(header2.x, header2.y)
        await sheets.waitForTimeout(300)
        await sheets.mouse.move(header2.x, header2.y)
        await sheets.mouse.down()
        await sheets.mouse.move(header2.x, lowerPart(row2), { steps: 4 })
        await sheets.mouse.move(header2.x, lowerPart(row4), { steps: 12 })
        await sheets.mouse.up()
        await sheets.waitForTimeout(800)
      }
      const savedOrder = async (expected: readonly string[]) => {
        await launched.app.evaluate(({ webContents }) => {
          const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
          wc?.send('menu:action', 'save')
        })
        await expect(() => {
          const xml = execSync(`unzip -p "${workbook}" xl/worksheets/sheet1.xml`).toString()
          const order = [...xml.matchAll(/<is><t[^>]*>(one|two|three|four)<\/t><\/is>/g)].map(
            (m) => m[1],
          )
          expect(order).toEqual(expected)
        }).toPass({ timeout: 20_000 })
      }

      // Move, then undo before saving: the inverse move cancels in the
      // journal and the file keeps the original order.
      await dragRowDown()
      await sheets.screenshot({ path: screenshotPath('move-rows-after-drag') })
      // without this the undo below would pass on a drag that moved nothing
      expect(await columnA(sheets)).toEqual(['one', 'three', 'four', 'two'])
      await pressCell(sheets, 0, 2)
      await sheets.keyboard.press('ControlOrMeta+z')
      await sheets.waitForTimeout(800)
      await sheets.screenshot({ path: screenshotPath('move-rows-after-undo') })
      await savedOrder(['one', 'two', 'three', 'four'])

      // Saving reopens the session; move again and save the new order.
      await waitForWorkbook(sheets)
      await dragRowDown()
      await savedOrder(['one', 'three', 'four', 'two'])
    } finally {
      await closeAndSaveVideo(launched, 'sheets-move-rows')
    }
  })
})
