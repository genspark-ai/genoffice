import { test, expect } from '@playwright/test'
import { execSync } from 'node:child_process'
import { mkdtemp, readdir } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { cellCentre, pressCell } from './sheets-grid'

process.env.GENOFFICE_DEBUG_HOOKS = '1'

// genoffice#3528: a picture pasted from the right-click menu or into a cell being
// edited was the engine's own, which no save writes; the ribbon's Paste did nothing
test('a picture pasted from the ribbon, the right-click menu or into an open cell is saved', async () => {
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-paste-picture-'))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-paste-picture-routes',
  })
  try {
    const { app, page } = launched
    await app.evaluate(({ app: electronApp }, dir) => {
      electronApp.setPath('documents', dir)
    }, scratch)
    const saveDir = join(scratch, 'GenOffice')
    await app.evaluate(
      ({ dialog }, target) => {
        dialog.showSaveDialog = async () => ({ canceled: false, filePath: target })
      },
      join(saveDir, 'pictures.xlsx'),
    )
    await expect(page.locator('.quick-card').nth(1)).toContainText('AI Sheets')
    await page.locator('.quick-card').nth(1).click()
    const sheets = await waitForPageWithUrl(app, '://sheets/')
    await sheets.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
      timeout: 30_000,
    })
    await sheets.waitForTimeout(1_500)

    await app.evaluate(({ clipboard, nativeImage }) => {
      const pixel =
        'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
      clipboard.writeImage(nativeImage.createFromDataURL(pixel).resize({ width: 120, height: 80 }))
    })
    const pictures = sheets.locator('.xlsx-image')

    await pressCell(sheets, 1, 1)
    await sheets.getByRole('button', { name: 'Paste', exact: true }).click()
    await expect(pictures).toHaveCount(1, { timeout: 10_000 })

    await pressCell(sheets, 12, 1)
    await pressCell(sheets, 12, 1, { button: 'right' })
    await sheets
      .locator('.univer-popup')
      .getByRole('button', { name: 'Paste', exact: true })
      .click({ timeout: 8_000 })
    await expect(pictures).toHaveCount(2, { timeout: 10_000 })

    const { x, y } = await cellCentre(sheets, 24, 1)
    await sheets.mouse.dblclick(x, y)
    await sheets.waitForTimeout(500)
    await sheets.keyboard.press('ControlOrMeta+v')
    await expect(pictures).toHaveCount(3, { timeout: 10_000 })
    await sheets.keyboard.press('Enter')

    // the ribbon's Paste again, now with a cell open: no paste event there either
    const pasteIntoOpenCell = async (row: number): Promise<void> => {
      await pressCell(sheets, row, 6)
      await sheets.keyboard.press('F2')
      await sheets.waitForTimeout(500)
      await sheets.getByRole('button', { name: 'Paste', exact: true }).click()
      await sheets.waitForTimeout(500)
      await sheets.keyboard.press('Enter')
    }
    await pasteIntoOpenCell(1)
    await expect(pictures).toHaveCount(4, { timeout: 10_000 })
    await app.evaluate(({ clipboard }) => {
      const pixel =
        'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
      clipboard.write({ text: 'left right', html: `<p>left <img src="${pixel}"> right</p>` })
    })
    await pasteIntoOpenCell(12)

    const cell = await sheets.evaluate(() => {
      const debug = (window as unknown as Record<string, unknown>).__genofficeDebug as {
        univerAPI: {
          getActiveWorkbook(): {
            getActiveSheet(): {
              getRange(
                row: number,
                column: number,
                rows: number,
                columns: number,
              ): {
                getCellData(): { p?: unknown } | null
              }
            }
          }
        }
      }
      return debug.univerAPI
        .getActiveWorkbook()
        .getActiveSheet()
        .getRange(24, 1, 1, 1)
        .getCellData()
    })
    expect(cell?.p).toBeUndefined()

    await app.evaluate(({ webContents }) => {
      const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
      wc?.send('menu:action', 'save')
    })
    await expect(async () => {
      const files = (await readdir(saveDir)).filter((f) => f.endsWith('.xlsx'))
      expect(files).toHaveLength(1)
      const listing = execSync(`unzip -Z1 "${join(saveDir, files[0])}"`).toString()
      expect(listing.match(/^xl\/media\//gm)).toHaveLength(4)
      const sheet = execSync(
        `unzip -p "${join(saveDir, files[0])}" xl/worksheets/sheet1.xml`,
      ).toString()
      expect(sheet).toContain('left right')
      expect(sheet).not.toContain('_x0008_')
    }).toPass({ timeout: 15_000 })
  } finally {
    await closeAndSaveVideo(launched, 'sheets-paste-picture-routes')
  }
})
