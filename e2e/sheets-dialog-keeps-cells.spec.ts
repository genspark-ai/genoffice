/**
 * A press beside a dialog leaves it open and the focus on the page. Backspace and Delete then
 * belong to the dialog, not to the cells selected behind it, and so does Undo of the application
 * menu.
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { cellCentre, pressCell } from './sheets-grid'

process.env.GENOFFICE_DEBUG_HOOKS = '1'

/** what A1:A2 hold */
const cells = (page: Page) =>
  page.evaluate(() => {
    const api = (window as unknown as { __genofficeDebug: { univerAPI: any } }).__genofficeDebug
      .univerAPI
    return api.getActiveWorkbook().getActiveSheet().getRange(0, 0, 2, 1).getValues().flat()
  })

const menuUndo = (app: ElectronApplication): Promise<boolean> =>
  app.evaluate(({ Menu }) => {
    const edit = Menu.getApplicationMenu()?.items.find((item) => item.label === 'Edit')
    const undo = edit?.submenu?.items.find((item) => item.label === 'Undo')
    undo?.click()
    return undo !== undefined
  })

test('Backspace, Delete and Undo behind an open dialog leave the cells alone', async () => {
  test.setTimeout(120_000)
  const workbook = join(await mkdtemp(join(tmpdir(), 'genoffice-dialog-cells-')), 'cells.csv')
  await writeFile(workbook, 'alpha\nbeta\n')
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-dialog-keeps-cells',
    openFile: workbook,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://sheets/')
    await page.waitForFunction(
      () => (window as unknown as { __genofficeDebug?: unknown }).__genofficeDebug !== undefined,
      null,
      { timeout: 30_000 },
    )
    await expect.poll(() => cells(page).catch(() => null)).toEqual(['alpha', 'beta'])
    await page.waitForTimeout(1_500)

    await pressCell(page, 0, 0)
    const last = await cellCentre(page, 1, 0)
    await page.keyboard.down('Shift')
    await page.mouse.click(last.x, last.y)
    await page.keyboard.up('Shift')
    await page.waitForTimeout(400)

    await page.keyboard.press('Control+g')
    const dialog = page.getByRole('dialog', { name: 'Go To' })
    await expect(dialog).toBeVisible()
    await page.mouse.click(8, 300)
    await expect(dialog).toBeVisible()
    for (const key of ['Backspace', 'Delete']) {
      await page.keyboard.press(key)
      await page.waitForTimeout(300)
      expect(await cells(page), key).toEqual(['alpha', 'beta'])
    }

    // with the dialog closed the key clears the whole selection again
    await page.keyboard.press('Escape')
    await expect(dialog).toBeHidden()
    await page.keyboard.press('Delete')
    await expect.poll(async () => (await cells(page)).filter(Boolean)).toEqual([])

    // behind a dialog the menu does not undo that
    await page.keyboard.press('Control+g')
    await expect(dialog).toBeVisible()
    await page.mouse.click(8, 300)
    await expect(dialog).toBeVisible()
    expect(await menuUndo(launched.app)).toBe(true)
    await page.waitForTimeout(500)
    expect((await cells(page)).filter(Boolean), 'Undo').toEqual([])
    await page.keyboard.press('Escape')
    await expect(dialog).toBeHidden()
    await menuUndo(launched.app)
    await expect.poll(() => cells(page)).toEqual(['alpha', 'beta'])
  } finally {
    await closeAndSaveVideo(launched, 'sheets-dialog-keeps-cells')
  }
})
