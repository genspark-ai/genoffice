import { test, expect } from '@playwright/test'
import { execSync } from 'node:child_process'
import { copyFile, mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import type { Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, screenshotPath } from './helpers'

// the drag-select check reads the selection through Univer's Facade
process.env.GENOFFICE_DEBUG_HOOKS = '1'

const FIXTURE = resolve(__dirname, '../apps/sheets/fixtures/generated/compatibility-basic.xlsx')

async function waitForWorkbook(page: Page): Promise<void> {
  await page.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
    timeout: 30_000,
  })
  await page.waitForTimeout(1_500)
}

async function gridOrigin(page: Page): Promise<{ x: number; y: number }> {
  const grid = await page.evaluate(() => {
    for (const canvas of document.querySelectorAll('canvas')) {
      const rect = canvas.getBoundingClientRect()
      if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
    }
    return null
  })
  if (!grid) throw new Error('worksheet canvas not found')
  return { x: grid.x + 46, y: grid.y + 24 }
}

/// [startRow, startColumn, endRow, endColumn] of the active selection.
function activeRange(page: Page): Promise<number[] | null> {
  return page.evaluate(() => {
    const debug = (window as unknown as Record<string, unknown>).__genofficeDebug as {
      univerAPI: {
        getActiveWorkbook(): {
          getActiveRange(): {
            getRange(): { startRow: number; startColumn: number; endRow: number; endColumn: number }
          } | null
        }
      }
    }
    const range = debug.univerAPI.getActiveWorkbook().getActiveRange()?.getRange()
    return range ? [range.startRow, range.startColumn, range.endRow, range.endColumn] : null
  })
}

function sheetXml(workbook: string): string {
  return execSync(`unzip -p "${workbook}" xl/worksheets/sheet1.xml`).toString()
}

function saveWorkbook(app: Awaited<ReturnType<typeof launchShell>>['app']): Promise<void> {
  return app.evaluate(({ webContents }) => {
    const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
    wc?.send('menu:action', 'save')
  })
}

async function insertIconPicture(sheets: Page): Promise<void> {
  // The selected tab doubles as the collapse control, so only press it when
  // the band is showing another tab — pressing the active one folds the
  // ribbon away and the Icons button with it.
  const tab = sheets.getByRole('button', { name: 'Insert', exact: true })
  if (!(await tab.evaluate((button) => button.classList.contains('active')))) {
    await tab.click()
  }
  await sheets.getByRole('button', { name: 'Icons' }).click()
  const dialog = sheets.getByRole('dialog', { name: 'Icons' })
  await expect(dialog).toBeVisible()
  await dialog.locator('.icons-grid button').first().click()
  await expect(dialog).not.toBeVisible({ timeout: 10_000 })
  await expect(sheets.locator('.xlsx-image')).toBeVisible({ timeout: 15_000 })
}

test.describe('sheets: picture in cell', () => {
  test('embeds floating pictures, previews them, and round-trips Excel rich values', async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-cell-image-e2e-'))
    const workbook = join(scratch, 'cell-image.xlsx')
    await copyFile(FIXTURE, workbook)

    // ── session 1: embed a just-inserted picture, leave a second one in the
    //    file, save ──
    const first = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-cell-image',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(first.app, '://sheets/')
      await waitForWorkbook(sheets)
      const origin = await gridOrigin(sheets)
      const nameBox = sheets.locator('[data-u-comp="defined-name"] input')

      // A floating picture first (Insert → Icons renders one at A1).
      await insertIconPicture(sheets)
      const picture = sheets.locator('.xlsx-image')

      // A floating picture opens in the viewer too: double-click, or View
      // Image on its menu.
      const floatingViewer = sheets.getByRole('dialog', { name: 'Image viewer' })
      await picture.dblclick()
      await expect(floatingViewer).toBeVisible({ timeout: 10_000 })
      await sheets.screenshot({ path: screenshotPath('floating-image-viewer') })
      await sheets.keyboard.press('Escape')
      await expect(floatingViewer).toHaveCount(0)
      await picture.click({ button: 'right' })
      await sheets.getByRole('button', { name: 'View Image' }).click()
      await expect(floatingViewer).toBeVisible({ timeout: 10_000 })
      await sheets.keyboard.press('Escape')
      await expect(floatingViewer).toHaveCount(0)

      // Right-click → Embed Image in Cell.
      await picture.click({ button: 'right' })
      await sheets.getByRole('button', { name: 'Embed Image in Cell' }).click()

      // The floating picture is gone; the cell shows the picture instead.
      await expect(picture).toHaveCount(0)
      const cellImage = sheets.locator('.xlsx-cell-image')
      await expect(cellImage).toBeVisible({ timeout: 10_000 })
      await sheets.screenshot({ path: screenshotPath('cell-image-embedded') })

      // Double-click opens the zoomable viewer; Escape closes it.
      const box = await cellImage.boundingBox()
      if (!box) throw new Error('cell picture overlay has no box')
      await sheets.mouse.dblclick(box.x + box.width / 2, box.y + box.height / 2)
      const viewer = sheets.getByRole('dialog', { name: 'Image viewer' })
      await expect(viewer).toBeVisible({ timeout: 10_000 })
      // The viewer covers the window and centres the picture in it.
      await expect(viewer).toHaveCSS('position', 'fixed')
      const shown = viewer.locator('.gs-imgview-img')
      await expect(shown).toBeVisible()
      await expect(async () => {
        const frame = await shown.boundingBox()
        const size = await sheets.evaluate(() => ({ w: innerWidth, h: innerHeight }))
        if (!frame) throw new Error('viewer picture has no box')
        expect(Math.abs(frame.x + frame.width / 2 - size.w / 2)).toBeLessThan(2)
        expect(Math.abs(frame.y + frame.height / 2 - size.h / 2)).toBeLessThan(2)
      }).toPass({ timeout: 5_000 })
      await sheets.screenshot({ path: screenshotPath('cell-image-viewer') })
      await sheets.keyboard.press('Escape')
      await expect(viewer).toHaveCount(0)

      // A second picture, anchored to E5, stays a floating file picture.
      await sheets.mouse.click(origin.x + 74 * 4 + 37, origin.y + 20 * 4 + 10)
      await expect(nameBox).toHaveValue('E5')
      await insertIconPicture(sheets)
      await expect(picture).toHaveCount(1)

      // Saving writes Excel's rich-value parts and the vm-marked host cell.
      await saveWorkbook(first.app)
      await expect(() => {
        expect(sheetXml(workbook)).toMatch(/r="A1"[^>]*t="e" vm="1"/)
      }).toPass({ timeout: 20_000 })
      const listing = execSync(`unzip -l "${workbook}"`).toString()
      expect(listing).toContain('xl/metadata.xml')
      expect(listing).toContain('xl/richData/rdrichvalue.xml')
      expect(listing).toContain('xl/richData/rdrichvaluestructure.xml')
      expect(listing).toContain('xl/richData/richValueRel.xml')
      expect(listing).toContain('xl/media/')
      // The second picture is still a drawing in the file.
      expect(listing).toContain('xl/drawings/')
    } finally {
      await closeAndSaveVideo(first, 'sheets-cell-image')
    }

    // ── session 2: reopen; the cell picture renders from the file's rich
    //    data, and the file's floating picture embeds too ──
    const second = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-cell-image-reopen',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(second.app, '://sheets/')
      await waitForWorkbook(sheets)

      const cellImage = sheets.locator('.xlsx-cell-image')
      await expect(cellImage).toBeVisible({ timeout: 15_000 })
      expect(
        await cellImage.locator('img').evaluate((img: HTMLImageElement) => img.naturalWidth),
      ).toBeGreaterThan(0)

      // The file's floating picture embeds through the media IPC.
      const picture = sheets.locator('.xlsx-image')
      await expect(picture).toBeVisible({ timeout: 15_000 })
      await picture.click({ button: 'right' })
      await sheets.getByRole('button', { name: 'Embed Image in Cell' }).click()
      await expect(picture).toHaveCount(0)
      await expect(cellImage).toHaveCount(2)

      await saveWorkbook(second.app)
      await expect(() => {
        expect(sheetXml(workbook)).toMatch(/r="E5"[^>]*t="e" vm="2"/)
      }).toPass({ timeout: 20_000 })
    } finally {
      await closeAndSaveVideo(second, 'sheets-cell-image-reopen')
    }

    // ── session 3: both pictures render from the saved file ──
    const third = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-cell-image-final',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(third.app, '://sheets/')
      await waitForWorkbook(sheets)

      const cellImage = sheets.locator('.xlsx-cell-image')
      await expect(cellImage).toHaveCount(2, { timeout: 15_000 })
      for (const image of await cellImage.locator('img').all()) {
        expect(await image.evaluate((img: HTMLImageElement) => img.naturalWidth)).toBeGreaterThan(0)
      }
      await sheets.screenshot({ path: screenshotPath('cell-image-reopened') })
    } finally {
      await closeAndSaveVideo(third, 'sheets-cell-image-final')
    }
  })

  test('clearing or overwriting a cell removes its picture (genoffice#3216)', async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-cell-image-clear-e2e-'))
    const workbook = join(scratch, 'cell-image-clear.xlsx')
    await copyFile(FIXTURE, workbook)
    const cellCentre = (origin: { x: number; y: number }, column: number, row: number) =>
      [origin.x + 74 * column + 37, origin.y + 20 * row + 10] as const

    // ── session 1: a picture placed this session ──
    const first = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-cell-image-clear',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(first.app, '://sheets/')
      await waitForWorkbook(sheets)
      const origin = await gridOrigin(sheets)
      const nameBox = sheets.locator('[data-u-comp="defined-name"] input')
      const picture = sheets.locator('.xlsx-image')
      const cellImage = sheets.locator('.xlsx-cell-image')

      await insertIconPicture(sheets)
      await picture.click({ button: 'right' })
      await sheets.getByRole('button', { name: 'Embed Image in Cell' }).click()
      await expect(cellImage).toHaveCount(1, { timeout: 10_000 })

      // A click on the picture cell selects it; a drag from it extends.
      await sheets.mouse.click(...cellCentre(origin, 2, 2))
      await expect(nameBox).toHaveValue('C3')
      await sheets.mouse.click(...cellCentre(origin, 0, 0))
      await expect(nameBox).toHaveValue('A1')
      await sheets.mouse.click(...cellCentre(origin, 2, 2))
      await sheets.mouse.move(...cellCentre(origin, 0, 0))
      await sheets.mouse.down()
      await sheets.mouse.move(...cellCentre(origin, 1, 1), { steps: 5 })
      await sheets.mouse.up()
      await expect.poll(() => activeRange(sheets)).toEqual([0, 0, 1, 1])

      await sheets.mouse.click(...cellCentre(origin, 1, 0))
      await sheets.keyboard.press('ArrowLeft')
      await expect(nameBox).toHaveValue('A1')
      await sheets.keyboard.press('Delete')
      await expect(cellImage).toHaveCount(0, { timeout: 10_000 })
      await sheets.keyboard.press('ControlOrMeta+z')
      await expect(cellImage).toHaveCount(1, { timeout: 10_000 })
      await sheets.keyboard.press('ControlOrMeta+y')
      await expect(cellImage).toHaveCount(0, { timeout: 10_000 })
      await sheets.keyboard.press('ControlOrMeta+z')
      await expect(cellImage).toHaveCount(1, { timeout: 10_000 })

      // A second picture in E5, so the file carries two.
      await sheets.mouse.click(...cellCentre(origin, 4, 4))
      await expect(nameBox).toHaveValue('E5')
      await insertIconPicture(sheets)
      await picture.click({ button: 'right' })
      await sheets.getByRole('button', { name: 'Embed Image in Cell' }).click()
      await expect(cellImage).toHaveCount(2, { timeout: 10_000 })

      await saveWorkbook(first.app)
      await expect(() => {
        const xml = sheetXml(workbook)
        expect(xml).toMatch(/r="A1"[^>]*vm="/)
        expect(xml).toMatch(/r="E5"[^>]*vm="/)
      }).toPass({ timeout: 20_000 })
    } finally {
      await closeAndSaveVideo(first, 'sheets-cell-image-clear')
    }

    // ── session 2: the same pictures, now read from the file ──
    const second = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-cell-image-clear-file',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(second.app, '://sheets/')
      await waitForWorkbook(sheets)
      const origin = await gridOrigin(sheets)
      const nameBox = sheets.locator('[data-u-comp="defined-name"] input')
      const cellImage = sheets.locator('.xlsx-cell-image')
      await expect(cellImage).toHaveCount(2, { timeout: 15_000 })

      await sheets.mouse.click(...cellCentre(origin, 3, 4))
      await sheets.keyboard.press('ArrowRight')
      await expect(nameBox).toHaveValue('E5')
      await sheets.keyboard.press('Delete')
      await expect(cellImage).toHaveCount(1, { timeout: 10_000 })

      await saveWorkbook(second.app)
      await expect(() => {
        const xml = sheetXml(workbook)
        expect(xml).not.toMatch(/r="E5"[^>]*vm="/)
        expect(xml).toMatch(/r="A1"[^>]*vm="/)
      }).toPass({ timeout: 20_000 })
      await expect(cellImage).toHaveCount(1, { timeout: 15_000 })

      // A typed value replaces the picture.
      await sheets.mouse.click(...cellCentre(origin, 1, 0))
      await sheets.keyboard.press('ArrowLeft')
      await expect(nameBox).toHaveValue('A1')
      await sheets.keyboard.type('hello', { delay: 50 })
      await sheets.keyboard.press('Enter')
      await expect(cellImage).toHaveCount(0, { timeout: 10_000 })
      await sheets.screenshot({ path: screenshotPath('cell-image-cleared') })

      await saveWorkbook(second.app)
      await expect(() => {
        expect(sheetXml(workbook)).not.toMatch(/vm="/)
      }).toPass({ timeout: 20_000 })
    } finally {
      await closeAndSaveVideo(second, 'sheets-cell-image-clear-file')
    }
  })

  test('a picture in a cell converts to a floating picture (genoffice#3270)', async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-cell-image-float-e2e-'))
    const workbook = join(scratch, 'cell-image-float.xlsx')
    await copyFile(FIXTURE, workbook)

    // ── session 1: put a picture in A1 and save it into the file ──
    const first = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-cell-image-float',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(first.app, '://sheets/')
      await waitForWorkbook(sheets)
      await insertIconPicture(sheets)
      await sheets.locator('.xlsx-image').click({ button: 'right' })
      await sheets.getByRole('button', { name: 'Embed Image in Cell' }).click()
      await expect(sheets.locator('.xlsx-cell-image')).toHaveCount(1, { timeout: 10_000 })
      await saveWorkbook(first.app)
      await expect(() => {
        expect(sheetXml(workbook)).toMatch(/r="A1"[^>]*vm="/)
      }).toPass({ timeout: 20_000 })
    } finally {
      await closeAndSaveVideo(first, 'sheets-cell-image-float')
    }

    // ── session 2: the file's picture leaves its cell, undo puts it back ──
    const second = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-cell-image-float-file',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(second.app, '://sheets/')
      await waitForWorkbook(sheets)
      const origin = await gridOrigin(sheets)
      const picture = sheets.locator('.xlsx-image')
      const cellImage = sheets.locator('.xlsx-cell-image')
      await expect(cellImage).toHaveCount(1, { timeout: 15_000 })
      const before = await cellImage.boundingBox()
      await sheets.screenshot({ path: screenshotPath('sheets-cell-image-before-float') })

      const convert = async (): Promise<void> => {
        const box = await cellImage.boundingBox()
        if (!box) throw new Error('cell picture not shown')
        const centre = [box.x + box.width / 2, box.y + box.height / 2] as const
        await sheets.mouse.click(...centre)
        await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('A1')
        await sheets.mouse.click(...centre, { button: 'right' })
        await sheets.getByText('Convert to Floating Image', { exact: true }).click()
        await expect(cellImage).toHaveCount(0, { timeout: 10_000 })
        await expect(picture).toHaveCount(1)
      }
      await convert()
      // The picture stays where the cell showed it.
      const after = await picture.boundingBox()
      const centre = (box: { x: number; y: number; width: number; height: number } | null) =>
        box ? [box.x + box.width / 2, box.y + box.height / 2] : [Number.NaN, Number.NaN]
      const [beforeX = 0, beforeY = 0] = centre(before)
      const [afterX = 0, afterY = 0] = centre(after)
      expect(Math.abs(afterX - beforeX)).toBeLessThan(2)
      expect(Math.abs(afterY - beforeY)).toBeLessThan(2)
      // The cell overlay sits a little inside the gridlines.
      expect(after?.width ?? 0).toBeLessThanOrEqual((before?.width ?? 0) + 4)
      expect(after?.height ?? 0).toBeLessThanOrEqual((before?.height ?? 0) + 4)
      await sheets.screenshot({ path: screenshotPath('sheets-cell-image-floated') })

      await sheets.mouse.click(origin.x + 74 * 4 + 37, origin.y + 20 * 6 + 10)
      await sheets.keyboard.press('ControlOrMeta+z')
      await expect(cellImage).toHaveCount(1, { timeout: 10_000 })
      await expect(picture).toHaveCount(0)
      await convert()

      await saveWorkbook(second.app)
      await expect(() => {
        const xml = sheetXml(workbook)
        expect(xml).not.toMatch(/r="A1"[^>]*vm="/)
        expect(xml).toContain('<drawing ')
      }).toPass({ timeout: 20_000 })
    } finally {
      await closeAndSaveVideo(second, 'sheets-cell-image-float-file')
    }

    // ── session 3: the saved file reopens with a floating picture only ──
    const third = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-cell-image-float-reopen',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(third.app, '://sheets/')
      await waitForWorkbook(sheets)
      await expect(sheets.locator('.xlsx-image')).toHaveCount(1, { timeout: 15_000 })
      await expect(sheets.locator('.xlsx-cell-image')).toHaveCount(0)
    } finally {
      await closeAndSaveVideo(third, 'sheets-cell-image-float-reopen')
    }
  })
})
