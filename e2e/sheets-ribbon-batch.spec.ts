import { test, expect } from '@playwright/test'
import { execSync } from 'node:child_process'
import { copyFile, mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import type { Locator, Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, screenshotPath } from './helpers'
import { cellCentre, cellRect } from './sheets-grid'

// the cell positions are read through Univer's Facade
process.env.GENOFFICE_DEBUG_HOOKS = '1'

/// A narrow window folds ribbon groups into one button (Excel's ribbon
/// scaling); open the control's group first when it is folded away.
async function reveal(sheets: Page, control: Locator): Promise<Locator> {
  // The groups fold in the frame after a tab switch. Asked before that, a
  // control that is about to be folded away still counts as visible.
  await control.waitFor({ state: 'attached' })
  await sheets.evaluate(
    () => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
  )
  if (await control.isVisible()) return control
  await sheets.locator('.ribbon-group', { has: control }).locator('.ribbon-group-fold').click()
  return control
}

const FIXTURE = resolve(__dirname, '../apps/sheets/fixtures/generated/compatibility-basic.xlsx')

async function waitForWorkbook(page: Page): Promise<void> {
  await page.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
    timeout: 30_000,
  })
  await page.waitForTimeout(1_500)
}

function sheetXml(workbookPath: string): string {
  return execSync(`unzip -p "${workbookPath}" xl/worksheets/sheet1.xml`).toString()
}

test.describe('sheets: ribbon batch-1 features', () => {
  test('Data Tools stays usable at normal and folded widths and rejects unequal ranges', async () => {
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-data-tools',
      openFile: FIXTURE,
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await waitForWorkbook(sheets)
      await sheets.getByRole('button', { name: 'Data', exact: true }).click()
      const tools = sheets.locator('[data-group="appGroupDataTools"]')
      const remove = sheets.locator('button[data-tip="Remove Duplicates"]')
      const compare = sheets.locator('button[data-tip="Compare Data"]')
      await launched.app.evaluate(({ BrowserWindow }) => {
        for (const win of BrowserWindow.getAllWindows()) win.setContentSize(760, 800)
      })
      await expect(tools).toHaveClass(/ribbon-collapsed/)
      await (await reveal(sheets, remove)).click()
      const dedupe = sheets.getByRole('dialog', { name: 'Remove Duplicates' })
      await dedupe.getByRole('button', { name: 'Cancel' }).click()
      await (await reveal(sheets, compare)).click()
      const dialog = sheets.getByRole('dialog', { name: 'Compare Data' })
      await dialog.getByLabel('Range 1').fill('A1:B3')
      await dialog.getByLabel('Range 2').fill('C1:C3')
      await dialog.getByRole('button', { name: 'OK' }).click()
      await expect(dialog).toContainText('Select two ranges with the same number of columns.')
      await expect(dialog.getByLabel('Range 1')).toHaveValue('A1:B3')
      await dialog.getByRole('button', { name: 'Cancel' }).click()
      await launched.app.evaluate(({ BrowserWindow }) => {
        for (const win of BrowserWindow.getAllWindows()) win.setContentSize(1280, 800)
      })
      await expect(tools).not.toHaveClass(/ribbon-collapsed/)
      await expect(remove).toBeVisible()
      await expect(compare).toBeVisible()
      await expect(tools.locator('button[data-tip="Highlight Duplicates"]')).toBeVisible()
    } finally {
      await closeAndSaveVideo(launched, 'sheets-data-tools')
    }
  })

  test('a folded group opened in a narrow window stays closed after the window widens and narrows again', async () => {
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-ribbon-fold-resize',
      openFile: FIXTURE,
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await waitForWorkbook(sheets)
      const setWidth = (width: number): Promise<void> =>
        launched.app.evaluate(({ BrowserWindow }, w) => {
          for (const win of BrowserWindow.getAllWindows()) win.setContentSize(w, 800)
        }, width)
      const folded = (): Promise<string[]> =>
        sheets
          .locator('.ribbon-group.ribbon-collapsed[data-group]:visible')
          .evaluateAll((groups) => groups.map((group) => group.getAttribute('data-group') ?? ''))

      await setWidth(1600)
      await sheets.waitForTimeout(500)
      const foldedWide = await folded()
      await setWidth(760)
      let id: string | undefined
      await expect
        .poll(async () => (id = (await folded()).find((key) => !foldedWide.includes(key))))
        .toBeTruthy()
      const group = sheets.locator(`.ribbon-group[data-group="${id}"]:visible`)

      await group.locator('.ribbon-group-fold').click()
      await expect(group).toHaveAttribute('data-group-open', /.*/)
      await setWidth(1600)
      await expect(group).not.toHaveClass(/ribbon-collapsed/)
      await expect(group).not.toHaveAttribute('data-group-open', /.*/)
      await setWidth(760)
      await expect(group).toHaveClass(/ribbon-collapsed/)
      await expect(group).not.toHaveAttribute('data-group-open', /.*/)
    } finally {
      await closeAndSaveVideo(launched, 'sheets-ribbon-fold-resize')
    }
  })

  test('headings toggle, zoom to selection, names, watch window, calc options', async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-ribbon-e2e-'))
    const workbook = join(scratch, 'ribbon-batch.xlsx')
    await copyFile(FIXTURE, workbook)

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-ribbon-batch',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await waitForWorkbook(sheets)
      const status = sheets.locator('.status-msg')

      // ── Formulas > Create from Selection: drag A1:B3, create names from top row ──
      const a1 = await cellCentre(sheets, 0, 0)
      const b3 = await cellCentre(sheets, 2, 1)
      await sheets.mouse.move(a1.x, a1.y)
      await sheets.mouse.down()
      await sheets.mouse.move(b3.x, b3.y, { steps: 8 })
      await sheets.mouse.up()
      await sheets.getByRole('button', { name: 'Formulas', exact: true }).click()
      await (
        await reveal(
          sheets,
          sheets.locator('span.styles-row', { hasText: 'Create from Selection' }),
        )
      ).click()
      await sheets.getByRole('option', { name: 'From top row' }).click()
      await expect(status).toContainText('Created 2 names', { timeout: 5_000 })

      // ── Use in Formula lists the new names ──
      await (
        await reveal(sheets, sheets.locator('span.styles-row', { hasText: 'Use in Formula' }))
      ).click()
      await expect(sheets.getByRole('listbox')).toBeVisible()
      await sheets.keyboard.press('Escape')

      // ── Watch Window: open, add the selection, a row appears ──
      await sheets.getByRole('button', { name: 'Watch Window' }).click()
      const watch = sheets.getByRole('dialog', { name: 'Watch Window' })
      await expect(watch).toBeVisible()
      await watch.getByRole('button', { name: 'Add watch' }).click()
      await expect(watch.locator('tbody tr')).toHaveCount(6)
      await sheets.screenshot({ path: screenshotPath('sheets-watch-window') })

      // ── Calculation Options: switch to manual, then Calculate Now ──
      await sheets.locator('.ribbon-tool', { hasText: 'Calculation Options' }).click()
      await sheets.getByRole('option', { name: /Manual/ }).click()
      await expect(status).toContainText('Manual calculation on')
      await sheets.locator('button.styles-row', { hasText: 'Calculate Now' }).click()
      await expect(status).toContainText('Recalculated.')
      await sheets.locator('.ribbon-tool', { hasText: 'Calculation Options' }).click()
      await sheets.getByRole('option', { name: /Automatic/ }).click()

      // ── View > Zoom to Selection reports the new zoom ──
      await sheets.getByRole('button', { name: 'View', exact: true }).click()
      await sheets.getByRole('button', { name: 'Zoom to Selection' }).click()
      await expect(status).toContainText('%')

      // ── View > Headings toggle persists as showRowColHeaders="0" on save ──
      await sheets.locator('button.check-item', { hasText: 'Headings' }).click()
      await expect(status).toContainText('Headings hidden.')
      await sheets.screenshot({ path: screenshotPath('sheets-headings-hidden') })
      await launched.app.evaluate(({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        wc?.send('menu:action', 'save')
      })
      await expect(() => {
        expect(sheetXml(workbook)).toContain('showRowColHeaders="0"')
      }).toPass({ timeout: 15_000 })
    } finally {
      await closeAndSaveVideo(launched, 'sheets-ribbon-batch')
    }

    // ── reopen: headers stay hidden (loads through the snapshot path) ──
    const second = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-ribbon-reopen',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(second.app, '://sheets/')
      await waitForWorkbook(sheets)
      await sheets.getByRole('button', { name: 'View', exact: true }).click()
      const headingsBox = sheets
        .locator('button.check-item', { hasText: 'Headings' })
        .locator('.check-box')
      await expect(headingsBox).not.toHaveClass(/\bon\b/)
      await sheets.screenshot({ path: screenshotPath('sheets-headings-reopen') })
    } finally {
      await closeAndSaveVideo(second, 'sheets-ribbon-reopen')
    }
  })
})

test.describe('sheets: ribbon batch-2 features', () => {
  test('error checking, goal seek, refresh all', async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-ribbon2-e2e-'))
    const workbook = join(scratch, 'ribbon-batch2.xlsx')
    await copyFile(FIXTURE, workbook)

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-ribbon-batch2',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await waitForWorkbook(sheets)
      const status = sheets.locator('.status-msg')

      // ── seed: D1 = 1/0 (error), D2 = D3*2 (goal-seek target) ──
      const d1 = await cellCentre(sheets, 0, 3)
      await sheets.mouse.click(d1.x, d1.y)
      await sheets.keyboard.type('=1/0', { delay: 30 })
      await sheets.keyboard.press('Enter')
      await sheets.keyboard.type('=D3*2', { delay: 30 })
      await sheets.keyboard.press('Enter')
      await sheets.waitForTimeout(500)

      // ── Formulas > Error Checking finds and selects D1 ──
      await sheets.getByRole('button', { name: 'Formulas', exact: true }).click()
      await sheets.getByRole('button', { name: 'Error Checking' }).click()
      await expect(status).toContainText('1 errors — at D1: #DIV/0!')
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('D1')

      // ── Data > What-If > Goal Seek: D2 = 40 by changing D3 ──
      await sheets.getByRole('button', { name: 'Data', exact: true }).click()
      await sheets.locator('.ribbon-tool', { hasText: 'What-If Analysis' }).click()
      await sheets.getByRole('option', { name: 'Goal Seek' }).click()
      const dialog = sheets.getByRole('dialog', { name: 'Goal Seek' })
      await dialog.getByPlaceholder('B5').fill('D2')
      await dialog.getByPlaceholder('0').fill('40')
      await dialog.getByPlaceholder('B2').fill('D3')
      await dialog.getByRole('button', { name: 'Solve' }).click()
      // a hidden copy of the sentence, with zeros, keeps the room for the answer
      await expect(
        dialog.getByText('Found a solution: changing cell = 20 (reached 40)'),
      ).toBeVisible({ timeout: 30_000 })
      await sheets.screenshot({ path: screenshotPath('sheets-goal-seek') })
      await dialog.getByRole('button', { name: 'Close' }).click()

      // ── Data > Refresh All on a pivot-less workbook reports cleanly ──
      await sheets.locator('.ribbon-tool.large', { hasText: 'Refresh All' }).click()
      await expect(status).toContainText('No pivot tables')
    } finally {
      await closeAndSaveVideo(launched, 'sheets-ribbon-batch2')
    }
  })
})

const MINIMAL_THEME =
  '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office">' +
  '<a:themeElements><a:clrScheme name="Office">' +
  '<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
  '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' +
  '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>' +
  '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
  '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
  '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>' +
  '</a:clrScheme><a:fontScheme name="Office">' +
  '<a:majorFont><a:latin typeface="Calibri Light"/></a:majorFont>' +
  '<a:minorFont><a:latin typeface="Calibri"/></a:minorFont>' +
  '</a:fontScheme><a:fmtScheme name="Office"/></a:themeElements></a:theme>'

function archiveEntry(workbookPath: string, entry: string): string {
  return execSync(`unzip -p "${workbookPath}" ${entry}`).toString()
}

test.describe('sheets: ribbon batch-3 features', () => {
  test('page breaks + preview, workbook protection, allow edit ranges, theme', async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-ribbon3-e2e-'))
    const workbook = join(scratch, 'ribbon-batch3.xlsx')
    await copyFile(FIXTURE, workbook)
    // The generated fixture ships no theme part; the theme engine needs one.
    execSync(
      `mkdir -p "${scratch}/xl/theme" && printf '%s' '${MINIMAL_THEME}' > "${scratch}/xl/theme/theme1.xml" ` +
        `&& cd "${scratch}" && zip -q "${workbook}" xl/theme/theme1.xml`,
    )

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-ribbon-batch3',
      openFile: workbook,
    })
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await waitForWorkbook(sheets)
      const status = sheets.locator('.status-msg')

      // ── Page Layout > Breaks: insert a break at B3 ──
      const b3 = await cellCentre(sheets, 2, 1)
      await sheets.mouse.click(b3.x, b3.y)
      await sheets.getByRole('button', { name: 'Page Layout' }).click()
      await sheets.locator('.ribbon-tool', { hasText: 'Breaks' }).click()
      await sheets.getByRole('option', { name: 'Insert Page Break' }).click()
      await expect(status).toContainText('page break inserted')

      // ── View > Page Break Preview: watermark overlay appears ──
      await sheets.getByRole('button', { name: 'View', exact: true }).click()
      await sheets.getByRole('button', { name: 'Page Break Preview' }).click()
      await expect(status).toContainText('Page Break Preview on.')
      await expect(sheets.locator('.page-break-watermark').first()).toBeVisible()
      await sheets.screenshot({ path: screenshotPath('sheets-page-break-preview') })

      // ── the fixture's content ends at B1, so dragging the manual column
      // break one column right drops it on the sheet edge, which removes it ──
      const colHandle = sheets.locator('.page-break-col.manual .page-break-handle')
      await expect(colHandle).toHaveCount(1)
      const handleBox = await colHandle.boundingBox()
      if (!handleBox) throw new Error('page break handle has no box')
      const grabY = handleBox.y + handleBox.height / 2
      await sheets.mouse.move(handleBox.x + 3, grabY)
      await sheets.mouse.down()
      const columnB = await cellRect(sheets, 0, 1)
      await sheets.mouse.move(handleBox.x + 3 + columnB.width, grabY, { steps: 8 })
      await expect(sheets.locator('.page-break-drag-guide')).toHaveCount(1)
      await sheets.mouse.up()
      await expect(status).toContainText('page break removed')
      await expect(sheets.locator('.page-break-drag-guide')).toHaveCount(0)
      await expect(colHandle).toHaveCount(0)

      // ── View > Formula Bar toggle hides Univer's fx row and comes back ──
      const fxBar = sheets.locator('[data-u-comp="formula-bar"]')
      await expect(fxBar).toBeVisible()
      await sheets.locator('button.check-item', { hasText: 'Formula Bar' }).click()
      await expect(status).toContainText('Formula bar hidden.')
      await expect(fxBar).toBeHidden()
      await sheets.locator('button.check-item', { hasText: 'Formula Bar' }).click()
      await expect(fxBar).toBeVisible()

      // ── Review > Protect Workbook toggles the structure lock ──
      await sheets.getByRole('button', { name: 'Review', exact: true }).click()
      await sheets.getByRole('button', { name: 'Protect Workbook' }).click()
      await expect(status).toContainText('Workbook structure protection will be written')

      // ── Review > Allow Edit Ranges: add one range ──
      await sheets.getByRole('button', { name: 'Allow Edit Ranges' }).click()
      const dialog = sheets.getByRole('dialog', { name: 'Allow Edit Ranges' })
      await dialog.getByPlaceholder('A1:B4').fill('A1:B2')
      await dialog.getByRole('button', { name: 'Add' }).click()
      await sheets.screenshot({ path: screenshotPath('sheets-allow-edit-ranges') })
      await dialog.getByRole('button', { name: 'OK' }).click()
      await expect(status).toContainText('1 allow-edit range')

      // ── Page Layout > Themes: apply Indigo (grid recolors live) ──
      await sheets.getByRole('button', { name: 'Page Layout' }).click()
      await sheets.locator('.ribbon-tool', { hasText: 'Themes' }).click()
      await sheets.getByRole('option', { name: 'Indigo' }).click()
      await expect(status).toContainText('Theme "Indigo" applied')

      // ── save, then verify every feature landed in the package ──
      await launched.app.evaluate(({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        wc?.send('menu:action', 'save')
      })
      await expect(() => {
        const sheet = sheetXml(workbook)
        expect(sheet).toContain('<rowBreaks count="1" manualBreakCount="1">')
        expect(sheet).toContain('<brk id="2" max="16383" man="1"/>')
        expect(sheet).not.toContain('max="1048575" man="1"')
        expect(sheet).toContain('<protectedRange sqref="A1:B2" name="Range1"/>')
        expect(archiveEntry(workbook, 'xl/workbook.xml')).toContain('lockStructure="1"')
        const theme = archiveEntry(workbook, 'xl/theme/theme1.xml')
        expect(theme).toContain('<a:clrScheme name="Indigo">')
        expect(theme).toContain('<a:accent1><a:srgbClr val="2E4FA3"/></a:accent1>')
        expect(theme).toContain('<a:latin typeface="Segoe UI"/>')
      }).toPass({ timeout: 15_000 })
    } finally {
      await closeAndSaveVideo(launched, 'sheets-ribbon-batch3')
    }
  })
})
