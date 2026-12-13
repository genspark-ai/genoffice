/**
 * genspark-ai/genoffice#3174: an auto-fitted row height survives save and
 * reopen. Auto-fit is Univer's "set row is auto height" command, the one the
 * row header's double-click and "Fit to content" run. The fitted height is
 * saved as Excel stores it (ht without customHeight), and undoing an auto-fit
 * saves the height the row had before.
 */
import { test, expect, type Page } from '@playwright/test'
import { execSync } from 'node:child_process'
import { copyFile, mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

process.env.GENOFFICE_DEBUG_HOOKS = '1'

const FIXTURE = resolve(__dirname, '../apps/sheets/fixtures/generated/compatibility-basic.xlsx')
const LONG =
  'A wrapped cell whose text is far too long for one line of a default column, so fitting its row makes the row taller.'

async function waitForWorkbook(page: Page): Promise<void> {
  await page.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
    timeout: 30_000,
  })
  await page.waitForTimeout(1_500)
}

/** run `body` with the Univer facade as `api` and the active sheet as `sheet` */
const facade = (page: Page, body: string) =>
  page.evaluate((source) => {
    const api = (window as unknown as { __genofficeDebug: { univerAPI: any } }).__genofficeDebug
      .univerAPI
    const sheet = api.getActiveWorkbook().getActiveSheet()
    return new Function('api', 'sheet', source)(api, sheet) as unknown
  }, body)

const rowHeight = (page: Page, row: number) =>
  facade(page, `return sheet.getRowHeight(${row})`) as Promise<number>

const save = (app: import('@playwright/test').ElectronApplication) =>
  app.evaluate(({ webContents }) => {
    const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
    wc?.send('menu:action', 'save')
  })

const row3 = (path: string): string =>
  /<row r="3"[^>]*>/.exec(
    execSync(`unzip -p "${path}" xl/worksheets/sheet1.xml`).toString(),
  )?.[0] ?? ''

const AUTO_FIT_ROW_3 = `return api.executeCommand('sheet.command.set-row-is-auto-height', {
  unitId: api.getActiveWorkbook().getId(),
  subUnitId: sheet.getSheetId(),
  ranges: [{ startRow: 2, endRow: 2, startColumn: 0, endColumn: 0 }],
})`

test('an auto-fitted row height survives save and reopen', async () => {
  test.setTimeout(240_000)
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-autofit-'))
  const workbook = join(scratch, 'autofit.xlsx')
  await copyFile(FIXTURE, workbook)

  let fitted: number
  const first = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-autofit-row-height',
    openFile: workbook,
  })
  try {
    const sheets = await waitForPageWithUrl(first.app, '://sheets/')
    await waitForWorkbook(sheets)
    const before = await rowHeight(sheets, 2)
    await facade(
      sheets,
      `const r = sheet.getRange(2, 0); r.setValue(${JSON.stringify(LONG)}); return r.setWrap(true)`,
    )
    await facade(sheets, AUTO_FIT_ROW_3)
    await expect.poll(() => rowHeight(sheets, 2)).toBeGreaterThan(before)
    fitted = await rowHeight(sheets, 2)

    await save(first.app)
    await expect.poll(() => row3(workbook), { timeout: 15_000 }).toMatch(/\bht="/)
    // Excel's form for an auto-fitted row: a height, but not a user-fixed one
    expect(row3(workbook)).not.toContain('customHeight')
  } finally {
    await closeAndSaveVideo(first, 'sheets-autofit-row-height')
  }

  const second = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-autofit-row-height',
    openFile: workbook,
  })
  try {
    const sheets = await waitForPageWithUrl(second.app, '://sheets/')
    await waitForWorkbook(sheets)
    await expect.poll(() => rowHeight(sheets, 2)).toBe(fitted)
  } finally {
    await closeAndSaveVideo(second, 'sheets-autofit-row-height')
  }
})

test('undoing an auto-fit saves the height the row had before', async () => {
  test.setTimeout(180_000)
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-autofit-undo-'))
  const workbook = join(scratch, 'autofit-undo.xlsx')
  await copyFile(FIXTURE, workbook)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-autofit-row-height',
    openFile: workbook,
  })
  try {
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    await waitForWorkbook(sheets)
    // a user height of 40 px (30 pt) first
    await facade(sheets, 'return sheet.setRowHeight(2, 40)')
    await expect.poll(() => rowHeight(sheets, 2)).toBe(40)
    await facade(sheets, AUTO_FIT_ROW_3)
    await expect.poll(() => rowHeight(sheets, 2)).not.toBe(40)
    await facade(sheets, 'return api.undo()')
    await expect.poll(() => rowHeight(sheets, 2)).toBe(40)

    await save(launched.app)
    await expect
      .poll(() => row3(workbook), { timeout: 15_000 })
      .toMatch(/ht="30(\.0+)?" customHeight="1"/)
  } finally {
    await closeAndSaveVideo(launched, 'sheets-autofit-row-height')
  }
})

const sheetXml = (path: string): string =>
  execSync(`unzip -p "${path}" xl/worksheets/sheet1.xml`, {
    maxBuffer: 64 * 1024 * 1024,
  }).toString()

test('a 2,000-row fit and a very tall fitted row save, again and again', async () => {
  test.setTimeout(240_000)
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-autofit-'))
  const workbook = join(scratch, 'autofit-many.xlsx')
  await copyFile(FIXTURE, workbook)

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-autofit-row-height',
    openFile: workbook,
  })
  try {
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    await waitForWorkbook(sheets)
    // column H: 2,000 wrapped rows; H3 far taller than Excel's 409.5 pt row
    await facade(
      sheets,
      `const values = Array.from({ length: 2000 }, (_, i) => [i === 2
         ? Array.from({ length: 80 }, (_, j) => 'line ' + j).join('\\n')
         : ${JSON.stringify(LONG)}])
       if (sheet.getMaxRows() < 2000) sheet.insertRowsAfter(sheet.getMaxRows() - 1, 2000 - sheet.getMaxRows())
       const r = sheet.getRange(0, 7, 2000, 1)
       r.setValues(values)
       return r.setWrap(true)`,
    )
    await facade(
      sheets,
      `return api.executeCommand('sheet.command.set-row-is-auto-height', {
        unitId: api.getActiveWorkbook().getId(),
        subUnitId: sheet.getSheetId(),
        ranges: [{ startRow: 0, endRow: 1999, startColumn: 7, endColumn: 7 }],
      })`,
    )
    await expect.poll(() => rowHeight(sheets, 2)).toBeGreaterThan(546)

    // each save carries a new marker value, so a refused save shows up
    for (const marker of [7771, 7772, 7773]) {
      await facade(sheets, `return sheet.getRange(0, 9).setValue(${marker})`)
      await save(launched.app)
      await expect
        .poll(() => sheetXml(workbook).includes(`<v>${marker}</v>`), { timeout: 30_000 })
        .toBe(true)
    }
    const xml = sheetXml(workbook)
    // the tall row is saved at Excel's maximum, as an auto (not custom) height
    const tall = /<row r="3"[^>]*>/.exec(xml)?.[0] ?? ''
    expect(tall).toContain('ht="409.5"')
    expect(tall).not.toContain('customHeight')
  } finally {
    await closeAndSaveVideo(launched, 'sheets-autofit-row-height')
  }
})
