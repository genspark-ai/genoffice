import { test, expect } from '@playwright/test'
import { execSync } from 'node:child_process'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import type { Page } from '@playwright/test'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, type LaunchedApp } from './helpers'

process.env.GENOFFICE_DEBUG_HOOKS = '1'

/**
 * A save reopens the workbook over the written file. It used to come back on
 * the file's own tab at A1 and only then return to the reader's sheet, with
 * every other sheet's selection and scroll position reset (genoffice#3345).
 * Shift+Tab and Shift+Enter left a lone cell without an active cell, stopped
 * at the first cell of a range, and did nothing in a cell being edited
 * (genoffice#3346). The arrow keys stopped moving the selection after a save
 * until the grid lost and took the focus again, and Select All of the Edit
 * menu left the selection on the one cell. A save in the middle of an entry
 * committed it as Enter does, one cell down, and a workbook closed and opened
 * again had every sheet back at A1.
 */
const FIXTURE = resolve(__dirname, '../apps/sheets/fixtures/generated/compatibility-sheets.xlsx')

interface FacadeRange {
  activate(): unknown
  getA1Notation(): string
  getValue(): unknown
  setValue(value: number): unknown
}
interface FacadeSheet {
  getSheetId(): string
  getSheetName(): string
  setFrozenRows(rows: number): unknown
  setColumnWidth(column: number, width: number): unknown
  getFreeze(): { xSplit: number; ySplit: number }
  getRange(a1: string): FacadeRange
  scrollToCell(row: number, column: number): unknown
  getSelection(): { getCurrentCell(): { actualRow: number; actualColumn: number } } | null
}
interface FacadeWorkbook {
  getId(): string
  getActiveSheet(): FacadeSheet
  getActiveRange(): FacadeRange | null
  getSheetByName(name: string): FacadeSheet
  setActiveSheet(sheet: FacadeSheet): unknown
  getScrollStateBySheetId(
    sheetId: string,
  ): { sheetViewStartRow: number; sheetViewStartColumn: number } | null
}
interface DebugWindow {
  __genofficeDebug: { univerAPI: { getActiveWorkbook(): FacadeWorkbook } }
  __views: string[]
}

/** a copy of the fixture, with the sheetViews given for its parts and the tab it opens on */
async function scratchWorkbook(
  sheetViews: Record<string, string> = {},
  activeTab?: number,
): Promise<string> {
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-save-view-e2e-'))
  const workbook = join(scratch, 'book.xlsx')
  const zip = await JSZip.loadAsync(await readFile(FIXTURE))
  const edit = async (name: string, change: (xml: string) => string): Promise<void> => {
    zip.file(name, change(await zip.file(name)!.async('string')))
  }
  for (const [name, views] of Object.entries(sheetViews)) {
    await edit(name, (xml) => xml.replace('<sheetData>', `${views}<sheetData>`))
  }
  if (activeTab !== undefined) {
    await edit('xl/workbook.xml', (xml) =>
      xml.replace(/activeTab="\d+"/, `activeTab="${activeTab}"`),
    )
  }
  await writeFile(workbook, await zip.generateAsync({ type: 'nodebuffer' }))
  return workbook
}

async function open(
  videoDir: string,
  workbook?: string,
): Promise<{ launched: LaunchedApp; workbook: string }> {
  const file = workbook ?? (await scratchWorkbook())
  const launched = await launchShell({ onboardingSeen: true, videoDir, openFile: file })
  return { launched, workbook: file }
}

async function sheetsPage(launched: LaunchedApp): Promise<Page> {
  const page = await waitForPageWithUrl(launched.app, '://sheets/')
  await page.waitForFunction(() => document.body.textContent?.includes('My Sheet'), null, {
    timeout: 30_000,
  })
  await page.waitForTimeout(3_000)
  return page
}

/** a real click, so the grid has keyboard focus the way a reader gives it */
async function clickGrid(page: Page): Promise<void> {
  const grid = await page.evaluate(() => {
    for (const canvas of document.querySelectorAll('canvas')) {
      const rect = canvas.getBoundingClientRect()
      if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
    }
    return null
  })
  if (!grid) throw new Error('worksheet canvas not found')
  await page.mouse.click(grid.x + 46 + 43, grid.y + 24 + 12)
}

async function select(
  page: Page,
  sheetName: string,
  a1: string,
  scrollRow = 0,
  scrollColumn = 0,
): Promise<void> {
  await page.evaluate(
    ([name, ref, row, column]) => {
      const workbook = (
        window as unknown as DebugWindow
      ).__genofficeDebug.univerAPI.getActiveWorkbook()
      const sheet = workbook.getSheetByName(name)
      workbook.setActiveSheet(sheet)
      sheet.getRange(ref).activate()
      if (row > 0 || column > 0) sheet.scrollToCell(row, column)
    },
    [sheetName, a1, scrollRow, scrollColumn] as const,
  )
  await page.waitForTimeout(400)
}

/** the sheet as it is when shown: its selection, active cell and top-left scroll position */
async function leftAt(page: Page, sheetName: string): Promise<string> {
  await page.evaluate((name) => {
    const workbook = (
      window as unknown as DebugWindow
    ).__genofficeDebug.univerAPI.getActiveWorkbook()
    workbook.setActiveSheet(workbook.getSheetByName(name))
  }, sheetName)
  await page.waitForTimeout(400)
  const scroll = await page.evaluate(() => {
    const workbook = (
      window as unknown as DebugWindow
    ).__genofficeDebug.univerAPI.getActiveWorkbook()
    const state = workbook.getScrollStateBySheetId(workbook.getActiveSheet().getSheetId())
    return `${state?.sheetViewStartRow ?? 0},${state?.sheetViewStartColumn ?? 0}`
  })
  return `${(await view(page)).range} active ${await activeCell(page)} scroll ${scroll}`
}

async function activeSheet(page: Page): Promise<string> {
  return (await view(page)).sheet
}

async function valueOn(page: Page, sheetName: string, a1: string): Promise<unknown> {
  return page.evaluate(
    ([name, ref]) =>
      (window as unknown as DebugWindow).__genofficeDebug.univerAPI
        .getActiveWorkbook()
        .getSheetByName(name)
        .getRange(ref)
        .getValue(),
    [sheetName, a1] as const,
  )
}

async function workbookId(page: Page): Promise<string> {
  return page.evaluate(() =>
    (window as unknown as DebugWindow).__genofficeDebug.univerAPI.getActiveWorkbook().getId(),
  )
}

async function part(path: string, name: string): Promise<string> {
  const zip = await JSZip.loadAsync(await readFile(path))
  return (await zip.file(name)?.async('string')) ?? ''
}

const sheetViewsOf = (xml: string): string =>
  /<sheetViews>[\s\S]*?<\/sheetViews>/.exec(xml)?.[0] ?? ''

async function view(page: Page): Promise<{ sheet: string; range: string; scrollRow: number }> {
  return page.evaluate(() => {
    const workbook = (
      window as unknown as DebugWindow
    ).__genofficeDebug.univerAPI.getActiveWorkbook()
    const sheet = workbook.getActiveSheet()
    return {
      sheet: sheet.getSheetName(),
      range: workbook.getActiveRange()?.getA1Notation() ?? 'none',
      scrollRow: workbook.getScrollStateBySheetId(sheet.getSheetId())?.sheetViewStartRow ?? 0,
    }
  })
}

async function activeCell(page: Page): Promise<string> {
  return page.evaluate(() => {
    const workbook = (
      window as unknown as DebugWindow
    ).__genofficeDebug.univerAPI.getActiveWorkbook()
    const cell = workbook.getActiveSheet().getSelection()?.getCurrentCell()
    return cell ? `${String.fromCharCode(65 + cell.actualColumn)}${cell.actualRow + 1}` : 'none'
  })
}

async function value(page: Page, a1: string): Promise<unknown> {
  return page.evaluate(
    (ref) =>
      (window as unknown as DebugWindow).__genofficeDebug.univerAPI
        .getActiveWorkbook()
        .getActiveSheet()
        .getRange(ref)
        .getValue(),
    a1,
  )
}

/** every distinct "unit sheet selection scroll" the grid shows, frame by frame */
async function watchView(page: Page): Promise<void> {
  await page.evaluate(() => {
    const debug = window as unknown as DebugWindow
    debug.__views = []
    const frame = (): void => {
      const workbook = debug.__genofficeDebug.univerAPI.getActiveWorkbook()
      if (workbook) {
        const sheet = workbook.getActiveSheet()
        let range: string
        try {
          range = workbook.getActiveRange()?.getA1Notation() ?? 'none'
        } catch {
          range = 'unreadable'
        }
        const scroll = workbook.getScrollStateBySheetId(sheet.getSheetId())?.sheetViewStartRow ?? 0
        const seen = `${sheet.getSheetName()} ${range} row ${scroll}`
        if (debug.__views.at(-1) !== seen) debug.__views.push(seen)
      }
      requestAnimationFrame(frame)
    }
    frame()
  })
}

async function menu(launched: LaunchedApp, action: 'save' | 'save-as'): Promise<void> {
  await launched.app.evaluate(({ webContents }, name) => {
    const contents = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
    contents?.send('menu:action', name)
  }, action)
}

/** the Edit menu's item, clicked as the application menu clicks it */
async function menuSelectAll(launched: LaunchedApp): Promise<void> {
  await launched.app.evaluate(({ Menu }) => {
    const find = (items: Electron.MenuItem[]): Electron.MenuItem | undefined => {
      for (const item of items) {
        if (item.label === 'Select All') return item
        const nested = item.submenu && find(item.submenu.items)
        if (nested) return nested
      }
      return undefined
    }
    const item = find(Menu.getApplicationMenu()?.items ?? [])
    if (!item) throw new Error('no Select All in the application menu')
    item.click()
  })
}

function savedStrings(path: string): string {
  return execSync(
    `unzip -p "${path}" 'xl/worksheets/sheet*.xml' xl/sharedStrings.xml 2>/dev/null || true`,
  ).toString()
}

test.describe('sheets: a save leaves the view alone', () => {
  test('the sheet, every sheet’s selection and scroll, and typing carry on after Save and Save As', async () => {
    const { launched, workbook } = await open('sheets-save-keeps-view')
    try {
      const page = await sheetsPage(launched)
      await select(page, 'Other', 'D8:E9', 30)
      await select(page, 'My Sheet', 'C5')
      await select(page, 'Data', 'A1')
      await clickGrid(page)
      await select(page, 'Data', 'F45', 40)
      await page.keyboard.type('first', { delay: 30 })
      await page.keyboard.press('Enter')
      await expect.poll(() => view(page)).toEqual({ sheet: 'Data', range: 'F46', scrollRow: 40 })

      const workbookId = () =>
        page.evaluate(() => {
          const { univerAPI } = (window as unknown as DebugWindow).__genofficeDebug
          return univerAPI.getActiveWorkbook().getId()
        })
      const beforeSave = await workbookId()
      await watchView(page)
      await menu(launched, 'save')
      await expect(() => expect(savedStrings(workbook)).toContain('first')).toPass({
        timeout: 20_000,
      })
      await page.waitForTimeout(2_000)
      // Rebuilding the same view can still cut off typing in the next cell.
      expect(await workbookId()).toBe(beforeSave)
      // the grid never showed another sheet, cell or scroll position
      expect(await page.evaluate(() => (window as unknown as DebugWindow).__views)).toEqual([
        'Data F46 row 40',
      ])
      await expect(page.locator('[data-u-comp="defined-name"] input')).toHaveValue('F46')

      // no click in between: the keys go on into the grid
      await page.keyboard.press('ArrowDown')
      await expect.poll(() => activeCell(page)).toBe('F47')
      await page.keyboard.press('ArrowRight')
      await expect.poll(() => activeCell(page)).toBe('G47')
      await page.keyboard.press('Shift+ArrowDown')
      await expect.poll(async () => (await view(page)).range).toBe('G47:G48')
      await page.keyboard.press('ArrowUp')
      await page.keyboard.press('ArrowLeft')
      await expect.poll(async () => (await view(page)).range).toBe('F46')
      await page.keyboard.type('sec', { delay: 30 })
      // A background write at the same address on another sheet must
      // leave the input in Data!F46 alone.
      const otherValue = await page.evaluate(() => {
        const { univerAPI } = (window as unknown as DebugWindow).__genofficeDebug
        const cell = univerAPI.getActiveWorkbook().getSheetByName('Other').getRange('F46')
        cell.setValue(42)
        return cell.getValue()
      })
      expect(otherValue).toBe(42)
      await page.keyboard.type('ond', { delay: 30 })
      await page.keyboard.press('Enter')
      await expect.poll(() => value(page, 'F46')).toBe('second')

      await select(page, 'Other', 'A1')
      // activating a sheet shows the selection it kept
      await page.evaluate(() => {
        const workbook = (
          window as unknown as DebugWindow
        ).__genofficeDebug.univerAPI.getActiveWorkbook()
        workbook.setActiveSheet(workbook.getSheetByName('My Sheet'))
      })
      await expect.poll(() => view(page)).toEqual({ sheet: 'My Sheet', range: 'C5', scrollRow: 0 })

      const copy = join(workbook, '..', 'copy.xlsx')
      await launched.app.evaluate(({ dialog }, target) => {
        dialog.showSaveDialog = async () => ({ canceled: false, filePath: target })
      }, copy)
      await select(page, 'Other', 'B4:C6', 20)
      await select(page, 'Data', 'F50', 40)
      await watchView(page)
      await menu(launched, 'save-as')
      await expect(() => expect(savedStrings(copy)).toContain('second')).toPass({
        timeout: 20_000,
      })
      await page.waitForTimeout(2_000)
      expect(await page.evaluate(() => (window as unknown as DebugWindow).__views)).toEqual([
        'Data F50 row 40',
      ])
      await page.keyboard.press('ArrowDown')
      await page.keyboard.press('Shift+ArrowRight')
      await expect.poll(async () => (await view(page)).range).toBe('F51:G51')
      await page.keyboard.press('ArrowUp')
      await expect.poll(async () => (await view(page)).range).toBe('F50')
      await page.keyboard.type('third', { delay: 30 })
      await page.keyboard.press('Enter')
      await expect.poll(() => value(page, 'F50')).toBe('third')
      await page.evaluate(() => {
        const workbook = (
          window as unknown as DebugWindow
        ).__genofficeDebug.univerAPI.getActiveWorkbook()
        workbook.setActiveSheet(workbook.getSheetByName('Other'))
      })
      await expect.poll(() => view(page)).toEqual({ sheet: 'Other', range: 'B4:C6', scrollRow: 20 })
    } finally {
      await closeAndSaveVideo(launched, 'sheets-save-keeps-view')
    }
  })
})

test.describe('sheets: a save that opens the workbook over the written file', () => {
  test('comes back on the cell the reader moved to while it ran', async () => {
    const { launched, workbook } = await open('sheets-save-reopen-moved')
    try {
      const page = await sheetsPage(launched)
      await select(page, 'Data', 'A1')
      await clickGrid(page)
      await select(page, 'Data', 'F46', 40)
      // a column width is not a cell edit: this save cannot keep the open workbook
      await page.evaluate(() => {
        const sheet = (window as unknown as DebugWindow).__genofficeDebug.univerAPI
          .getActiveWorkbook()
          .getActiveSheet()
        sheet.getRange('F46').setValue(1)
        sheet.setColumnWidth(2, 200)
      })
      await page.waitForTimeout(500)
      const beforeSave = await workbookId(page)
      await menu(launched, 'save')
      // steps before, during and after the reopen: none is taken back
      for (let step = 0; step < 60; step += 1) await page.keyboard.press('ArrowDown', { delay: 10 })
      await expect(() => expect(savedStrings(workbook)).toContain('customWidth')).toPass({
        timeout: 20_000,
      })
      await expect.poll(() => workbookId(page)).not.toBe(beforeSave)
      await page.waitForTimeout(1_500)
      expect(await activeCell(page)).toBe('F106')
      await expect(page.locator('[data-u-comp="defined-name"] input')).toHaveValue('F106')
    } finally {
      await closeAndSaveVideo(launched, 'sheets-save-reopen-moved')
    }
  })
})

test.describe('sheets: a save in the middle of an entry', () => {
  test('commits it where it is, and what is typed next goes into that cell', async () => {
    const { launched, workbook } = await open('sheets-save-mid-entry')
    try {
      const page = await sheetsPage(launched)
      await select(page, 'Data', 'A1')
      await clickGrid(page)
      await select(page, 'Data', 'B43', 40)
      await page.keyboard.type('abc', { delay: 30 })
      const beforeSave = await workbookId(page)
      await watchView(page)
      await menu(launched, 'save')
      await expect(() => expect(savedStrings(workbook)).toContain('abc')).toPass({
        timeout: 20_000,
      })
      await page.waitForTimeout(1_500)
      expect(await workbookId(page)).toBe(beforeSave)
      expect(await page.evaluate(() => (window as unknown as DebugWindow).__views)).toEqual([
        'Data B43 row 40',
      ])
      expect(await value(page, 'B43')).toBe('abc')
      await expect(page.locator('[data-u-comp="defined-name"] input')).toHaveValue('B43')

      // no click in between
      await page.keyboard.type('xyz', { delay: 30 })
      await page.keyboard.press('Enter')
      await expect.poll(() => value(page, 'B43')).toBe('xyz')
      expect(await activeCell(page)).toBe('B44')
      expect(await value(page, 'B44')).toBeFalsy()

      // a cell that formulas on the other sheets read: the save recalculates them
      await select(page, 'Data', 'A1')
      await page.keyboard.type('77', { delay: 30 })
      await menu(launched, 'save')
      await expect(() => expect(savedStrings(workbook)).toContain('<v>77</v>')).toPass({
        timeout: 20_000,
      })
      await page.waitForTimeout(1_500)
      expect(await activeCell(page)).toBe('A1')
      expect(await value(page, 'A1')).toBe(77)
      // typed straight after the save is asked for, not once it has settled
      await page.keyboard.type('9', { delay: 30 })
      await menu(launched, 'save')
      await page.keyboard.type('9', { delay: 30 })
      await page.keyboard.press('Enter')
      await expect.poll(() => value(page, 'A1')).toBe(9)
      await expect.poll(() => activeCell(page)).toBe('A2')
      await expect.poll(() => valueOn(page, 'Other', 'A1')).toBe(14)
      expect(await value(page, 'A2')).toBe(10)
    } finally {
      await closeAndSaveVideo(launched, 'sheets-save-mid-entry')
    }
  })

  test('does the same when the save is the first Save As of a new workbook', async () => {
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-save-as-mid-entry',
    })
    try {
      await launched.page.locator('.quick-card').nth(1).click()
      const page = await waitForPageWithUrl(launched.app, '://sheets/')
      await page.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
        timeout: 30_000,
      })
      await page.waitForTimeout(3_000)
      const target = join(await mkdtemp(join(tmpdir(), 'genoffice-save-view-e2e-')), 'named.xlsx')
      await launched.app.evaluate(({ dialog }, filePath) => {
        dialog.showSaveDialog = async () => ({ canceled: false, filePath })
      }, target)
      await clickGrid(page)
      await select(page, 'Sheet1', 'B3')
      await page.keyboard.type('abc', { delay: 30 })
      const beforeSave = await workbookId(page)
      await menu(launched, 'save')
      await expect(() => expect(savedStrings(target)).toContain('abc')).toPass({ timeout: 20_000 })
      // Save As opens the workbook over the new file
      await expect.poll(() => workbookId(page)).not.toBe(beforeSave)
      await page.waitForTimeout(1_500)
      expect(await activeCell(page)).toBe('B3')
      expect(await value(page, 'B3')).toBe('abc')
      await page.keyboard.type('xyz', { delay: 30 })
      await page.keyboard.press('Enter')
      await expect.poll(() => value(page, 'B3')).toBe('xyz')
      expect(await activeCell(page)).toBe('B4')
      expect(await value(page, 'B4')).toBeFalsy()
    } finally {
      await closeAndSaveVideo(launched, 'sheets-save-as-mid-entry')
    }
  })
})

test.describe('sheets: a workbook opens where it was left', () => {
  test('every sheet has its selection and scroll position after a save, a close and a reopen', async () => {
    const { launched, workbook } = await open('sheets-reopen-keeps-view')
    const left: Record<string, string> = {}
    try {
      const page = await sheetsPage(launched)
      await page.evaluate(() => {
        const workbook = (
          window as unknown as DebugWindow
        ).__genofficeDebug.univerAPI.getActiveWorkbook()
        const sheet = workbook.getSheetByName('My Sheet')
        workbook.setActiveSheet(sheet)
        sheet.setFrozenRows(2)
      })
      await select(page, 'My Sheet', 'C55', 50)
      await select(page, 'Data', 'A1')
      await clickGrid(page)
      await select(page, 'Data', 'F45', 40)
      await page.keyboard.type('first', { delay: 30 })
      await page.keyboard.press('Enter')
      await select(page, 'Other', 'D38:E39', 30, 2)
      for (const name of ['Data', 'My Sheet', 'Other']) left[name] = await leftAt(page, name)
      expect(left).toEqual({
        Data: 'F46 active F46 scroll 40,0',
        'My Sheet': 'C55 active C55 scroll 48,0',
        Other: 'D38:E39 active D38 scroll 30,2',
      })
      await menu(launched, 'save')
      await expect(() => expect(savedStrings(workbook)).toContain('first')).toPass({
        timeout: 20_000,
      })
      await page.waitForTimeout(2_000)
    } finally {
      await closeAndSaveVideo(launched, 'sheets-reopen-keeps-view')
    }

    expect(await part(workbook, 'xl/workbook.xml')).toContain('activeTab="1"')
    expect(sheetViewsOf(await part(workbook, 'xl/worksheets/sheet1.xml'))).toBe(
      '<sheetViews><sheetView topLeftCell="A41" workbookViewId="0">' +
        '<selection activeCell="F46" sqref="F46"/></sheetView></sheetViews>',
    )
    expect(sheetViewsOf(await part(workbook, 'xl/worksheets/sheet2.xml'))).toBe(
      '<sheetViews><sheetView topLeftCell="C31" tabSelected="1" workbookViewId="0">' +
        '<selection activeCell="D38" sqref="D38:E39"/></sheetView></sheetViews>',
    )
    expect(sheetViewsOf(await part(workbook, 'xl/worksheets/sheet3.xml'))).toBe(
      '<sheetViews><sheetView workbookViewId="0">' +
        '<pane ySplit="2" topLeftCell="A51" activePane="bottomLeft" state="frozen"/>' +
        '<selection pane="bottomLeft" activeCell="C55" sqref="C55"/></sheetView></sheetViews>',
    )

    const { launched: again } = await open('sheets-reopen-keeps-view', workbook)
    try {
      const page = await sheetsPage(again)
      expect(await activeSheet(page)).toBe('Other')
      await expect(page.locator('[data-u-comp="defined-name"] input')).toHaveValue('D38:E39')
      const reopened: Record<string, string> = {}
      for (const name of ['Other', 'Data', 'My Sheet']) reopened[name] = await leftAt(page, name)
      expect(reopened).toEqual(left)
      expect(
        await page.evaluate(() =>
          (window as unknown as DebugWindow).__genofficeDebug.univerAPI
            .getActiveWorkbook()
            .getSheetByName('My Sheet')
            .getFreeze(),
        ),
      ).toMatchObject({ xSplit: 0, ySplit: 2 })
      // the rows it was left at are the ones loaded and shown
      await expect.poll(() => valueOn(page, 'Data', 'F45')).toBe('first')
    } finally {
      await closeAndSaveVideo(again, 'sheets-reopen-keeps-view')
    }
  })

  test('a workbook from Excel opens on its tab, selections and scroll positions, and keeps its frozen panes through a save', async () => {
    // the sheetViews Excel for Mac wrote for these three positions
    const workbook = await scratchWorkbook(
      {
        'xl/worksheets/sheet1.xml':
          '<sheetViews><sheetView topLeftCell="A41" workbookViewId="0">' +
          '<selection activeCell="F46" sqref="F46"/></sheetView></sheetViews>',
        'xl/worksheets/sheet2.xml':
          '<sheetViews><sheetView tabSelected="1" workbookViewId="0">' +
          '<pane xSplit="1" ySplit="2" topLeftCell="D30" activePane="bottomRight" state="frozenSplit"/>' +
          '<selection pane="bottomLeft" activeCell="A3" sqref="A3"/>' +
          '<selection pane="topRight" activeCell="B1" sqref="B1"/>' +
          '<selection pane="bottomRight" activeCell="E35" sqref="E35"/></sheetView></sheetViews>',
        'xl/worksheets/sheet3.xml':
          '<sheetViews><sheetView topLeftCell="B51" workbookViewId="0">' +
          '<selection activeCell="C55" sqref="C55:D57"/></sheetView></sheetViews>',
      },
      1,
    )
    const { launched } = await open('sheets-open-excel-view', workbook)
    try {
      const page = await sheetsPage(launched)
      expect(await activeSheet(page)).toBe('Other')
      expect({
        Other: await leftAt(page, 'Other'),
        Data: await leftAt(page, 'Data'),
        'My Sheet': await leftAt(page, 'My Sheet'),
      }).toEqual({
        Other: 'E35 active E35 scroll 27,2',
        Data: 'F46 active F46 scroll 40,0',
        'My Sheet': 'C55:D57 active C55 scroll 50,1',
      })

      // a cell above the frozen rows, then a save from another sheet
      await select(page, 'Other', 'C1')
      await select(page, 'Data', 'A1')
      await clickGrid(page)
      await select(page, 'Data', 'F46', 40)
      await page.keyboard.type('kept', { delay: 30 })
      await page.keyboard.press('Enter')
      await menu(launched, 'save')
      await expect(() => expect(savedStrings(workbook)).toContain('kept')).toPass({
        timeout: 20_000,
      })
      await page.waitForTimeout(1_500)
      expect(await part(workbook, 'xl/workbook.xml')).not.toContain('activeTab')
      expect(sheetViewsOf(await part(workbook, 'xl/worksheets/sheet2.xml'))).toBe(
        '<sheetViews><sheetView workbookViewId="0">' +
          '<pane xSplit="1" ySplit="2" topLeftCell="D30" activePane="topRight" state="frozenSplit"/>' +
          '<selection pane="topRight" activeCell="C1" sqref="C1"/>' +
          '<selection pane="bottomLeft" activeCell="A3" sqref="A3"/>' +
          '<selection pane="bottomRight" activeCell="E35" sqref="E35"/></sheetView></sheetViews>',
      )
      expect(sheetViewsOf(await part(workbook, 'xl/worksheets/sheet1.xml'))).toBe(
        '<sheetViews><sheetView tabSelected="1" topLeftCell="A41" workbookViewId="0">' +
          '<selection activeCell="F47" sqref="F47"/></sheetView></sheetViews>',
      )
      // a sheet left as the file had it is not rewritten
      expect(sheetViewsOf(await part(workbook, 'xl/worksheets/sheet3.xml'))).toBe(
        '<sheetViews><sheetView topLeftCell="B51" workbookViewId="0">' +
          '<selection activeCell="C55" sqref="C55:D57"/></sheetView></sheetViews>',
      )
    } finally {
      await closeAndSaveVideo(launched, 'sheets-open-excel-view')
    }
  })
})

test.describe('sheets: Select All of the Edit menu', () => {
  test('selects what Ctrl+A selects in the grid, and the text of a field or of a cell being edited', async () => {
    const { launched } = await open('sheets-menu-select-all')
    try {
      const page = await sheetsPage(launched)
      await select(page, 'My Sheet', 'A1')
      await clickGrid(page)
      await select(page, 'My Sheet', 'B2')
      await page.keyboard.press('ControlOrMeta+A')
      await expect.poll(async () => (await view(page)).range).not.toBe('B2')
      const byKey = (await view(page)).range

      await select(page, 'My Sheet', 'B2')
      await menuSelectAll(launched)
      await expect.poll(async () => (await view(page)).range).toBe(byKey)

      await select(page, 'My Sheet', 'J20')
      await page.keyboard.type('abc', { delay: 30 })
      await menuSelectAll(launched)
      await page.keyboard.type('x', { delay: 30 })
      await page.keyboard.press('Enter')
      await expect.poll(() => value(page, 'J20')).toBe('x')

      await select(page, 'My Sheet', 'B2')
      const nameBox = page.locator('[data-u-comp="defined-name"] input')
      await nameBox.click()
      await nameBox.evaluate((input: HTMLInputElement) => input.setSelectionRange(1, 1))
      await menuSelectAll(launched)
      await expect
        .poll(() =>
          nameBox.evaluate((input: HTMLInputElement) => [
            input.selectionStart,
            input.selectionEnd === input.value.length,
          ]),
        )
        .toEqual([0, true])
      expect((await view(page)).range).toBe('B2')
    } finally {
      await closeAndSaveVideo(launched, 'sheets-menu-select-all')
    }
  })
})

test.describe('sheets: Shift+Tab and Shift+Enter step backward', () => {
  test('from a cell, from a cell being edited, inside a selection, and within a Tab run', async () => {
    const { launched } = await open('sheets-backward-tab')
    try {
      const page = await sheetsPage(launched)
      await select(page, 'My Sheet', 'A1')
      await clickGrid(page)
      const press = async (key: string): Promise<string> => {
        await page.keyboard.press(key)
        await page.waitForTimeout(300)
        return activeCell(page)
      }
      const start = async (a1: string): Promise<void> => {
        // an arrow ends the Tab run the previous steps may have left open
        await page.keyboard.press('ArrowDown')
        await select(page, 'My Sheet', a1)
      }

      await start('C3')
      expect(await press('Tab')).toBe('D3')
      expect(await press('Shift+Tab')).toBe('C3')
      expect(await press('Shift+Tab')).toBe('B3')
      expect(await press('Shift+Tab')).toBe('A3')
      // the first column is the end of the row, not a way round to the last
      expect(await press('Shift+Tab')).toBe('A3')
      expect(await press('Tab')).toBe('B3')

      await start('C3')
      expect(await press('Shift+Enter')).toBe('C2')
      expect(await press('Shift+Enter')).toBe('C1')
      expect(await press('Shift+Enter')).toBe('C1')

      await start('C3')
      await page.keyboard.type('typed', { delay: 30 })
      expect(await press('Shift+Tab')).toBe('B3')
      expect(await value(page, 'C3')).toBe('typed')
      await start('C4')
      await page.keyboard.type('=1+2', { delay: 30 })
      expect(await press('Shift+Tab')).toBe('B4')
      expect(await value(page, 'C4')).toBe(3)
      await start('C5')
      await page.keyboard.type('up', { delay: 30 })
      expect(await press('Shift+Enter')).toBe('C4')
      expect(await value(page, 'C5')).toBe('up')
      // a plain Tab after a backward commit goes forward again
      await page.keyboard.type('next', { delay: 30 })
      expect(await press('Tab')).toBe('D4')

      await start('B7:C8')
      expect(await press('Shift+Tab')).toBe('C8')
      expect(await press('Shift+Tab')).toBe('B8')
      expect(await press('Shift+Tab')).toBe('C7')
      expect(await press('Shift+Tab')).toBe('B7')
      expect(await press('Tab')).toBe('C7')
      await page.keyboard.type('in', { delay: 30 })
      expect(await press('Shift+Tab')).toBe('B7')
      expect(await value(page, 'C7')).toBe('in')
      await expect.poll(async () => (await view(page)).range).toBe('B7:C8')

      // Enter after a Tab run returns to the column the run started in
      await start('C11')
      expect(await press('Tab')).toBe('D11')
      expect(await press('Tab')).toBe('E11')
      expect(await press('Shift+Tab')).toBe('D11')
      expect(await press('Enter')).toBe('C12')
      await start('C11')
      expect(await press('Shift+Tab')).toBe('B11')
      expect(await press('Enter')).toBe('C12')
    } finally {
      await closeAndSaveVideo(launched, 'sheets-backward-tab')
    }
  })
})
