import { test, expect } from '@playwright/test'
import { execSync } from 'node:child_process'
import { copyFile, mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import type { Page } from '@playwright/test'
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
 * menu left the selection on the one cell.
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
  getScrollStateBySheetId(sheetId: string): { sheetViewStartRow: number } | null
}
interface DebugWindow {
  __genofficeDebug: { univerAPI: { getActiveWorkbook(): FacadeWorkbook } }
  __views: string[]
}

async function open(videoDir: string): Promise<{ launched: LaunchedApp; workbook: string }> {
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-save-view-e2e-'))
  const workbook = join(scratch, 'book.xlsx')
  await copyFile(FIXTURE, workbook)
  const launched = await launchShell({ onboardingSeen: true, videoDir, openFile: workbook })
  return { launched, workbook }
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

async function select(page: Page, sheetName: string, a1: string, scrollRow = 0): Promise<void> {
  await page.evaluate(
    ([name, ref, row]) => {
      const workbook = (
        window as unknown as DebugWindow
      ).__genofficeDebug.univerAPI.getActiveWorkbook()
      const sheet = workbook.getSheetByName(name)
      workbook.setActiveSheet(sheet)
      sheet.getRange(ref).activate()
      if (row > 0) sheet.scrollToCell(row, 0)
    },
    [sheetName, a1, scrollRow] as const,
  )
  await page.waitForTimeout(400)
}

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
