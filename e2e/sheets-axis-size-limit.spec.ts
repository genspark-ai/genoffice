import { test, expect } from '@playwright/test'
import { execSync } from 'node:child_process'
import { copyFile, mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import type { Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, type LaunchedApp } from './helpers'

process.env.GENOFFICE_DEBUG_HOOKS = '1'

const FIXTURE = resolve(__dirname, '../apps/sheets/fixtures/generated/compatibility-basic.xlsx')
const MAX_ROW_PX = 546

interface FacadeSheet {
  getRange(row: number, column: number): { setWrap(wrap: boolean): unknown; activate(): unknown }
  getRowHeight(row: number): number
  getColumnWidth(column: number): number
  getZoom(): number
}
interface Facade {
  getActiveWorkbook(): { getActiveSheet(): FacadeSheet }
  executeCommand(id: string, params?: unknown): Promise<boolean>
  undo(): Promise<boolean>
  redo(): Promise<boolean>
}
type DebugWindow = { __genofficeDebug: { univerAPI: Facade } }

async function waitForWorkbook(page: Page): Promise<void> {
  await page.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
    timeout: 30_000,
  })
  await page.waitForTimeout(3_000)
}

async function launch(workbook: string, videoDir: string): Promise<[LaunchedApp, Page]> {
  const launched = await launchShell({ onboardingSeen: true, videoDir, openFile: workbook })
  const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
  await waitForWorkbook(sheets)
  return [launched, sheets]
}

async function scratchWorkbook(): Promise<string> {
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-axislimit-e2e-'))
  const workbook = join(scratch, 'sizes.xlsx')
  await copyFile(FIXTURE, workbook)
  return workbook
}

async function save(launched: LaunchedApp): Promise<void> {
  await launched.app.evaluate(({ webContents }) => {
    const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
    wc?.send('menu:action', 'save')
  })
}

function sheetXml(workbook: string): string {
  return execSync(`unzip -p "${workbook}" xl/worksheets/sheet1.xml`).toString()
}

function rowTag(workbook: string, rowNumber: number): string | undefined {
  return new RegExp(`<row\\b[^>]*\\br="${rowNumber}"[^>]*>`).exec(sheetXml(workbook))?.[0]
}

const sizes = (page: Page, row: number, column: number) =>
  page.evaluate(
    ([row, column]) => {
      const sheet = (window as unknown as DebugWindow).__genofficeDebug.univerAPI
        .getActiveWorkbook()
        .getActiveSheet()
      return {
        zoom: sheet.getZoom(),
        row: sheet.getRowHeight(row),
        column: sheet.getColumnWidth(column),
      }
    },
    [row, column],
  )

async function gridBox(page: Page): Promise<{ x: number; y: number; w: number; h: number }> {
  const grid = await page.evaluate(() => {
    for (const canvas of document.querySelectorAll('canvas')) {
      const rect = canvas.getBoundingClientRect()
      if (rect.width > 500 && rect.height > 300)
        return { x: rect.x, y: rect.y, w: rect.width, h: rect.height }
    }
    return null
  })
  if (!grid) throw new Error('worksheet canvas not found')
  return grid
}

test.describe('sheets: a row or column never grows past what Excel allows', () => {
  test('dragging a border past the limit stops at it, and the workbook still saves', async () => {
    test.setTimeout(180_000)
    const workbook = await scratchWorkbook()
    let [launched, sheets] = await launch(workbook, 'sheets-axis-limit-drag')
    try {
      const grid = await gridBox(sheets)
      const { zoom } = await sizes(sheets, 0, 0)
      // The window is shorter than the limit, so the border takes two pulls.
      for (let pull = 0; pull < 2; pull += 1) {
        const now = await sizes(sheets, 0, 0)
        const x = grid.x + 23 * zoom
        const y = grid.y + (20 + now.row) * zoom
        await sheets.mouse.move(x, y)
        await sheets.waitForTimeout(200)
        await sheets.mouse.down()
        await sheets.mouse.move(x, Math.min(y + 400, grid.y + grid.h - 10), { steps: 10 })
        await sheets.mouse.up()
        await sheets.waitForTimeout(500)
      }
      expect((await sizes(sheets, 0, 0)).row).toBe(MAX_ROW_PX)

      const before = await sizes(sheets, 0, 0)
      const x = grid.x + (46 + before.column) * zoom
      const y = grid.y + 10 * zoom
      await sheets.mouse.move(x, y)
      await sheets.waitForTimeout(200)
      await sheets.mouse.down()
      await sheets.mouse.move(x + 300, y, { steps: 10 })
      await sheets.mouse.up()
      await sheets.waitForTimeout(500)
      expect((await sizes(sheets, 0, 0)).column).toBeGreaterThan(before.column + 200)
      // No window is 255 characters wide: the rest of the pull is the command a drag runs.
      await sheets.evaluate(async () => {
        const api = (window as unknown as DebugWindow).__genofficeDebug.univerAPI
        await api.executeCommand('sheet.command.delta-column-width', { anchorCol: 0, deltaX: 2500 })
      })
      const capped = await sizes(sheets, 0, 0)
      expect(capped.column).toBeGreaterThan(1500)
      expect(capped.column).toBeLessThan(2300)

      await sheets.evaluate(async () => {
        const api = (window as unknown as DebugWindow).__genofficeDebug.univerAPI
        await api.undo()
        await api.redo()
      })
      expect(await sizes(sheets, 0, 0)).toEqual(capped)

      await save(launched)
      await expect(() => {
        expect(rowTag(workbook, 1)).toContain(' ht="409.5" customHeight="1"')
        expect(sheetXml(workbook)).toMatch(/<col\b[^>]*\bmin="1"[^>]*\bwidth="255"/)
      }).toPass({ timeout: 20_000 })
      await expect(sheets.getByText('Invalid workbook structural operation.')).toHaveCount(0)

      await closeAndSaveVideo(launched, 'sheets-axis-limit-drag')
      ;[launched, sheets] = await launch(workbook, 'sheets-axis-limit-drag-reopen')
      const reopened = await sizes(sheets, 0, 0)
      expect(reopened.row).toBe(MAX_ROW_PX)
      expect(reopened.column).toBeCloseTo(capped.column, 0)
    } finally {
      await closeAndSaveVideo(launched, 'sheets-axis-limit-drag-reopen')
    }
  })

  test('a long paste into a wrapped cell grows the row to the limit and no further', async () => {
    test.setTimeout(180_000)
    const workbook = await scratchWorkbook()
    let [launched, sheets] = await launch(workbook, 'sheets-axis-limit-paste')
    try {
      await sheets.evaluate(() => {
        const cell = (window as unknown as DebugWindow).__genofficeDebug.univerAPI
          .getActiveWorkbook()
          .getActiveSheet()
          .getRange(7, 5)
        cell.setWrap(true)
        cell.activate()
      })
      const text = Array.from({ length: 400 }, (_, i) => `word${i} lorem ipsum dolor`).join(' ')
      await launched.app.evaluate(({ clipboard }, text) => clipboard.writeText(text), text)
      await sheets.keyboard.press('F2')
      await sheets.waitForTimeout(500)
      await sheets.keyboard.press(process.platform === 'darwin' ? 'Meta+v' : 'Control+v')
      await sheets.waitForTimeout(1_000)
      await sheets.keyboard.press('Enter')
      await expect.poll(async () => (await sizes(sheets, 7, 5)).row).toBe(MAX_ROW_PX)

      const rows = { startRow: 7, endRow: 7, startColumn: 0, endColumn: 20 }
      await sheets.evaluate(async (rows) => {
        const api = (window as unknown as DebugWindow).__genofficeDebug.univerAPI
        await api.executeCommand('sheet.command.set-row-height', { ranges: [rows], value: 40 })
        await api.executeCommand('sheet.command.set-row-is-auto-height', { ranges: [rows] })
      }, rows)
      await expect.poll(async () => (await sizes(sheets, 7, 5)).row).toBe(MAX_ROW_PX)

      await save(launched)
      await expect(() => {
        const tag = rowTag(workbook, 8)
        expect(tag).toContain(' ht="409.5"')
        expect(tag).not.toContain('customHeight')
      }).toPass({ timeout: 20_000 })

      await closeAndSaveVideo(launched, 'sheets-axis-limit-paste')
      ;[launched, sheets] = await launch(workbook, 'sheets-axis-limit-paste-reopen')
      expect((await sizes(sheets, 7, 5)).row).toBe(MAX_ROW_PX)
    } finally {
      await closeAndSaveVideo(launched, 'sheets-axis-limit-paste-reopen')
    }
  })
})
