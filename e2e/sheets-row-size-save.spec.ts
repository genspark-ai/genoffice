import { test, expect } from '@playwright/test'
import { execSync } from 'node:child_process'
import { copyFile, mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import type { Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, type LaunchedApp } from './helpers'

process.env.GENOFFICE_DEBUG_HOOKS = '1'

const FIXTURE = resolve(__dirname, '../apps/sheets/fixtures/generated/compatibility-basic.xlsx')

interface FacadeSheet {
  getRange(
    row: number,
    column: number,
  ): { setValue(value: string): unknown; setWrap(wrap: boolean): unknown }
  getRowHeight(row: number): number
  getMaxRows(): number
}
interface Facade {
  getActiveWorkbook(): { getActiveSheet(): FacadeSheet; getId(): string }
  executeCommand(id: string, params?: unknown): Promise<boolean>
  undo(): Promise<boolean>
  redo(): Promise<boolean>
}

async function waitForWorkbook(page: Page): Promise<void> {
  await page.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
    timeout: 30_000,
  })
  await page.waitForTimeout(3_000)
}

async function open(videoDir: string): Promise<{ launched: LaunchedApp; workbook: string }> {
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-rowsize-e2e-'))
  const workbook = join(scratch, 'rows.xlsx')
  await copyFile(FIXTURE, workbook)
  const launched = await launchShell({ onboardingSeen: true, videoDir, openFile: workbook })
  return { launched, workbook }
}

async function save(launched: LaunchedApp): Promise<void> {
  await launched.app.evaluate(({ webContents }) => {
    const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
    wc?.send('menu:action', 'save')
  })
}

function rowTag(workbook: string, rowNumber: number): string | undefined {
  const xml = execSync(`unzip -p "${workbook}" xl/worksheets/sheet1.xml`).toString()
  return new RegExp(`<row\\b[^>]*\\br="${rowNumber}"[^>]*>`).exec(xml)?.[0]
}

test.describe('sheets: row sizes survive a save', () => {
  test('an auto-fitted row keeps its fitted height after save and reopen', async () => {
    const { launched, workbook } = await open('sheets-row-autofit-save')
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await waitForWorkbook(sheets)
      await sheets.evaluate(async () => {
        const api = (window as unknown as { __genofficeDebug: { univerAPI: Facade } })
          .__genofficeDebug.univerAPI
        const sheet = api.getActiveWorkbook().getActiveSheet()
        const cell = sheet.getRange(7, 5)
        cell.setValue('a wrapped note that needs several lines in a narrow column')
        cell.setWrap(true)
        await api.executeCommand('sheet.command.set-row-height', {
          ranges: [rows(7, 7)],
          value: 20,
        })
        await api.executeCommand('sheet.command.set-row-is-auto-height', {
          ranges: [rows(7, 7)],
        })
        function rows(startRow: number, endRow: number) {
          return { startRow, endRow, startColumn: 0, endColumn: 20 }
        }
      })
      const fitted = await sheets.evaluate(() =>
        (
          window as unknown as { __genofficeDebug: { univerAPI: Facade } }
        ).__genofficeDebug.univerAPI
          .getActiveWorkbook()
          .getActiveSheet()
          .getRowHeight(7),
      )
      expect(fitted).toBeGreaterThan(30)

      await save(launched)
      await expect(() => {
        const tag = rowTag(workbook, 8)
        expect(tag).toContain(` ht="${Math.round(fitted * 0.75 * 100) / 100}"`)
        expect(tag).not.toContain('customHeight')
      }).toPass({ timeout: 20_000 })

      await waitForWorkbook(sheets)
      const reopened = await sheets.evaluate(() =>
        (
          window as unknown as { __genofficeDebug: { univerAPI: Facade } }
        ).__genofficeDebug.univerAPI
          .getActiveWorkbook()
          .getActiveSheet()
          .getRowHeight(7),
      )
      expect(reopened).toBeGreaterThan(30)
    } finally {
      await closeAndSaveVideo(launched, 'sheets-row-autofit-save')
    }
  })

  test('undoing an auto-fit saves the height the row had before it', async () => {
    const { launched, workbook } = await open('sheets-row-autofit-undo-save')
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await waitForWorkbook(sheets)
      const rowHeight = () =>
        sheets.evaluate(() =>
          (
            window as unknown as { __genofficeDebug: { univerAPI: Facade } }
          ).__genofficeDebug.univerAPI
            .getActiveWorkbook()
            .getActiveSheet()
            .getRowHeight(7),
        )
      const run = (step: 'fit' | 'undo') =>
        sheets.evaluate(async (step) => {
          const api = (window as unknown as { __genofficeDebug: { univerAPI: Facade } })
            .__genofficeDebug.univerAPI
          const rows = { startRow: 7, endRow: 7, startColumn: 0, endColumn: 20 }
          if (step === 'undo') return api.undo()
          const cell = api.getActiveWorkbook().getActiveSheet().getRange(7, 5)
          cell.setValue('a wrapped note that needs several lines in a narrow column')
          cell.setWrap(true)
          await api.executeCommand('sheet.command.set-row-height', { ranges: [rows], value: 40 })
          return api.executeCommand('sheet.command.set-row-is-auto-height', { ranges: [rows] })
        }, step)

      await run('fit')
      const fitted = await rowHeight()
      expect(fitted).toBeGreaterThan(40)
      await run('undo')
      await expect.poll(rowHeight).toBe(40)

      // the row shows its own 40 px (30 pt) again, and that is what is saved
      await save(launched)
      await expect(() => {
        expect(rowTag(workbook, 8)).toContain(' ht="30" customHeight="1"')
      }).toPass({ timeout: 20_000 })
    } finally {
      await closeAndSaveVideo(launched, 'sheets-row-autofit-undo-save')
    }
  })

  test('undoing a many-row resize several times still saves', async () => {
    const { launched, workbook } = await open('sheets-row-resize-undo-save')
    try {
      const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
      await waitForWorkbook(sheets)
      await sheets.evaluate(async () => {
        const api = (window as unknown as { __genofficeDebug: { univerAPI: Facade } })
          .__genofficeDebug.univerAPI
        const sheet = api.getActiveWorkbook().getActiveSheet()
        const rows = (startRow: number, endRow: number) => ({
          startRow,
          endRow,
          startColumn: 0,
          endColumn: 20,
        })
        const last = Math.min(sheet.getMaxRows(), 900) - 1
        await api.executeCommand('sheet.command.set-row-height', {
          ranges: [rows(0, last)],
          value: 30,
        })
        for (let round = 0; round < 3; round += 1) {
          await api.undo()
          await api.redo()
        }
        await api.undo()
        await api.executeCommand('sheet.command.set-row-height', {
          ranges: [rows(1, 1)],
          value: 40,
        })
      })

      await save(launched)
      await expect(() => {
        expect(rowTag(workbook, 2)).toContain(' ht="30" customHeight="1"')
      }).toPass({ timeout: 20_000 })
      expect(rowTag(workbook, 1) ?? '').not.toContain('customHeight')
      expect(rowTag(workbook, 3) ?? '').not.toContain('customHeight')
    } finally {
      await closeAndSaveVideo(launched, 'sheets-row-resize-undo-save')
    }
  })
})
