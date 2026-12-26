import { test, expect } from '@playwright/test'
import { mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, type LaunchedApp } from './helpers'
import { cellCentre } from './sheets-grid'

// the preload exposes window.__genofficeDebug only under this env var
process.env.GENOFFICE_DEBUG_HOOKS = '1'

interface DebugRange {
  setValues(v: unknown[][]): Promise<unknown>
  getRawValues(): unknown[][]
}

type DebugWindow = Window & {
  __genofficeDebug: {
    univerAPI: {
      getActiveWorkbook(): {
        getActiveSheet(): {
          getRange(row: number, column: number, rows: number, columns: number): DebugRange
          insertRowBefore(row: number): unknown
        }
      }
    }
  }
}

const FORCE_STRING = 4
const text = (v: string): { v: string; t: number } => ({ v, t: FORCE_STRING })

async function openBlankSheet(launched: LaunchedApp, scratch: string): Promise<Page> {
  const { app, page } = launched
  await app.evaluate(({ app: electronApp }, dir) => {
    electronApp.setPath('documents', dir)
  }, scratch)

  await expect(page.locator('.quick-card').nth(1)).toContainText('AI Sheets')
  await page.locator('.quick-card').nth(1).click()

  const sheets = await waitForPageWithUrl(app, '://sheets/')
  await sheets.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
    timeout: 30_000,
  })
  await sheets.waitForTimeout(1_500)

  return sheets
}

function setValues(sheets: Page, row: number, column: number, values: unknown[][]): Promise<void> {
  return sheets.evaluate(
    async ({ row, column, values }) => {
      await (window as unknown as DebugWindow).__genofficeDebug.univerAPI
        .getActiveWorkbook()
        .getActiveSheet()
        .getRange(row, column, values.length, values[0]?.length ?? 1)
        .setValues(values)
    },
    { row, column, values },
  )
}

async function valueAt(sheets: Page, row: number, column: number): Promise<unknown> {
  const values = await sheets.evaluate(
    ({ row, column }) =>
      (window as unknown as DebugWindow).__genofficeDebug.univerAPI
        .getActiveWorkbook()
        .getActiveSheet()
        .getRange(row, column, 1, 1)
        .getRawValues(),
    { row, column },
  )
  return values[0]?.[0]
}

async function hoverCell(sheets: Page, row: number, column: number): Promise<void> {
  const { x, y } = await cellCentre(sheets, row, column)
  await sheets.mouse.move(x - 8, y - 3)
  await sheets.mouse.move(x, y, { steps: 4 })
}

test.describe('sheets: number stored as text card', () => {
  test('the card follows the marker through convert, ignore and a row insert', async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-num-text-'))
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-number-as-text-card',
    })
    try {
      const sheets = await openBlankSheet(launched, scratch)
      await setValues(sheets, 0, 0, [[text('123')], [text('456')], [text('20%')]])
      await setValues(sheets, 0, 1, [[7]])
      const card = sheets.locator('.num-text-card')
      const convert = card.locator('.num-text-card-convert')
      const ignore = card.locator('button:not(.num-text-card-convert)')
      const rest = async (): Promise<void> => {
        await hoverCell(sheets, 14, 6)
        await expect(card).toBeHidden()
      }
      const expectNoCard = async (row: number, column: number): Promise<void> => {
        await hoverCell(sheets, row, column)
        await sheets.waitForTimeout(700)
        await expect(card).toHaveCount(0)
      }

      await hoverCell(sheets, 0, 0)
      await expect(card).toBeVisible()
      await rest()
      await expectNoCard(0, 1)

      // formatted numeric text carries the marker too, and converts like typing it
      await hoverCell(sheets, 2, 0)
      await expect(card).toBeVisible()
      await convert.click()
      await expect.poll(() => valueAt(sheets, 2, 0)).toBe(0.2)
      await rest()
      await expectNoCard(2, 0)

      await hoverCell(sheets, 1, 0)
      await expect(card).toBeVisible()
      await ignore.click()
      await rest()
      await expectNoCard(1, 0)
      expect(await valueAt(sheets, 1, 0)).toBe('456')

      await hoverCell(sheets, 0, 0)
      await expect(card).toBeVisible()
      await convert.click()
      await expect.poll(() => valueAt(sheets, 0, 0)).toBe(123)
      await rest()

      // the ignored cell moves down a row: the ignore goes with it
      await sheets.evaluate(() => {
        ;(window as unknown as DebugWindow).__genofficeDebug.univerAPI
          .getActiveWorkbook()
          .getActiveSheet()
          .insertRowBefore(1)
      })
      await expect.poll(() => valueAt(sheets, 2, 0)).toBe('456')
      // the insert replays edited cells by value alone: make them text again
      await setValues(sheets, 1, 0, [[text('456')], [text('456')]])
      await rest()
      await expectNoCard(2, 0)
      await hoverCell(sheets, 1, 0)
      await expect(card).toBeVisible()
      await rest()

      // an ignore covers the value it was given for, not the next one typed there
      await setValues(sheets, 2, 0, [[text('789')]])
      await rest()
      await hoverCell(sheets, 2, 0)
      await expect(card).toBeVisible()
    } finally {
      await closeAndSaveVideo(launched, 'sheets-number-as-text-card')
    }
  })
})
