import { test, expect } from '@playwright/test'
import { execSync } from 'node:child_process'
import { mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, screenshotPath } from './helpers'

// the preload exposes window.__genofficeDebug only under this env var; the
// spec seeds cells and reads them back through Univer's Facade
process.env.GENOFFICE_DEBUG_HOOKS = '1'

type Rect = { x: number; y: number; width: number; height: number }

interface FacadeRange {
  setValues(values: number[][]): unknown
  getCellRect(): Rect
  getFormula(): string
  getValue(): unknown
}

function range(page: Page, row: number, column: number) {
  return page.evaluateHandle(
    ([r, c]) => {
      const debug = (window as unknown as Record<string, unknown>).__genofficeDebug as {
        univerAPI: {
          getActiveWorkbook(): {
            getActiveSheet(): { getRange(row: number, column: number): FacadeRange }
          }
        }
      }
      return debug.univerAPI.getActiveWorkbook().getActiveSheet().getRange(r, c)
    },
    [row, column] as const,
  )
}

async function cell(page: Page, row: number, column: number) {
  return (await range(page, row, column)).evaluate((r) => ({
    formula: r.getFormula(),
    value: r.getValue(),
  }))
}

/**
 * genoffice#3065: an entry typed with a leading + or - is a formula, as in
 * Excel, and a cell clicked while typing it adds its reference.
 */
test.describe('sheets: entries that start with + or -', () => {
  test('+20*20 computes, clicks and arrows add references, values and text stay', async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-sheets-leading-sign-'))
    const launched = await launchShell({ onboardingSeen: true, videoDir: 'sheets-leading-sign' })
    try {
      const { app, page } = launched
      await app.evaluate(({ app: electronApp }, dir) => {
        electronApp.setPath('documents', dir)
      }, scratch)
      const workbook = join(scratch, 'leading-sign.xlsx')
      await app.evaluate(({ dialog }, target) => {
        dialog.showSaveDialog = async () => ({ canceled: false, filePath: target })
      }, workbook)

      await page.locator('.quick-card').nth(1).click()
      const sheets = await waitForPageWithUrl(app, '://sheets/')
      await sheets.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
        timeout: 30_000,
      })
      const gridHandle = await sheets.waitForFunction(
        () => {
          for (const canvas of document.querySelectorAll('canvas')) {
            const rect = canvas.getBoundingClientRect()
            if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
          }
          return null
        },
        null,
        { timeout: 30_000 },
      )
      const grid = (await gridHandle.jsonValue()) as { x: number; y: number }
      await sheets.waitForTimeout(1_500)

      const click = async (row: number, column: number) => {
        const rect = await (await range(sheets, row, column)).evaluate((r) => r.getCellRect())
        await sheets.mouse.click(
          grid.x + rect.x + rect.width / 2,
          grid.y + rect.y + rect.height / 2,
        )
      }
      const nameBox = sheets.locator('[data-u-comp="defined-name"] input')

      await click(0, 0)
      await expect(nameBox).toHaveValue('A1')
      for (const typed of ['+20*20', '-5', '- item one', '+', '-5%']) {
        await sheets.keyboard.type(typed, { delay: 40 })
        await sheets.keyboard.press('Enter')
      }
      await expect(nameBox).toHaveValue('A6')
      await expect(async () => {
        expect(await cell(sheets, 0, 0)).toEqual({ formula: '=+20*20', value: 400 })
        expect(await cell(sheets, 1, 0)).toEqual({ formula: '', value: -5 })
        expect(await cell(sheets, 2, 0)).toEqual({ formula: '', value: '- item one' })
        expect(await cell(sheets, 3, 0)).toEqual({ formula: '', value: '+' })
        expect((await cell(sheets, 4, 0)).formula).toBe('')
      }).toPass({ timeout: 10_000 })

      await (await range(sheets, 0, 1)).evaluate((r) => r.setValues([[3]]))
      await (await range(sheets, 0, 2)).evaluate((r) => r.setValues([[4]]))

      // D1: + click B1 * click C1
      await click(0, 3)
      await expect(nameBox).toHaveValue('D1')
      await sheets.keyboard.type('+', { delay: 40 })
      await click(0, 1)
      await sheets.keyboard.type('*', { delay: 40 })
      await click(0, 2)
      await sheets.screenshot({ path: screenshotPath('sheets-leading-sign-picking') })
      await sheets.keyboard.press('Enter')
      await expect(async () => {
        expect(await cell(sheets, 0, 3)).toEqual({ formula: '=+B1*C1', value: 12 })
      }).toPass({ timeout: 10_000 })

      // D2: the same started with -
      await click(1, 3)
      await sheets.keyboard.type('-', { delay: 40 })
      await click(0, 1)
      await sheets.keyboard.type('*', { delay: 40 })
      await click(0, 2)
      await sheets.keyboard.press('Enter')
      await expect(async () => {
        expect(await cell(sheets, 1, 3)).toEqual({ formula: '=-B1*C1', value: -12 })
      }).toPass({ timeout: 10_000 })

      // E1: an arrow key picks the neighbour
      await click(0, 4)
      await sheets.keyboard.type('+', { delay: 40 })
      await sheets.keyboard.press('ArrowLeft')
      await sheets.keyboard.press('Enter')
      await expect(async () => {
        expect(await cell(sheets, 0, 4)).toEqual({ formula: '=+D1', value: 12 })
      }).toPass({ timeout: 10_000 })

      // F1: after an operand the click commits the entry and moves on
      await click(0, 5)
      await sheets.keyboard.type('+B1', { delay: 40 })
      await click(0, 2)
      await expect(nameBox).toHaveValue('C1')
      await expect(async () => {
        expect(await cell(sheets, 0, 5)).toEqual({ formula: '=+B1', value: 3 })
      }).toPass({ timeout: 10_000 })

      // G1: a drag across cells adds the range
      const center = async (row: number, column: number) => {
        const rect = await (await range(sheets, row, column)).evaluate((r) => r.getCellRect())
        return { x: grid.x + rect.x + rect.width / 2, y: grid.y + rect.y + rect.height / 2 }
      }
      await click(0, 6)
      await sheets.keyboard.type('+SUM(', { delay: 40 })
      const from = await center(0, 1)
      const to = await center(0, 2)
      await sheets.mouse.move(from.x, from.y)
      await sheets.mouse.down()
      // longer than the delay after which Univer redraws the picked ranges
      await sheets.waitForTimeout(150)
      await sheets.mouse.move(to.x, to.y, { steps: 5 })
      await sheets.mouse.up()
      await sheets.keyboard.press('Enter')
      await expect(async () => {
        expect(await cell(sheets, 0, 6)).toEqual({ formula: '=+SUM(B1:C1)', value: 7 })
      }).toPass({ timeout: 10_000 })

      // G2: a press held as long as a hand holds it still picks the cell
      await click(1, 6)
      await sheets.keyboard.type('-', { delay: 40 })
      await sheets.mouse.move(from.x, from.y)
      await sheets.mouse.down()
      await sheets.waitForTimeout(150)
      await sheets.mouse.up()
      await sheets.keyboard.press('Enter')
      await expect(async () => {
        expect(await cell(sheets, 1, 6)).toEqual({ formula: '=-B1', value: -3 })
      }).toPass({ timeout: 10_000 })

      // H1: Escape after picking started keeps what the cell held
      await (await range(sheets, 0, 7)).evaluate((r) => r.setValues([[9]]))
      await click(0, 7)
      await sheets.keyboard.type('-', { delay: 40 })
      await click(0, 1)
      await sheets.keyboard.press('Escape')
      await click(1, 7)
      await expect(nameBox).toHaveValue('H2')
      expect(await cell(sheets, 0, 7)).toEqual({ formula: '', value: 9 })

      await sheets.waitForTimeout(1_000)
      await app.evaluate(({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        wc?.send('menu:action', 'save')
      })
      await expect(() => {
        const xml = execSync(`unzip -p "${workbook}" xl/worksheets/sheet1.xml`).toString()
        const saved = (ref: string) =>
          new RegExp(`<c r="${ref}"[^>]*>(.*?)</c>`).exec(xml)?.[1] ?? ''
        expect(saved('A1')).toBe('<f>+20*20</f><v>400</v>')
        expect(saved('A2')).toBe('<v>-5</v>')
        expect(saved('D1')).toBe('<f>+B1*C1</f><v>12</v>')
        expect(saved('D2')).toBe('<f>-B1*C1</f><v>-12</v>')
        expect(saved('H1')).toBe('<v>9</v>')
      }).toPass({ timeout: 15_000 })
    } finally {
      await closeAndSaveVideo(launched, 'sheets-leading-sign')
    }
  })
})
