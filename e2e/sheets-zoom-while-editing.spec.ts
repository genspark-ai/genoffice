import { test, expect } from '@playwright/test'
import { mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, screenshotPath } from './helpers'

// the preload exposes window.__genofficeDebug only under this env var; the spec
// reads the edited cell back through Univer's Facade
process.env.GENOFFICE_DEBUG_HOOKS = '1'

/**
 * Ctrl+wheel must keep zooming while a cell is being edited (Excel does), and
 * the open editor must be laid out on its cell at the new ratio rather than
 * left at the size it was opened with. Sheet zoom scales the whole scene, so
 * every corner of the editor's box scales with the ratio: that is what the
 * assertions below hold the overlay to at 110% and 90%.
 */

interface EditorBox {
  left: number
  top: number
  width: number
  height: number
}

/**
 * The cell editor is an absolutely positioned div over the grid whose inline
 * style carries the rect the editor bridge computed; Univer parks it at
 * -1000px while no editor is open.
 */
async function editorBox(sheets: Page): Promise<EditorBox> {
  const box = await sheets.evaluate(() => {
    const host = document.getElementById('univer-container')
    if (!host) return null
    for (const el of host.querySelectorAll<HTMLElement>('div.univer-z-10.univer-flex')) {
      if (!el.querySelector('canvas')) continue
      const left = Number.parseFloat(el.style.left)
      const top = Number.parseFloat(el.style.top)
      const width = Number.parseFloat(el.style.width)
      const height = Number.parseFloat(el.style.height)
      if (!(width > 0 && height > 0) || !(left >= 0 && top >= 0)) continue
      return { left, top, width, height }
    }
    return null
  })
  if (!box) throw new Error('no open cell editor found over the grid')
  return box
}

function near(actual: number, expected: number, tolerance = 2): void {
  expect(Math.abs(actual - expected)).toBeLessThanOrEqual(tolerance)
}

async function gridOrigin(sheets: Page): Promise<{ x: number; y: number }> {
  const grid = await sheets.evaluate(() => {
    for (const canvas of document.querySelectorAll('canvas')) {
      const rect = canvas.getBoundingClientRect()
      if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
    }
    return null
  })
  if (!grid) throw new Error('worksheet canvas not found')
  return grid
}

/** One Ctrl+wheel notch over the grid; `notches` < 0 zooms out. */
async function ctrlWheel(sheets: Page, origin: { x: number; y: number }, notches: number) {
  const direction = notches > 0 ? -1 : 1
  await sheets.mouse.move(origin.x + 300, origin.y + 200)
  await sheets.keyboard.down('Control')
  try {
    for (let i = 0; i < Math.abs(notches); i += 1) {
      await sheets.mouse.wheel(0, direction * 100)
      // a wheel notch is a sparse gesture: pace them past the classifier's gap
      await sheets.waitForTimeout(300)
    }
  } finally {
    await sheets.keyboard.up('Control')
  }
}

test.describe('sheets: Ctrl+wheel zoom with a cell editor open', () => {
  test('keeps zooming and lays the open editor out on its cell', async () => {
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-sheets-zoom-edit-'))
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-zoom-while-editing',
    })
    try {
      const { app, page } = launched
      // keep the auto-created workbook out of the real ~/Documents/GenOffice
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

      const origin = await gridOrigin(sheets)
      // A1, with the editor left open: its box gives the row/column headers and
      // the size of one cell on a blank sheet. The point is the middle of A1
      // at a ratio of 1, scaled by the one 100% draws at (0.75 on a Mac)
      const ratio = await sheets.evaluate(() => {
        const debug = (window as unknown as Record<string, unknown>).__genofficeDebug as {
          univerAPI: { getActiveWorkbook(): { getActiveSheet(): { getZoom(): number } } }
        }
        return debug.univerAPI.getActiveWorkbook().getActiveSheet().getZoom()
      })
      await sheets.mouse.click(origin.x + (46 + 43) * ratio, origin.y + (24 + 12) * ratio)
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('A1')
      await sheets.keyboard.type('1', { delay: 50 })
      const a1 = await editorBox(sheets)
      expect(a1.width).toBeGreaterThan(20)
      expect(a1.height).toBeGreaterThan(10)

      // the editor for C4 sits on C4: two columns right of, three rows below A1
      await sheets.keyboard.press('Escape')
      for (let i = 0; i < 3; i += 1) await sheets.keyboard.press('ArrowDown')
      for (let i = 0; i < 2; i += 1) await sheets.keyboard.press('ArrowRight')
      await expect(sheets.locator('[data-u-comp="defined-name"] input')).toHaveValue('C4')
      await sheets.keyboard.type('2', { delay: 50 })
      const base = await editorBox(sheets)
      near(base.left, a1.left + 2 * a1.width)
      near(base.top, a1.top + 3 * a1.height)
      near(base.width, a1.width)
      near(base.height, a1.height)

      // one notch up: 110%
      await ctrlWheel(sheets, origin, 1)
      await expect(sheets.locator('.zoom-value')).toHaveText('110%')
      await expect
        .poll(async () => (await editorBox(sheets)).width, { timeout: 5_000 })
        .toBeGreaterThan(base.width * 1.05)
      const zoomedIn = await editorBox(sheets)
      near(zoomedIn.width, base.width * 1.1)
      near(zoomedIn.height, base.height * 1.1)
      near(zoomedIn.left, base.left * 1.1)
      near(zoomedIn.top, base.top * 1.1)
      await sheets.screenshot({ path: screenshotPath('sheets-zoom-editor-110') })

      // the text inside the editor is laid out at the new ratio, so typing more
      // into it does not move or resize the box off its cell
      await sheets.keyboard.type('3', { delay: 50 })
      const stillZoomedIn = await editorBox(sheets)
      near(stillZoomedIn.left, zoomedIn.left)
      near(stillZoomedIn.top, zoomedIn.top)
      near(stillZoomedIn.width, zoomedIn.width)
      near(stillZoomedIn.height, zoomedIn.height)

      // two notches down: 90%, back through 100%
      await ctrlWheel(sheets, origin, -2)
      await expect(sheets.locator('.zoom-value')).toHaveText('90%')
      await expect
        .poll(async () => (await editorBox(sheets)).width, { timeout: 5_000 })
        .toBeLessThan(base.width * 0.95)
      const zoomedOut = await editorBox(sheets)
      near(zoomedOut.width, base.width * 0.9)
      near(zoomedOut.height, base.height * 0.9)
      near(zoomedOut.left, base.left * 0.9)
      near(zoomedOut.top, base.top * 0.9)
      await sheets.screenshot({ path: screenshotPath('sheets-zoom-editor-90') })

      // the edit survived both zooms, on the same cell
      await sheets.keyboard.type('4', { delay: 50 })
      await sheets.keyboard.press('Enter')
      const value = await sheets.evaluate(() => {
        const debug = (window as unknown as Record<string, unknown>).__genofficeDebug as {
          univerAPI: {
            getActiveWorkbook(): {
              getActiveSheet(): {
                getRange(
                  row: number,
                  column: number,
                  rows: number,
                  columns: number,
                ): {
                  getValue(): unknown
                }
              }
            }
          }
        }
        const sheet = debug.univerAPI.getActiveWorkbook().getActiveSheet()
        return sheet.getRange(3, 2, 1, 1).getValue()
      })
      // the cell holds what was typed across both zooms (Univer types "234" as
      // a number, so compare its text form)
      expect(String(value)).toBe('234')
    } finally {
      await closeAndSaveVideo(launched, 'sheets-zoom-while-editing')
    }
  })
})
