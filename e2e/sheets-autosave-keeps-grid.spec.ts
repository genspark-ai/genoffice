import { test, expect } from '@playwright/test'
import { execSync } from 'node:child_process'
import { copyFile, mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import type { Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * AutoSave used to reopen the workbook after every write: the grid was torn
 * down and rebuilt, and a cell editor opened while the save was in flight was
 * closed under the reader, losing what had been typed (genoffice#3207).
 */
const FIXTURE = resolve(__dirname, '../apps/sheets/fixtures/generated/compatibility-basic.xlsx')

async function freeCell(page: Page): Promise<{ x: number; y: number }> {
  const grid = await page.evaluate(() => {
    for (const canvas of document.querySelectorAll('canvas')) {
      const rect = canvas.getBoundingClientRect()
      if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
    }
    return null
  })
  if (!grid) throw new Error('worksheet canvas not found')
  // a column to the right of the fixture's own cells, row 1
  return { x: grid.x + 46 + 5 * 88 + 40, y: grid.y + 24 + 12 }
}

function savedText(path: string): string {
  return execSync(
    `unzip -p "${path}" xl/worksheets/sheet1.xml xl/sharedStrings.xml 2>/dev/null || true`,
  ).toString()
}

test('sheets: AutoSave writes the file without rebuilding the grid or closing the cell editor', async () => {
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-sheets-autosave-'))
  const workbook = join(scratch, 'autosave.xlsx')
  await copyFile(FIXTURE, workbook)

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-autosave-keeps-grid',
    openFile: workbook,
    settings: { autoSaveDefault: true, autoSaveDefaultUpdatedAt: Date.now() },
  })
  try {
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    await sheets.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
      timeout: 30_000,
    })
    await sheets.waitForTimeout(1_500)
    await expect(sheets.locator('.autosave-toggle input')).toBeChecked()

    await sheets.evaluate(() => {
      const counter = { removed: 0 }
      ;(window as unknown as { __gridRebuilds: typeof counter }).__gridRebuilds = counter
      new MutationObserver((records) => {
        for (const record of records) {
          for (const node of record.removedNodes) {
            if (
              node instanceof HTMLElement &&
              (node.tagName === 'CANVAS' || node.querySelector('canvas'))
            )
              counter.removed += 1
          }
        }
      }).observe(document.body, { childList: true, subtree: true })
    })
    const gridRebuilds = () =>
      sheets.evaluate(
        () => (window as unknown as { __gridRebuilds: { removed: number } }).__gridRebuilds.removed,
      )
    // the AutoSave tick runs every 30 s and when the window loses focus
    const autoSaveTick = () => sheets.evaluate(() => window.dispatchEvent(new Event('blur')))

    const cell = await freeCell(sheets)
    await sheets.mouse.click(cell.x, cell.y)
    await sheets.keyboard.type('first', { delay: 40 })
    await sheets.keyboard.press('Enter')
    await sheets.waitForTimeout(400)

    // start the next cell while the save of the first is in flight
    await autoSaveTick()
    await sheets.keyboard.type('secondcellvalue', { delay: 60 })
    await sheets.keyboard.press('Enter')
    await expect(() => expect(savedText(workbook)).toContain('>first<')).toPass({
      timeout: 15_000,
    })
    expect(await gridRebuilds()).toBe(0)

    await sheets.waitForTimeout(400)
    await autoSaveTick()
    await expect(() => expect(savedText(workbook)).toContain('>secondcellvalue<')).toPass({
      timeout: 15_000,
    })
    expect(savedText(workbook)).toContain('>first<')
    expect(await gridRebuilds()).toBe(0)
  } finally {
    await closeAndSaveVideo(launched, 'sheets-autosave-keeps-grid')
  }
})
