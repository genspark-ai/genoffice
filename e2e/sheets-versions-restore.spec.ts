import { test, expect, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { blankXlsxBuffer } from '@genoffice/xlsx-gateway/gateway/csv-import-xlsx'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import type { ElectronApplication } from '@playwright/test'

/**
 * Restore for a workbook created with "New spreadsheet" (quick-create): the
 * tab starts on a temp backing file and the first Save goes through Save As
 * (user screenshot: restore on such a workbook failed with
 * "shell:versions:restore: ENOENT"). Covers both the saved-away workbook and
 * the temp-backing path (quiet saves).
 */

async function shellChrome(app: ElectronApplication): Promise<Page> {
  const deadline = Date.now() + 20_000
  for (;;) {
    for (const w of app.windows()) {
      if (
        (await w
          .locator('.tab-versions-btn')
          .count()
          .catch(() => 0)) > 0
      )
        return w
    }
    if (Date.now() >= deadline) throw new Error('no shell chrome window')
    await app.waitForEvent('window', { timeout: 300 }).catch(() => {})
  }
}

async function gridPoint(page: Page): Promise<{ x: number; y: number }> {
  const grid = await page.evaluate(() => {
    for (const canvas of document.querySelectorAll('canvas')) {
      const rect = canvas.getBoundingClientRect()
      if (rect.width > 500 && rect.height > 300) return { x: rect.x, y: rect.y }
    }
    return null
  })
  if (!grid) throw new Error('worksheet canvas not found')
  return grid
}

async function cellText(filePath: string, part = 'sheet1.xml'): Promise<string> {
  const zip = await JSZip.loadAsync(await readFile(filePath))
  const file = zip.file(`xl/worksheets/${part}`)
  if (!file) throw new Error(`missing ${part} in ${filePath}`)
  return file.async('string')
}

test('restore a new blank workbook saved through Save As', async () => {
  test.setTimeout(300_000)
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-sheets-restore-'))
  const workbook = join(scratch, 'restored.xlsx')
  const launched = await launchShell({ onboardingSeen: true, videoDir: 'sheets-restore-saveas' })
  try {
    const { app, page } = launched
    await app.evaluate(({ app: electronApp }, dir) => {
      electronApp.setPath('documents', dir)
    }, scratch)
    await app.evaluate(({ dialog }, target) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: target })
    }, workbook)

    await page.locator('.quick-card').nth(1).click()
    const sheets = await waitForPageWithUrl(app, '://sheets/')
    await sheets.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
      timeout: 30_000,
    })
    await sheets.waitForTimeout(1500)
    const grid = await gridPoint(sheets)
    await sheets.mouse.click(grid.x + 46 + 43, grid.y + 24 + 12)
    await sheets.keyboard.type('111', { delay: 30 })
    await sheets.keyboard.press('Enter')
    // first edit saves through Save As to the picked path
    await app.evaluate(({ webContents }) => {
      webContents
        .getAllWebContents()
        .find((w) => w.getURL().includes('://sheets/'))
        ?.send('menu:action', 'save')
    })
    await expect
      .poll(
        async () => {
          try {
            return (await cellText(workbook, 'sheet1.xml')).includes('<v>111</v>')
          } catch {
            return false
          }
        },
        { timeout: 20_000 },
      )
      .toBe(true)
    // let the save's session swap settle before the next cell edit lands
    await sheets.waitForTimeout(1500)

    // second version: another cell, another save
    await sheets.mouse.click(grid.x + 46 + 43, grid.y + 24 + 12 + 40)
    await sheets.keyboard.type('222', { delay: 30 })
    await sheets.keyboard.press('Enter')
    await sheets.waitForTimeout(500)
    await app.evaluate(({ webContents }) => {
      webContents
        .getAllWebContents()
        .find((w) => w.getURL().includes('://sheets/'))
        ?.send('menu:action', 'save')
    })
    await expect
      .poll(
        async () => {
          try {
            return (await cellText(workbook, 'sheet1.xml')).includes('<v>222</v>')
          } catch {
            return false
          }
        },
        { timeout: 20_000 },
      )
      .toBe(true)

    // open the drawer and restore the OLDEST version (111, no 222)
    await page.locator('.tab-versions-btn').click()
    const drawer = page.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    await expect
      .poll(async () => drawer.locator('.sv-node').count(), { timeout: 20_000 })
      .toBeGreaterThanOrEqual(2)
    await drawer.locator('.sv-node').last().locator('.sv-restore-btn').click()
    await expect(drawer.locator('.sv-confirm')).toBeVisible({ timeout: 10_000 })
    await drawer.locator('.sv-confirm .sv-restore-btn').click()

    await expect
      .poll(
        async () => {
          try {
            const xml = await cellText(workbook, 'sheet1.xml')
            return xml.includes('<v>111</v>') && !xml.includes('<v>222</v>')
          } catch {
            return false
          }
        },
        { timeout: 25_000, message: 'restored workbook carries the old version' },
      )
      .toBe(true)
    await expect(drawer.locator('.sv-notice')).toBeHidden()
  } finally {
    await closeAndSaveVideo(launched, 'sheets-restore-saveas')
  }
})

test('restore recreates a missing workbook directory', async () => {
  test.setTimeout(300_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-sheets-restore-missing-'))
  const nested = join(dir, 'folder', 'restored.xlsx')
  await mkdir(join(dir, 'folder'), { recursive: true })
  await writeFile(nested, await blankXlsxBuffer())
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-restore-missing-dir',
    openFile: nested,
  })
  try {
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    await sheets.waitForTimeout(2500)
    const chrome = await shellChrome(launched.app)
    await chrome.locator('.tab-versions-btn').click()
    const drawer = chrome.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    // v1 = the blank fixture; v2 = an external edit (byte change)
    await drawer.locator('.sv-commit-input').fill('v1-original')
    await drawer.locator('.sv-commit-btn').click()
    await expect(drawer.locator('.sv-message', { hasText: 'v1-original' })).toBeVisible({
      timeout: 20_000,
    })
    const zip = await JSZip.loadAsync(await readFile(nested))
    const sheetFile = zip.file('xl/worksheets/sheet1.xml')!
    const sheetXml = await sheetFile.async('string')
    zip.file('xl/worksheets/sheet1.xml', `${sheetXml}<!-- EXT -->`)
    await writeFile(nested, await zip.generateAsync({ type: 'nodebuffer' }))
    await expect
      .poll(async () => drawer.locator('.sv-changes-indicator').count(), { timeout: 8_000 })
      .toBeGreaterThanOrEqual(1)
    await drawer.locator('.sv-commit-input').fill('v2-changed')
    await drawer.locator('.sv-commit-btn').click()
    await expect(drawer.locator('.sv-message', { hasText: 'v2-changed' })).toBeVisible({
      timeout: 20_000,
    })

    // the workbook folder vanishes behind the open tab (temp/import cleanup,
    // an external move): restoring must recreate it instead of ENOENT
    await rm(join(dir, 'folder'), { recursive: true, force: true })
    await drawer.locator('.sv-node', { hasText: 'v1-original' }).locator('.sv-restore-btn').click()
    await expect(drawer.locator('.sv-confirm')).toBeVisible({ timeout: 10_000 })
    await drawer.locator('.sv-confirm .sv-restore-btn').click()

    await expect
      .poll(
        async () => {
          try {
            const bytes = await readFile(nested)
            return !bytes.toString('latin1').includes('EXT')
          } catch {
            return false
          }
        },
        { timeout: 25_000, message: 'restore recreated the missing directory' },
      )
      .toBe(true)
    await expect(drawer.locator('.sv-notice')).toBeHidden()
  } finally {
    await closeAndSaveVideo(launched, 'sheets-restore-missing-dir')
  }
})

test('restore a new blank workbook kept on its temp backing path', async () => {
  test.setTimeout(300_000)
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-sheets-restore-temp-'))
  const launched = await launchShell({ onboardingSeen: true, videoDir: 'sheets-restore-temp' })
  try {
    const { app, page } = launched
    await app.evaluate(({ app: electronApp }, dir) => {
      electronApp.setPath('documents', dir)
    }, scratch)
    await page.locator('.quick-card').nth(1).click()
    const sheets = await waitForPageWithUrl(app, '://sheets/')
    await sheets.waitForFunction(() => document.body.textContent?.includes('Sheet1'), null, {
      timeout: 30_000,
    })
    await sheets.waitForTimeout(1500)
    const grid = await gridPoint(sheets)
    await sheets.mouse.click(grid.x + 46 + 43, grid.y + 24 + 12)
    await sheets.keyboard.type('111', { delay: 30 })
    await sheets.keyboard.press('Enter')
    // Save As picker answered with a path under the temp backing directory
    // (keep the quick-create temp-backing identity): first save writes there
    const backing = await page.evaluate(async () => {
      // the temp backing path is the tab's filePath; ask the shell tabs model
      const tabs = await (
        window as unknown as {
          aiOfficeTabs: {
            list: () => Promise<Array<{ kind: string; active: boolean; filePath?: string }>>
          }
        }
      ).aiOfficeTabs.list()
      return tabs.find((t) => t.kind === 'sheets' && t.active)?.filePath ?? ''
    })
    expect(backing.endsWith('.xlsx')).toBe(true)
    await app.evaluate(({ dialog }, target) => {
      dialog.showSaveDialog = async () => ({ canceled: false, filePath: target })
    }, backing)
    await app.evaluate(({ webContents }) => {
      webContents
        .getAllWebContents()
        .find((w) => w.getURL().includes('://sheets/'))
        ?.send('menu:action', 'save')
    })
    await expect
      .poll(
        async () => {
          try {
            return (await cellText(backing, 'sheet1.xml')).includes('<v>111</v>')
          } catch {
            return false
          }
        },
        { timeout: 20_000 },
      )
      .toBe(true)
    // let the save's session swap settle before the next cell edit lands
    await sheets.waitForTimeout(1500)

    // second version on the same path
    await sheets.mouse.click(grid.x + 46 + 43, grid.y + 24 + 12 + 40)
    await sheets.keyboard.type('222', { delay: 30 })
    await sheets.keyboard.press('Enter')
    await sheets.waitForTimeout(500)
    await app.evaluate(({ webContents }) => {
      webContents
        .getAllWebContents()
        .find((w) => w.getURL().includes('://sheets/'))
        ?.send('menu:action', 'save')
    })
    await expect
      .poll(
        async () => {
          try {
            return (await cellText(backing, 'sheet1.xml')).includes('<v>222</v>')
          } catch {
            return false
          }
        },
        { timeout: 20_000 },
      )
      .toBe(true)

    await page.locator('.tab-versions-btn').click()
    const drawer = page.locator('.sv-drawer')
    await expect(drawer).toBeVisible({ timeout: 20_000 })
    await expect
      .poll(async () => drawer.locator('.sv-node').count(), { timeout: 20_000 })
      .toBeGreaterThanOrEqual(2)
    await drawer.locator('.sv-node').last().locator('.sv-restore-btn').click()
    await expect(drawer.locator('.sv-confirm')).toBeVisible({ timeout: 10_000 })
    await drawer.locator('.sv-confirm .sv-restore-btn').click()

    await expect
      .poll(
        async () => {
          try {
            const xml = await cellText(backing, 'sheet1.xml')
            return xml.includes('<v>111</v>') && !xml.includes('<v>222</v>')
          } catch {
            return false
          }
        },
        { timeout: 25_000, message: 'restored temp-backing workbook carries the old version' },
      )
      .toBe(true)
    await expect(drawer.locator('.sv-notice')).toBeHidden()
  } finally {
    await closeAndSaveVideo(launched, 'sheets-restore-temp')
  }
})
