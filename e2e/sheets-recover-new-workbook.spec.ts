import { test, expect } from '@playwright/test'
import { mkdtemp, readdir, readFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Page } from '@playwright/test'
import JSZip from 'jszip'
import {
  closeAndSaveVideo,
  launchShell,
  screenshotPath,
  waitForPageWithUrl,
  type LaunchedApp,
} from './helpers'

const WORK = 'an hour of work'
const env = { GENOFFICE_DEBUG_HOOKS: '1' }

interface Facade {
  getActiveWorkbook(): {
    getActiveSheet(): {
      getRange(a1: string): { getValue(): unknown; setValue(value: string): unknown }
    } | null
  } | null
}

function cellA1(sheets: Page, value?: string): Promise<unknown> {
  return sheets.evaluate((text) => {
    const debug = (window as unknown as { __genofficeDebug?: { univerAPI: Facade } })
      .__genofficeDebug
    const range = debug?.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getRange('A1')
    if (text !== undefined) range?.setValue(text)
    return range?.getValue() ?? null
  }, value)
}

/** Types into a new workbook and saves nothing. */
async function newWorkbook(launched: LaunchedApp): Promise<Page> {
  await launched.page.locator('.quick-card').nth(1).click()
  const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
  await expect.poll(() => cellA1(sheets, WORK), { timeout: 30_000 }).toBe(WORK)
  return sheets
}

async function expectRecoveryCopies(
  launched: LaunchedApp,
  count: number,
  timeout: number,
): Promise<void> {
  const copies = async (): Promise<string[]> => {
    const names = await readdir(join(launched.userDataDir, 'sheets-autosave')).catch(() => [])
    return names.filter((name) => name.endsWith('.xlsx'))
  }
  await expect.poll(copies, { timeout }).toHaveLength(count)
}

/** An AutoSave has moved the work out of the journal, but there is no file yet. */
async function autosavedWorkbook(launched: LaunchedApp): Promise<void> {
  const sheets = await newWorkbook(launched)
  await sheets.getByText('AutoSave', { exact: true }).first().click()
  // AutoSave also runs when the window loses the focus
  await sheets.evaluate(() => window.dispatchEvent(new Event('blur')))
  await expectRecoveryCopies(launched, 1, 20_000)
}

/** Closes the tab and answers the question about the unsaved work. */
async function closeTab(launched: LaunchedApp, answer: 'Save' | "Don't Save"): Promise<void> {
  await launched.app.evaluate(({ dialog }, response) => {
    dialog.showMessageBox = async () => ({ response, checkboxChecked: false })
  }, ['Save', "Don't Save"].indexOf(answer))
  await launched.page.locator('.tab-close').last().click()
}

/** Answers the Save As dialog; the returned check waits for the work in that file. */
async function answerSaveAs(launched: LaunchedApp): Promise<() => Promise<void>> {
  const target = join(await mkdtemp(join(tmpdir(), 'genoffice-new-workbook-e2e-')), 'named.xlsx')
  await launched.app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = async () => ({ canceled: false, filePath })
  }, target)
  return () =>
    expect(async () => {
      const zip = await JSZip.loadAsync(await readFile(target))
      const parts = ['xl/sharedStrings.xml', 'xl/worksheets/sheet1.xml']
      const xml = await Promise.all(parts.map((part) => zip.file(part)?.async('string') ?? ''))
      expect(xml.join('')).toContain(WORK)
    }).toPass({ timeout: 30_000 })
}

/**
 * A new workbook has no file yet, so after a crash the recovery copy is all that is left.
 * Quitting asks nothing in Sheets, because the next launch offers the work again.
 */
for (const end of ['a crash', 'quitting'] as const)
  test(`sheets: a new workbook that was never saved comes back after ${end}`, async () => {
    // the copy is written every 30 seconds
    test.setTimeout(150_000)
    const first = await launchShell({ onboardingSeen: true, videoDir: 'sheets-recover-new', env })
    const child = first.app.process()
    const exited = new Promise((resolve) => child.once('exit', resolve))
    try {
      await newWorkbook(first)
      await expectRecoveryCopies(first, 1, 45_000)
      if (end === 'quitting') {
        await first.app.evaluate(({ app }) => app.quit())
        await exited
      }
    } finally {
      child.kill('SIGKILL')
      await exited
    }

    const { userDataDir } = first
    const next = await launchShell({ videoDir: 'sheets-recover-new-next', userDataDir, env })
    try {
      const sheets = await waitForPageWithUrl(next.app, '://sheets/')
      const restore = sheets.locator('.recovery-dialog .primary-action')
      await restore.waitFor({ timeout: 30_000 })
      const shell = await waitForPageWithUrl(next.app, 'shell/out')
      await expect(shell.locator('.tab-close')).toHaveCount(1)
      await sheets.screenshot({ path: screenshotPath('sheets-recover-new-workbook') })
      await restore.click()
      await expect.poll(() => cellA1(sheets), { timeout: 30_000 }).toBe(WORK)

      const saved = await answerSaveAs(next)
      await next.app.evaluate(({ webContents }) => {
        const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
        wc?.send('menu:action', 'save')
      })
      await saved()
    } finally {
      await closeAndSaveVideo(next, 'sheets-recover-new-next')
    }
  })

test('sheets: Save on closing a new workbook after an AutoSave gives it a file', async () => {
  test.setTimeout(120_000)
  const launched = await launchShell({ onboardingSeen: true, videoDir: 'sheets-close-new', env })
  try {
    await autosavedWorkbook(launched)
    const canceled = await launched.app.evaluateHandle(({ dialog }) => {
      const calls = { count: 0 }
      dialog.showSaveDialog = async () => {
        calls.count += 1
        return { canceled: true, filePath: '' }
      }
      return calls
    })
    await closeTab(launched, 'Save')
    await expect.poll(() => canceled.evaluate((calls) => calls.count)).toBe(1)
    await launched.page.waitForTimeout(1_000)
    await expect(launched.page.locator('.tab-close')).toHaveCount(1)

    const saved = await answerSaveAs(launched)
    await closeTab(launched, 'Save')
    await saved()
    await expect(launched.page.locator('.tab-close')).toHaveCount(0, { timeout: 15_000 })
  } finally {
    await closeAndSaveVideo(launched, 'sheets-close-new')
  }
})

test("sheets: Don't Save on closing a new workbook also drops its recovery copy", async () => {
  test.setTimeout(120_000)
  const launched = await launchShell({ onboardingSeen: true, videoDir: 'sheets-drop-new', env })
  try {
    await autosavedWorkbook(launched)
    await closeTab(launched, "Don't Save")
    await expect(launched.page.locator('.tab-close')).toHaveCount(0, { timeout: 15_000 })
    await expectRecoveryCopies(launched, 0, 10_000)
  } finally {
    await closeAndSaveVideo(launched, 'sheets-drop-new')
  }
})
