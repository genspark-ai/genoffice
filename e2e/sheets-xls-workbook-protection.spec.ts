import { test, expect } from '@playwright/test'
import { execSync } from 'node:child_process'
import { copyFile, mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import type { ElectronApplication, Page } from '@playwright/test'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

// the preload exposes window.__genofficeDebug only under this env var
process.env.GENOFFICE_DEBUG_HOOKS = '1'

const FIXTURES = resolve(__dirname, '../apps/sheets/native/xlsx-engine/tests/fixtures')

interface Facade {
  univerAPI: {
    executeCommand(id: string): Promise<boolean>
    getActiveWorkbook(): {
      getSheets(): unknown[]
      getActiveSheet(): { getRange(row: number, column: number): { setValue(value: string): void } }
    } | null
  }
}

async function openWorkbook(app: ElectronApplication): Promise<Page> {
  const sheets = await waitForPageWithUrl(app, '://sheets/')
  await sheets.waitForFunction(
    () => {
      const debug = (window as unknown as Record<string, unknown>).__genofficeDebug as
        Facade | undefined
      return (
        document.body.textContent?.includes('Budget') === true &&
        debug?.univerAPI.getActiveWorkbook() != null
      )
    },
    null,
    { timeout: 30_000 },
  )
  await sheets.waitForTimeout(1_500)
  return sheets
}

async function editAndSaveAs(app: ElectronApplication, sheets: Page, target: string) {
  await app.evaluate(({ dialog }, filePath) => {
    dialog.showSaveDialog = async () => ({ canceled: false, filePath })
  }, target)
  await sheets.evaluate(() => {
    const debug = (window as unknown as Record<string, unknown>).__genofficeDebug as Facade
    debug.univerAPI.getActiveWorkbook()?.getActiveSheet().getRange(3, 0).setValue('edited')
  })
  await sheets.waitForTimeout(500)
  await app.evaluate(({ webContents }) => {
    const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
    wc?.send('menu:action', 'save')
  })
}

function workbookXml(path: string): string {
  return execSync(`unzip -p "${path}" xl/workbook.xml`).toString()
}

function sheetCount(sheets: Page): Promise<number> {
  return sheets.evaluate(() => {
    const debug = (window as unknown as Record<string, unknown>).__genofficeDebug as Facade
    return debug.univerAPI.getActiveWorkbook()?.getSheets().length ?? 0
  })
}

test.describe('sheets: an .xls keeps its workbook protection (genoffice#3327)', () => {
  test('a protected structure refuses sheet changes and survives Save As', async () => {
    test.setTimeout(180_000)
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-xls-wbprot-'))
    const source = join(scratch, 'budget.xls')
    await copyFile(join(FIXTURES, 'workbook-password.xls'), source)
    const saved = join(scratch, 'budget.xlsx')

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-xls-workbook-protection',
      openFile: source,
    })
    try {
      const sheets = await openWorkbook(launched.app)
      const status = sheets.locator('.status-msg')

      expect(await sheetCount(sheets)).toBe(2)
      await sheets.evaluate(() => {
        const debug = (window as unknown as Record<string, unknown>).__genofficeDebug as Facade
        return debug.univerAPI.executeCommand('sheet.command.insert-sheet')
      })
      await expect(status).toContainText('The workbook structure is protected')
      expect(await sheetCount(sheets)).toBe(2)

      await sheets.getByRole('button', { name: 'Review', exact: true }).click()
      await sheets.getByRole('button', { name: 'Protect Workbook' }).click()
      await expect(status).toContainText('The workbook structure is password-protected')

      await editAndSaveAs(launched.app, sheets, saved)
      await expect(() => {
        expect(workbookXml(saved)).toContain(
          '<workbookProtection workbookPassword="CBEB" lockStructure="1"/>',
        )
      }).toPass({ timeout: 15_000 })
    } finally {
      await closeAndSaveVideo(launched, 'sheets-xls-workbook-protection')
    }

    const reopened = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-xls-workbook-protection-reopened',
      openFile: saved,
    })
    try {
      const sheets = await openWorkbook(reopened.app)
      await sheets.evaluate(() => {
        const debug = (window as unknown as Record<string, unknown>).__genofficeDebug as Facade
        return debug.univerAPI.executeCommand('sheet.command.insert-sheet')
      })
      await expect(sheets.locator('.status-msg')).toContainText(
        'The workbook structure is protected',
      )
      expect(await sheetCount(sheets)).toBe(2)
    } finally {
      await closeAndSaveVideo(reopened, 'sheets-xls-workbook-protection-reopened')
    }
  })

  test('a read-only recommendation survives Save As', async () => {
    test.setTimeout(120_000)
    const scratch = await mkdtemp(join(tmpdir(), 'genoffice-xls-readonly-'))
    const source = join(scratch, 'budget.xls')
    await copyFile(join(FIXTURES, 'read-only-recommended.xls'), source)
    const saved = join(scratch, 'budget.xlsx')

    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'sheets-xls-read-only-recommended',
      openFile: source,
    })
    try {
      const sheets = await openWorkbook(launched.app)
      await editAndSaveAs(launched.app, sheets, saved)
      await expect(() => {
        expect(workbookXml(saved)).toContain(
          '<fileSharing readOnlyRecommended="1" userName="Calc"/>',
        )
        expect(execSync(`unzip -p "${saved}" xl/worksheets/sheet1.xml`).toString()).toContain(
          'edited',
        )
      }).toPass({ timeout: 15_000 })
    } finally {
      await closeAndSaveVideo(launched, 'sheets-xls-read-only-recommended')
    }
  })
})
