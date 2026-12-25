import { test, expect } from '@playwright/test'
import { copyFile, mkdtemp, readFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import type { Page } from '@playwright/test'
import JSZip from 'jszip'
import { decryptOoxml, isEncryptedOoxml } from '../packages/electron-utils/src/ooxml-encryption'
import { closeAndSaveVideo, launchShell, screenshotPath, waitForPageWithUrl } from './helpers'

// LibreOffice Calc saved this file with the password "sesame".
const FIXTURE = resolve(__dirname, '../apps/sheets/tests/fixtures/password-to-open.xls')

interface Facade {
  getActiveWorkbook(): {
    getActiveSheet(): {
      getRange(a1: string): { getValue(): unknown; setValue(value: string): unknown }
    } | null
  } | null
}

function cell(sheets: Page, a1: string, value?: string): Promise<unknown> {
  return sheets.evaluate(
    ([address, text]) => {
      const debug = (window as unknown as { __genofficeDebug?: { univerAPI: Facade } })
        .__genofficeDebug
      const range = debug?.univerAPI
        .getActiveWorkbook()
        ?.getActiveSheet()
        ?.getRange(address as string)
      if (text !== undefined) range?.setValue(text)
      return range?.getValue() ?? null
    },
    [a1, value],
  )
}

test('sheets: an .xls with a password to open asks for it and is saved encrypted', async () => {
  test.setTimeout(120_000)
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-xls-password-e2e-'))
  const source = join(scratch, 'prices.xls')
  const target = join(scratch, 'prices.xlsx')
  await copyFile(FIXTURE, source)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-xls-password',
    openFile: source,
    env: { GENOFFICE_DEBUG_HOOKS: '1' },
  })
  try {
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    const dialog = sheets.getByRole('dialog')
    const password = dialog.locator('input[type="password"]')
    await password.fill('wrong')
    await password.press('Enter')
    await expect(dialog.getByRole('alert')).toHaveText('The password you supplied is not correct.')
    await sheets.screenshot({ path: screenshotPath('sheets-xls-password-wrong') })
    await password.fill('sesame')
    await password.press('Enter')
    await expect.poll(() => cell(sheets, 'A2'), { timeout: 30_000 }).toBe('Bolt M8')

    await cell(sheets, 'A3', 'Nut M8')
    await launched.app.evaluate(({ dialog: native }, filePath) => {
      native.showSaveDialog = async () => ({ canceled: false, filePath })
    }, target)
    await launched.app.evaluate(({ webContents }) => {
      const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://sheets/'))
      wc?.send('menu:action', 'save')
    })
    await expect(async () => {
      const saved = await readFile(target)
      expect(isEncryptedOoxml(saved)).toBe(true)
      const zip = await JSZip.loadAsync(await decryptOoxml(saved, 'sesame'))
      const parts = ['xl/sharedStrings.xml', 'xl/worksheets/sheet1.xml']
      const xml = await Promise.all(parts.map((part) => zip.file(part)?.async('string') ?? ''))
      expect(xml.join('')).toContain('Bolt M8')
      expect(xml.join('')).toContain('Nut M8')
    }).toPass({ timeout: 30_000 })
    expect((await readFile(source)).equals(await readFile(FIXTURE))).toBe(true)
  } finally {
    await closeAndSaveVideo(launched, 'sheets-xls-password')
  }
})
