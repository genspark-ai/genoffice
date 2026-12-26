import { test, expect } from '@playwright/test'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { decryptOoxml, encryptOoxml } from '../packages/electron-utils/src/ooxml-encryption'
import { closeAndSaveVideo, launchShell, screenshotPath, waitForPageWithUrl } from './helpers'

const FIXTURE = resolve(__dirname, '../apps/sheets/fixtures/generated/compatibility-basic.xlsx')

test('sheets: the Review tab changes the password of a protected workbook', async () => {
  const scratch = await mkdtemp(join(tmpdir(), 'genoffice-change-password-e2e-'))
  const workbook = join(scratch, 'secret.xlsx')
  await writeFile(workbook, encryptOoxml(await readFile(FIXTURE), 'old'))
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'sheets-change-password',
    openFile: workbook,
  })
  try {
    const sheets = await waitForPageWithUrl(launched.app, '://sheets/')
    const passwords = sheets.getByRole('dialog').locator('input[type="password"]')
    // typed by hand, which takes longer than the grid needs to start
    await expect(passwords).toBeFocused()
    await sheets.keyboard.type('old', { delay: 300 })
    await sheets.keyboard.press('Enter')
    await sheets.getByRole('button', { name: 'Review', exact: true }).click()
    const change = sheets.getByRole('button', { name: 'Change Password', exact: true })
    await change.waitFor({ timeout: 30_000 })
    await sheets.screenshot({ path: screenshotPath('sheets-change-password') })
    await change.click()
    await passwords.nth(0).fill('new')
    await passwords.nth(1).fill('new')
    await passwords.nth(1).press('Enter')
    await expect(sheets.getByRole('dialog')).toHaveCount(0, { timeout: 15_000 })

    const saved = await readFile(workbook)
    await expect(decryptOoxml(saved, 'old')).rejects.toThrow('incorrect')
    await decryptOoxml(saved, 'new')
  } finally {
    await closeAndSaveVideo(launched, 'sheets-change-password')
  }
})
