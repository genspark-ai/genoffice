import { expect, test, type Locator, type Page } from '@playwright/test'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { encryptOoxml } from '../packages/electron-utils/src/ooxml-encryption'
import { closeAndSaveVideo, launchShell, screenshotPath, waitForPageWithUrl } from './helpers'

const SHEETS = resolve(__dirname, '../apps/sheets')
const XLSX = join(SHEETS, 'fixtures/generated/compatibility-basic.xlsx')
// LibreOffice Calc saved this file with the password "sesame".
const XLS = join(SHEETS, 'tests/fixtures/password-to-open.xls')

const GENERAL = 'Unable to open the workbook.'
const WRONG = 'Incorrect password, try again.'

/** Opens the bytes as a file and hands over the password dialog. */
async function withDialog(
  name: string,
  bytes: Buffer,
  run: (dialog: Locator, open: (password: string) => Promise<void>, page: Page) => Promise<void>,
): Promise<void> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-encrypted-open-'))
  const openFile = join(dir, name)
  await writeFile(openFile, bytes)
  const video = `sheets-encrypted-open-${name}`
  const launched = await launchShell({ onboardingSeen: true, videoDir: video, openFile })
  try {
    const page = await waitForPageWithUrl(launched.app, '://sheets/')
    const dialog = page.getByRole('dialog')
    const password = dialog.locator('input[type="password"]')
    await run(
      dialog,
      async (text) => {
        await password.fill(text)
        await password.press('Enter')
      },
      page,
    )
  } finally {
    await closeAndSaveVideo(launched, video)
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
}

test.describe('sheets: a workbook with a password to open', () => {
  test.setTimeout(120_000)

  test('a wrong password is told under the field, the right one opens it', async () => {
    const bytes = encryptOoxml(await readFile(XLSX), 'secret')
    await withDialog('secret.xlsx', bytes, async (dialog, open, page) => {
      await open('wrong')
      await expect(dialog.getByRole('alert')).toHaveText(WRONG)
      await expect(dialog.locator('input[type="password"]')).toHaveAttribute('aria-invalid', 'true')
      await open('secret')
      await expect(dialog).toHaveCount(0, { timeout: 30_000 })
      await expect(page.locator('#univer-container canvas').first()).toBeVisible()
    })
  })

  test('damaged encryption is told as such', async () => {
    const bytes = encryptOoxml(await readFile(XLSX), 'secret')
    // the stream that says how the package is encrypted, no longer readable
    const info = bytes.indexOf('<encryption')
    expect(info).toBeGreaterThan(0)
    bytes.fill(0x20, info, info + 400)
    await withDialog('damaged.xlsx', bytes, async (dialog, open) => {
      await open('secret')
      await expect(dialog.getByRole('alert')).toHaveText('This workbook is damaged.')
    })
  })

  test('a workbook that lost its second half tells the reason after the right password', async () => {
    const whole = await readFile(XLSX)
    const bytes = encryptOoxml(whole.subarray(0, whole.length >> 1), 'secret')
    await withDialog('half.xlsx', bytes, async (dialog, open, page) => {
      await open('wrong')
      await expect(dialog.getByRole('alert')).toHaveText(WRONG)
      await open('secret')
      const alert = dialog.getByRole('alert')
      await expect(alert).not.toHaveText(WRONG, { timeout: 30_000 })
      await page.screenshot({ path: screenshotPath('sheets-encrypted-open-reason') })
      await expect(alert).not.toHaveText(GENERAL)
      await expect(alert).not.toContainText('remote method')
      await expect(alert).toContainText(/zip|package|workbook/i)
    })
  })

  test('a damaged .xls tells the reason after the right password', async () => {
    const bytes = await readFile(XLS)
    // the records of the workbook after the check of the password, to the end of its stream
    bytes.fill(0xff, 2248, 4043)
    await withDialog('damaged.xls', bytes, async (dialog, open, page) => {
      await open('wrong')
      await expect(dialog.getByRole('alert')).toHaveText(WRONG)
      await open('sesame')
      const alert = dialog.getByRole('alert')
      await expect(alert).not.toHaveText(WRONG, { timeout: 30_000 })
      await page.screenshot({ path: screenshotPath('sheets-encrypted-open-xls-reason') })
      await expect(alert).toContainText('Unable to read the workbook')
    })
  })
})
