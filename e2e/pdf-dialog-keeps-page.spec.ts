/** The keys pressed in a dialog are the dialog's: the document behind stays as and where it is. */
import { test, expect } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl } from './helpers'

async function openSixPages(videoDir: string) {
  const doc = await PDFDocument.create()
  for (let i = 0; i < 6; i++) doc.addPage([612, 792])
  const file = join(await mkdtemp(join(tmpdir(), 'genoffice-pdf-dialog-')), 'pages.pdf')
  await writeFile(file, await doc.save())
  return launchShell({ onboardingSeen: true, videoDir, openFile: file })
}

test('End, Page Down and the arrows on a list in Print do not move the pages behind it', async () => {
  const launched = await openSixPages('pdf-dialog-keeps-page')
  try {
    const page = await waitForPageWithUrl(launched.app, '://pdf/')
    await expect(page.locator('canvas').first()).toBeVisible({ timeout: 30_000 })
    const top = () => page.locator('.pdf-scroll').evaluate((el) => Math.round(el.scrollTop))
    // the keys do move the pages when no dialog is open
    await page.keyboard.press('PageDown')
    await expect.poll(top).toBeGreaterThan(0)
    const before = await top()

    await page.keyboard.press('ControlOrMeta+p')
    const dialog = page.getByRole('dialog', { name: 'Print', exact: true })
    await expect(dialog).toBeVisible()
    await dialog.locator('.gs-dd-btn').first().focus()
    for (const key of ['End', 'PageDown', 'ArrowRight', 'ArrowDown']) {
      await page.keyboard.press(key)
      await page.waitForTimeout(150)
      expect(await top(), key).toBe(before)
    }
  } finally {
    await closeAndSaveVideo(launched, 'pdf-dialog-keeps-page')
  }
})

test('Undo with the focus on a button of a dialog keeps the edit behind it', async () => {
  const launched = await openSixPages('pdf-dialog-keeps-edit')
  try {
    const page = await waitForPageWithUrl(launched.app, '://pdf/')
    const pages = page.locator('.pdf-thumb')
    await expect(pages).toHaveCount(6)
    await page.getByText('Pages', { exact: true }).first().click()
    await page.locator('.rb-big:not(.rb-group-fold)', { hasText: 'Insert blank page' }).click()
    await expect(pages).toHaveCount(7)

    await page.keyboard.press('ControlOrMeta+p')
    const dialog = page.getByRole('dialog', { name: 'Print', exact: true })
    await dialog.getByRole('button', { name: 'Cancel', exact: true }).focus()
    await page.keyboard.press('ControlOrMeta+z')
    await page.waitForTimeout(300)
    await expect(pages).toHaveCount(7)

    // the same key does undo it once the dialog is closed
    await page.keyboard.press('Escape')
    await expect(dialog).toBeHidden()
    await page.keyboard.press('ControlOrMeta+z')
    await expect(pages).toHaveCount(6)
  } finally {
    await closeAndSaveVideo(launched, 'pdf-dialog-keeps-edit')
  }
})
