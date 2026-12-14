import { test, expect } from '@playwright/test'
import { mkdtemp, stat, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import { launchShell, waitForPageWithUrl, closeAndSaveVideo } from './helpers'

const PIXEL =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='

test('Recognize text run by hand reports what it recognized and leaves the document unsaved until Save writes the layer', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-pdf-ocr-'))
  const pdfPath = join(dir, 'scan.pdf')
  const doc = await PDFDocument.create()
  const image = await doc.embedPng(Buffer.from(PIXEL, 'base64'))
  for (let i = 0; i < 2; i++)
    doc.addPage([400, 600]).drawImage(image, { x: 0, y: 0, width: 400, height: 600 })
  await writeFile(pdfPath, await doc.save({ useObjectStreams: false }))
  const sizeBefore = (await stat(pdfPath)).size

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'pdf-recognize-text-unsaved',
    openFile: pdfPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://pdf/')
    await expect(page.locator('.pdf-page-content canvas').first()).toBeVisible()
    await page.locator('.ribbon-tab', { hasText: /^View$/ }).click()
    const recognize = page.getByRole('button', { name: 'Recognize text', exact: true })
    // the pass that runs on open finds nothing on a blank picture, with or without an engine
    await expect(recognize).toBeEnabled()
    const save = page.getByRole('button', { name: 'Save', exact: true }).first()
    await expect(save).toBeDisabled()

    // the machine's engine is replaced so the run does not depend on the platform
    await launched.app.evaluate(({ ipcMain }) => {
      ipcMain.removeHandler('pdf:ocr-page')
      ipcMain.handle('pdf:ocr-page', () => [
        { text: 'harbor office invoice', confidence: 1, box: [0.1, 0.8, 0.7, 0.85] },
      ])
    })

    await recognize.click()
    await expect(page.locator('.pdf-toast-notice')).toContainText('Recognized 2 of 2 scanned pages')
    await expect(page.locator('.pdf-ocr-layer')).not.toHaveCount(0)
    await expect(page.locator('.tb-save-pending')).toHaveText('Unsaved')
    await expect(save).toBeEnabled()

    await save.click()
    await expect(page.locator('.tb-save-pending')).toHaveCount(0)
    await expect.poll(async () => (await stat(pdfPath)).size).toBeGreaterThan(sizeBefore)

    // read back from the saved file: both pages carry text now, so nothing is left to recognize
    await expect(recognize).toBeEnabled()
    await recognize.click()
    await expect(page.locator('.pdf-toast-notice')).toContainText(
      'No scanned pages left to recognize.',
    )
  } finally {
    await closeAndSaveVideo(launched)
  }
})
