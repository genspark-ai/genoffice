import { test, expect } from '@playwright/test'
import { mkdir, writeFile } from 'node:fs/promises'
import { PDFDocument, StandardFonts } from 'pdf-lib'
import { launchShell, waitForPageWithUrl } from './helpers'

async function twoBoxPdf(): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  const page = doc.addPage([612, 300])
  const font = await doc.embedFont(StandardFonts.Helvetica)
  const bold = await doc.embedFont(StandardFonts.HelveticaBold)
  page.drawText('Invoice 2041', { x: 72, y: 240, size: 22, font })
  page.drawText('Bill to', { x: 72, y: 140, size: 10, font: bold })
  page.drawText('Jane Example', { x: 72, y: 126, size: 10, font })
  return doc.save()
}

/**
 * Night mode inverts the page bitmap. A text edit that is being typed or waits
 * to be saved is drawn in DOM over that bitmap, so it has to invert with it:
 * otherwise its dark ink lands on the dark page and the text disappears.
 */
test('a text edit stays readable in night mode', async () => {
  const dir = test.info().outputPath('files')
  await mkdir(dir, { recursive: true })
  const pdfPath = `${dir}/two-boxes.pdf`
  await writeFile(pdfPath, await twoBoxPdf())
  const userDataDir = test.info().outputPath('userdata')
  await mkdir(userDataDir, { recursive: true })

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'pdf-night-text-edit',
    openFile: pdfPath,
    userDataDir,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://pdf/')
    await expect(page.locator('.textLayer span').first()).toBeVisible({ timeout: 30_000 })

    const tabs = page.locator('.ribbon-tab')
    const night = page.locator('button.rb-big[aria-pressed]', { hasText: /night/i })
    for (let i = 0; i < (await tabs.count()) && !(await night.count()); i++) {
      await tabs.nth(i).click()
    }
    if ((await night.getAttribute('aria-pressed')) !== 'true') await night.click()
    await expect(page.locator('.pdf-scroll.pdf-night')).toBeVisible()

    await page.locator('.ribbon-tab', { hasText: /^Edit$/ }).click()
    await page.locator('button.rb-big:not(.rb-group-fold)', { hasText: 'Edit text' }).click()
    const title = (await page
      .locator('.textLayer span', { hasText: 'Invoice 2041' })
      .boundingBox())!
    const inverted = (selector: string) =>
      page
        .locator(selector)
        .first()
        .evaluate((el) => getComputedStyle(el).filter.includes('invert'))

    await page.locator('.textLayer span', { hasText: 'Jane Example' }).click()
    const editor = page.locator('textarea.pdf-textedit-input')
    await expect(editor).toBeVisible()
    await editor.evaluate((el: HTMLTextAreaElement) =>
      el.setSelectionRange(el.value.length, el.value.length),
    )
    await page.keyboard.type(' Jr.')
    expect(await inverted('textarea.pdf-textedit-input')).toBe(true)
    expect(await inverted('.pdf-textedit-ghost')).toBe(true)

    // A click on empty paper commits the draft into a pending edit
    await page.mouse.click(title.x + title.width + 200, title.y + 4)
    const pending = page.locator('.pdf-page .pdf-textedit-preview').first()
    await expect(pending).toBeVisible()
    await expect(pending).toContainText('Jr.')
    expect(await inverted('.pdf-textedit-preview')).toBe(true)
    // The canvas it sits on is inverted the same way
    expect(await inverted('.pdf-page-content canvas')).toBe(true)

    // Closing with an unsaved edit asks whether to save, and nothing answers that here
    await page.keyboard.press('ControlOrMeta+s')
    await expect(page.locator('.tb-save-ok')).toBeVisible({ timeout: 20_000 })
  } finally {
    await launched.app.close()
  }
})
