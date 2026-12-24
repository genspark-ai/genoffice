import { test, expect } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { PDFDocument, StandardFonts } from 'pdf-lib'
import { launchShell, waitForPageWithUrl } from './helpers'

/** A two-line paragraph and, one blank line below it, a block of its own */
async function crowdedPdf(): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  const page = doc.addPage([612, 792])
  const font = await doc.embedFont(StandardFonts.Helvetica)
  page.drawText('Paper boxes hold their words in neat rows that wrap at', {
    x: 72,
    y: 700,
    size: 12,
    font,
  })
  page.drawText('the measure the writer chose for the page they made.', {
    x: 72,
    y: 685,
    size: 12,
    font,
  })
  // its own box: a left edge of its own, under the paragraph's lines
  page.drawText('Below stays here', { x: 90, y: 655, size: 12, font })
  return doc.save()
}

async function pageText(bytes: Uint8Array): Promise<string> {
  const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs')
  const task = getDocument({ data: new Uint8Array(bytes), disableFontFace: true })
  const doc = await task.promise
  try {
    const content = await (await doc.getPage(1)).getTextContent()
    return content.items.map((i) => ('str' in i ? i.str : '')).join(' ')
  } finally {
    await task.destroy()
  }
}

/**
 * Text that outgrows its box is kept: the box grows down over the block below,
 * a notice says so, and the save writes both the new text and the block below.
 */
test('a box that outgrows the space above the next block is kept, with a notice', async () => {
  const dir = test.info().outputPath('files')
  await mkdir(dir, { recursive: true })
  const pdfPath = `${dir}/crowded.pdf`
  await writeFile(pdfPath, await crowdedPdf())
  const userDataDir = test.info().outputPath('userdata')
  await mkdir(userDataDir, { recursive: true })

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'pdf-text-block-overlap',
    openFile: pdfPath,
    userDataDir,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://pdf/')
    await expect(page.locator('.textLayer span').first()).toBeVisible({ timeout: 30_000 })
    await page.locator('.ribbon-tab', { hasText: /^Edit$/ }).click()
    await page.locator('button.rb-big:not(.rb-group-fold)', { hasText: 'Edit text' }).click()

    await page.locator('.textLayer span', { hasText: 'Paper boxes hold' }).click()
    const editor = page.locator('textarea.pdf-textedit-input')
    await expect(editor).toBeVisible()
    await editor.evaluate((el: HTMLTextAreaElement) => {
      el.focus()
      el.setSelectionRange(el.value.length, el.value.length)
    })
    const added =
      ' Then the writer kept going with many more words than the box could ever hold in two rows'
    await page.keyboard.type(added)
    // Commit by clicking away from the text
    await page.locator('.pdf-scroll').click({ position: { x: 5, y: 5 }, force: true })

    await expect(editor).toHaveCount(0)
    await expect(page.locator('.pdf-toast-notice')).toContainText('runs over the content below')

    await page.keyboard.press('ControlOrMeta+s')
    await expect
      .poll(async () => pageText(await readFile(pdfPath)), { timeout: 20_000 })
      .toContain('two rows')
    const text = await pageText(await readFile(pdfPath))
    expect(text).toContain('Below stays here')
    await expect(page.locator('.tb-save-pending')).toHaveCount(0)
    await expect(page.locator('.tb-save-ok')).toBeVisible()
  } finally {
    await launched.app.close()
  }
})
