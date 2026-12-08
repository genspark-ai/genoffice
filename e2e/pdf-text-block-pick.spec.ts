import { test, expect } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { PDFDocument, StandardFonts } from 'pdf-lib'
import { launchShell, waitForPageWithUrl } from './helpers'

/** A two-line paragraph and, well below it, a one-line block of its own */
async function twoBlocksPdf(): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  const page = doc.addPage([612, 792])
  const font = await doc.embedFont(StandardFonts.Helvetica)
  page.drawText('First line of the box', { x: 72, y: 700, size: 14, font })
  page.drawText('second line of the box', { x: 72, y: 683, size: 14, font })
  page.drawText('Other block stays', { x: 72, y: 500, size: 14, font })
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
 * A paragraph box in edit-text mode is an object first: the first click picks
 * it (framed, no editor), the arrow keys nudge it, Delete removes the whole
 * paragraph, and a click on the picked box edits its text.
 */
test('the first click picks a paragraph box; arrows move it, Delete removes it, a second click edits', async () => {
  const dir = test.info().outputPath('files')
  await mkdir(dir, { recursive: true })
  const pdfPath = `${dir}/blocks.pdf`
  await writeFile(pdfPath, await twoBlocksPdf())
  const userDataDir = test.info().outputPath('userdata')
  await mkdir(userDataDir, { recursive: true })

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'pdf-text-block-pick',
    openFile: pdfPath,
    userDataDir,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://pdf/')
    await expect(page.locator('.textLayer span').first()).toBeVisible({ timeout: 30_000 })
    await page.locator('.ribbon-tab', { hasText: /^Edit$/ }).click()
    await page.locator('button.rb-big', { hasText: 'Edit text' }).click()

    const first = page.locator('.textLayer span', { hasText: 'First line of the box' })
    const editor = page.locator('textarea.pdf-textedit-input')
    const picked = page.locator('.pdf-textblock-box.is-picked')

    // First click: the box is picked, nothing opens for typing
    await first.click()
    await expect(picked).toHaveCount(1)
    await expect(editor).toHaveCount(0)

    // Arrows nudge the picked box to the right
    const before = (await picked.boundingBox())!
    for (let i = 0; i < 3; i++) await page.keyboard.press('ArrowRight')
    await expect.poll(async () => (await picked.boundingBox())!.x).toBeGreaterThan(before.x + 2)
    await page.keyboard.press('ControlOrMeta+z')
    await page.keyboard.press('ControlOrMeta+z')
    await page.keyboard.press('ControlOrMeta+z')
    await expect.poll(async () => (await picked.boundingBox())!.x).toBeCloseTo(before.x, 0)

    // A click on the picked box edits its text
    await first.click()
    await expect(editor).toBeVisible()
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)

    // Pick again, Delete: the whole paragraph goes, the other block stays
    await first.click()
    await expect(picked).toHaveCount(1)
    await page.keyboard.press('Delete')
    await expect(picked).toHaveCount(0)
    await page.keyboard.press('ControlOrMeta+s')
    await expect
      .poll(async () => pageText(await readFile(pdfPath)), { timeout: 20_000 })
      .not.toContain('First line')
    const text = await pageText(await readFile(pdfPath))
    expect(text).not.toContain('second line')
    expect(text).toContain('Other block stays')
    // The file is written before the app marks the document clean: closing in
    // between asks whether to save, and nothing answers that prompt here
    await expect(page.locator('.tb-save-pending')).toHaveCount(0)
    await expect(page.locator('.tb-save-ok')).toBeVisible()
  } finally {
    await launched.app.close()
  }
})
