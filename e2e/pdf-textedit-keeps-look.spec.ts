import { test, expect } from '@playwright/test'
import { mkdir, writeFile } from 'node:fs/promises'
import { PDFDocument, StandardFonts } from 'pdf-lib'
import { launchShell, waitForPageWithUrl } from './helpers'

/** One box: a bold heading line over two regular lines, same size and leading */
async function headedBoxPdf(): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  const page = doc.addPage([612, 792])
  const bold = await doc.embedFont(StandardFonts.HelveticaBold)
  const regular = await doc.embedFont(StandardFonts.Helvetica)
  page.drawText('Bill to', { x: 72, y: 700, size: 10, font: bold })
  page.drawText('Jane Example', { x: 72, y: 686, size: 10, font: regular })
  page.drawText('1 Main Street, Springfield', { x: 72, y: 672, size: 10, font: regular })
  return doc.save()
}

/**
 * Editing a box whose heading is set in another weight than its body keeps each
 * line's own look in the editor: the mirror behind the caret draws the heading
 * bold and the address regular, also after typing.
 */
test('the box editor draws each line in its own weight', async () => {
  const dir = test.info().outputPath('files')
  await mkdir(dir, { recursive: true })
  const pdfPath = `${dir}/headed-box.pdf`
  await writeFile(pdfPath, await headedBoxPdf())
  const userDataDir = test.info().outputPath('userdata')
  await mkdir(userDataDir, { recursive: true })

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'pdf-textedit-keeps-look',
    openFile: pdfPath,
    userDataDir,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://pdf/')
    await expect(page.locator('.textLayer span').first()).toBeVisible({ timeout: 30_000 })
    await page.locator('.ribbon-tab', { hasText: /^Edit$/ }).click()
    await page.locator('button.rb-big', { hasText: 'Edit text' }).click()

    const body = page.locator('.textLayer span', { hasText: 'Jane Example' })
    const editor = page.locator('textarea.pdf-textedit-input')
    // First click picks the box, the second edits it
    await body.click()
    await expect(page.locator('.pdf-textblock-box.is-picked')).toHaveCount(1)
    await body.click()
    await expect(editor).toBeVisible()
    await expect(editor).toHaveValue(/^Bill to\n?\s*Jane Example/)

    /** Mirror segments with their computed weight */
    const weights = () =>
      page.locator('.pdf-textedit-ghost span').evaluateAll((spans) =>
        spans.map((s) => ({
          text: s.textContent ?? '',
          weight: Number(getComputedStyle(s).fontWeight),
        })),
      )
    const check = async () => {
      await expect.poll(async () => (await weights()).length).toBeGreaterThan(1)
      const segs = await weights()
      const heading = segs.filter((s) => s.text.includes('Bill to'))
      const rest = segs.filter((s) => /Jane|Main Street/.test(s.text))
      expect(heading.length).toBeGreaterThan(0)
      expect(rest.length).toBeGreaterThan(0)
      for (const s of heading) expect(s.weight).toBeGreaterThanOrEqual(600)
      for (const s of rest) expect(s.weight).toBeLessThan(600)
    }
    await check()
    // The textarea itself keeps the body face (the caret's metrics)
    expect(Number(await editor.evaluate((el) => getComputedStyle(el).fontWeight))).toBeLessThan(600)

    // Typed text at the end of the address stays regular
    await editor.evaluate((el: HTMLTextAreaElement) =>
      el.setSelectionRange(el.value.length, el.value.length),
    )
    await page.keyboard.type(' 42')
    await expect(editor).toHaveValue(/Springfield 42$/)
    await check()
    const last = (await weights()).at(-1)!
    expect(last.text.endsWith('42')).toBe(true)
    expect(last.weight).toBeLessThan(600)

    // Escape discards the draft
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
  } finally {
    await launched.app.close()
  }
})
