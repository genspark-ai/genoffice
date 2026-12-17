/**
 * Opening a PDF in Docs: the hosted document is a .pdf, and Word shows it in
 * the PDF editor (framed from the build's pdf/), still a PDF. Edit in Word
 * converts it to .docx in Word's PDF worker (PDFium wasm from the build's own
 * assets) and shows the text as an editable, unsaved document.
 */
import { test, expect } from '@playwright/test'
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo } from './helpers'

/** a one-page PDF with a line of Helvetica text per entry, xref offsets exact */
function textPdf(lines: string[]): Buffer {
  const content = lines
    .map((line, i) => `BT /F1 18 Tf 72 ${720 - i * 30} Td (${line}) Tj ET`)
    .join('\n')
  const objects = [
    '<< /Type /Catalog /Pages 2 0 R >>',
    '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>',
    `<< /Length ${Buffer.byteLength(content)} >>\nstream\n${content}\nendstream`,
    '<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>',
  ]
  let out = '%PDF-1.4\n'
  const offsets: number[] = []
  objects.forEach((body, i) => {
    offsets.push(Buffer.byteLength(out))
    out += `${i + 1} 0 obj\n${body}\nendobj\n`
  })
  const xref = Buffer.byteLength(out)
  out += `xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`
  out += offsets.map((o) => `${String(o).padStart(10, '0')} 00000 n \n`).join('')
  out += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`
  return Buffer.from(out, 'latin1')
}

test('a hosted PDF opens in the PDF editor, and Edit in Word makes it editable text', async () => {
  test.setTimeout(180_000)
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-pdf-e2e-'))
  const pdf = join(dir, 'quarterly.pdf')
  writeFileSync(pdf, textPdf(['Quarterly results from a PDF', 'Second line of the report']))

  const launched = await launchShell({ openFile: pdf })
  try {
    const { page } = launched
    // the PDF editor, framed over Word, renders the page with its text layer
    const frame = page.frameLocator('iframe.pdf-view-frame')
    await expect(frame.locator('.textLayer').first()).toContainText(
      'Quarterly results from a PDF',
      { timeout: 120_000 },
    )
    await expect(page).toHaveTitle('quarterly.pdf')

    await frame.getByRole('button', { name: 'Edit in Word' }).click()
    await expect(page.locator('iframe.pdf-view-frame')).toHaveCount(0)
    const editor = page.locator('.ProseMirror').first()
    await expect(editor).toContainText('Quarterly results from a PDF', { timeout: 120_000 })
    await expect(editor).toContainText('Second line of the report')
    // the text is the document's own, not a picture of the page: it can be edited
    await editor.click()
    await page.keyboard.press('Control+End')
    await page.keyboard.type(' edited')
    await expect(editor).toContainText('edited')
  } finally {
    await closeAndSaveVideo(launched, 'docs-open-pdf')
  }
})

test('a file that is not really a PDF ends on the could-not-open message', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-pdf-e2e-'))
  const pdf = join(dir, 'broken.pdf')
  writeFileSync(pdf, Buffer.from('%PDF-1.4\nthis is not a pdf body\n'))

  const launched = await launchShell({ openFile: pdf })
  try {
    const frame = launched.page.frameLocator('iframe.pdf-view-frame')
    await expect(frame.locator('.pdf-placeholder')).toContainText('Failed to open', {
      timeout: 120_000,
    })
  } finally {
    await closeAndSaveVideo(launched, 'docs-open-pdf-broken')
  }
})

test('a PDF edited in Word saves as a PDF, back where it came from', async () => {
  test.setTimeout(180_000)
  const dir = mkdtempSync(join(tmpdir(), 'genoffice-pdf-e2e-'))
  const pdf = join(dir, 'notes.pdf')
  writeFileSync(pdf, textPdf(['Highlight this sentence please']))

  const launched = await launchShell({ openFile: pdf })
  try {
    const { page } = launched
    const frame = page.frameLocator('iframe.pdf-view-frame')
    const line = frame.locator('.textLayer span', { hasText: 'Highlight this sentence' }).first()
    await expect(line).toBeVisible({ timeout: 120_000 })
    // select the line's text, then Home ▸ Highlight
    const box = (await line.boundingBox())!
    await page.mouse.move(box.x + 2, box.y + box.height / 2)
    await page.mouse.down()
    await page.mouse.move(box.x + box.width - 2, box.y + box.height / 2, { steps: 8 })
    await page.mouse.up()
    await frame.locator('button.rb-highlight-main').click()
    await frame.getByRole('button', { name: 'Save', exact: true }).click()

    // the host wrote the saved PDF over the file: still a PDF, now with the highlight
    await expect
      .poll(() => readFileSync(pdf).toString('latin1'), { timeout: 60_000 })
      .toContain('/Highlight')
    expect(readFileSync(pdf).subarray(0, 5).toString('latin1')).toBe('%PDF-')
  } finally {
    await closeAndSaveVideo(launched, 'docs-open-pdf-save')
  }
})
