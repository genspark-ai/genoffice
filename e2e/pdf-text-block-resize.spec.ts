import { test, expect } from '@playwright/test'
import type { Page } from '@playwright/test'
import { mkdir, readFile, writeFile } from 'node:fs/promises'
import { PDFDocument, StandardFonts } from 'pdf-lib'
import { launchShell, waitForPageWithUrl } from './helpers'

const LINES = [
  'Paper boxes hold their words in neat rows that wrap at',
  'the measure the writer chose, so a narrower frame must',
  'break the same words over more lines below the first.',
]

/** One paragraph of three full lines (each next first word would not fit above) */
async function paragraphPdf(): Promise<Uint8Array> {
  const doc = await PDFDocument.create()
  const page = doc.addPage([612, 792])
  const font = await doc.embedFont(StandardFonts.Helvetica)
  LINES.forEach((l, i) => page.drawText(l, { x: 72, y: 700 - i * 15, size: 12, font }))
  return doc.save()
}

/** The page's words and its distinct baselines */
async function pageLines(bytes: Uint8Array): Promise<{ words: string[]; baselines: number }> {
  const { getDocument } = await import('pdfjs-dist/legacy/build/pdf.mjs')
  const task = getDocument({ data: new Uint8Array(bytes), disableFontFace: true })
  const doc = await task.promise
  try {
    const content = await (await doc.getPage(1)).getTextContent()
    const ys = new Set<number>()
    const parts: string[] = []
    for (const i of content.items) {
      if (!('str' in i) || !i.str.trim()) continue
      parts.push(i.str)
      ys.add(Math.round(i.transform[5]))
    }
    return { words: parts.join(' ').split(/\s+/).filter(Boolean), baselines: ys.size }
  } finally {
    await task.destroy()
  }
}

const cursorOf = (page: Page, selector: string) =>
  page
    .locator(selector)
    .first()
    .evaluate((el) => getComputedStyle(el).cursor)

/** Drag the picked box's right-middle handle left by `dx` px; returns the live
    preview's line count just before release */
async function dragRightHandle(page: Page, dx: number): Promise<number> {
  const h = (await page.locator('.pdf-textblock-handle[data-handle="e"]').boundingBox())!
  const x = h.x + h.width / 2
  const y = h.y + h.height / 2
  await page.mouse.move(x, y)
  await page.mouse.down()
  for (let s = 1; s <= 8; s++) await page.mouse.move(x - (dx * s) / 8, y + s)
  const preview = page.locator('.pdf-textblock-resize-preview')
  await expect(preview).toBeVisible()
  const lines = ((await preview.textContent()) ?? '').split('\n').length
  await page.mouse.up()
  return lines
}

/**
 * A picked paragraph box is an object with a selection frame and six width
 * handles: dragging the right handle in re-wraps the paragraph live into more
 * lines, the release commits it as one undoable pending edit, and the save
 * writes the same words over more lines.
 */
test('a picked box resizes by its handles: live re-wrap, undo, saved over more lines', async () => {
  const dir = test.info().outputPath('files')
  await mkdir(dir, { recursive: true })
  const pdfPath = `${dir}/paragraph.pdf`
  await writeFile(pdfPath, await paragraphPdf())
  const original = await pageLines(await readFile(pdfPath))
  expect(original.baselines).toBe(3)
  const userDataDir = test.info().outputPath('userdata')
  await mkdir(userDataDir, { recursive: true })

  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'pdf-text-block-resize',
    openFile: pdfPath,
    userDataDir,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://pdf/')
    await expect(page.locator('.textLayer span').first()).toBeVisible({ timeout: 30_000 })
    await page.locator('.ribbon-tab', { hasText: /^Edit$/ }).click()
    await page.locator('button.rb-big:not(.rb-group-fold)', { hasText: 'Edit text' }).click()

    const first = page.locator('.textLayer span', { hasText: 'Paper boxes hold' })
    const picked = page.locator('.pdf-textblock-box.is-picked')
    const pending = page.locator(
      '.pdf-page .pdf-textedit-preview:not(.pdf-textblock-resize-preview)',
    )

    // Pick by the border: a framed box with six handles, each with its own cursor
    await first.hover()
    await page.locator('.pdf-textblock-frame .pdf-textblock-grip.grip-l').click()
    await expect(picked).toHaveCount(1)
    await expect(page.locator('textarea.pdf-textedit-input')).toHaveCount(0)
    await expect(page.locator('.pdf-textblock-handle')).toHaveCount(6)
    for (const h of ['nw', 'w', 'sw', 'ne', 'e', 'se']) {
      await expect(page.locator(`.pdf-textblock-handle[data-handle="${h}"]`)).toBeVisible()
    }
    expect(await cursorOf(page, '.pdf-textblock-handle[data-handle="w"]')).toBe('ew-resize')
    expect(await cursorOf(page, '.pdf-textblock-handle[data-handle="e"]')).toBe('ew-resize')
    expect(await cursorOf(page, '.pdf-textblock-handle[data-handle="nw"]')).toBe('nwse-resize')
    expect(await cursorOf(page, '.pdf-textblock-handle[data-handle="se"]')).toBe('nwse-resize')
    expect(await cursorOf(page, '.pdf-textblock-handle[data-handle="ne"]')).toBe('nesw-resize')
    expect(await cursorOf(page, '.pdf-textblock-handle[data-handle="sw"]')).toBe('nesw-resize')
    expect(await cursorOf(page, '.pdf-textblock-grip.grip-t')).toBe('move')
    expect(await cursorOf(page, '.pdf-textblock-grip.grip-l')).toBe('move')
    const frameStyle = await picked.evaluate((el) => {
      const cs = getComputedStyle(el)
      return { style: cs.outlineStyle, width: cs.outlineWidth }
    })
    expect(frameStyle).toEqual({ style: 'solid', width: '1px' })

    const before = (await picked.boundingBox())!

    // First pass: the drag previews more lines; undo restores the width
    expect(await dragRightHandle(page, before.width * 0.4)).toBeGreaterThan(3)
    await expect(pending).toHaveCount(1)
    expect(((await pending.textContent()) ?? '').split('\n').length).toBeGreaterThan(3)
    await expect
      .poll(async () => (await picked.boundingBox())!.width)
      .toBeLessThan(before.width * 0.75)
    await page.keyboard.press('ControlOrMeta+z')
    await expect(pending).toHaveCount(0)
    await expect.poll(async () => (await picked.boundingBox())!.width).toBeCloseTo(before.width, 0)

    // Second pass: resize again, a second drag adjusts the same pending edit
    expect(await dragRightHandle(page, before.width * 0.3)).toBeGreaterThan(3)
    expect(await dragRightHandle(page, before.width * 0.1)).toBeGreaterThan(3)
    await expect(pending).toHaveCount(1)
    await page.keyboard.press('ControlOrMeta+s')
    await expect
      .poll(async () => (await pageLines(await readFile(pdfPath))).baselines, { timeout: 20_000 })
      .toBeGreaterThan(3)
    const saved = await pageLines(await readFile(pdfPath))
    expect(saved.words).toEqual(original.words)
    // The file is written before the app marks the document clean: closing in
    // between asks whether to save, and nothing answers that prompt here
    await expect(page.locator('.tb-save-pending')).toHaveCount(0)
    await expect(page.locator('.tb-save-ok')).toBeVisible()
  } finally {
    await launched.app.close()
  }
})
