/**
 * Formatting marks show Word's ° over every non-breaking space
 * (genspark-ai/genoffice#2809), drawn over the character so nothing moves.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-nbsp-formatting-mark'
const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`

const layout = (page: Page) =>
  page.evaluate(() => ({
    marks: Array.from(document.querySelectorAll('.doc-page .doc-fmt-nbsp')).map((el) => ({
      text: el.textContent,
      mark: getComputedStyle(el, '::after').content,
    })),
    paras: Array.from(document.querySelectorAll('.doc-page p')).map((p) => {
      const r = p.getBoundingClientRect()
      return [Math.round(r.x), Math.round(r.y), Math.round(r.width), Math.round(r.height)]
    }),
  }))

test('formatting marks draw ° over non-breaking spaces without moving the text', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-nbsp-')))
  const docPath = join(dir, 'nbsp.docx')
  writeFileSync(
    docPath,
    await docxWith(
      para('Opening paragraph') +
        `<w:p>${run('Distance: 10\u00a0km, weight: 5\u00a0kg')}</w:p>` +
        para('Ordinary spaces only') +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>',
    ),
  )
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const canvas = page.locator('.doc-zoom')
    await expect(page.locator('.doc-page p', { hasText: 'Ordinary spaces only' })).toBeVisible({
      timeout: 30_000,
    })
    const off = await layout(page)
    expect(off.marks).toEqual([])

    await page.locator('.doc-page p', { hasText: 'Opening paragraph' }).click()
    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+8' : 'Control+Shift+8')
    await expect(canvas).toHaveClass(/\bshow-marks\b/)
    await expect
      .poll(async () => (await layout(page)).marks)
      .toEqual([
        { text: '\u00a0', mark: '"°"' },
        { text: '\u00a0', mark: '"°"' },
      ])
    // nothing moved
    expect((await layout(page)).paras).toEqual(off.paras)
    await page.screenshot({ path: test.info().outputPath('nbsp-marks.png') })

    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+8' : 'Control+Shift+8')
    await expect(canvas).not.toHaveClass(/\bshow-marks\b/)
    await expect.poll(async () => (await layout(page)).marks).toEqual([])
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
