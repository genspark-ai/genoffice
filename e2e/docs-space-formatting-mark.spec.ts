/**
 * Formatting marks show Word's · over every ordinary space
 * (genspark-ai/genoffice#2809), drawn over the character so nothing moves:
 * in a justified line the dot sits in the middle of the stretched space, and
 * a space typed with the marks on gets its dot at once.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para } from './docs-objects-fixture'

const VIDEO_DIR = 'docs-space-formatting-mark'
const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const JUSTIFIED =
  'Justified text stretches every space on a line that wraps, so a double space is hard to see ' +
  'among the others without the marks, which is why the dots help when the margins are this ' +
  'narrow and the words are this long.'

const layout = (page: Page) =>
  page.evaluate(() => ({
    spaces: document.querySelectorAll('.doc-page .doc-fmt-space').length,
    marks: Array.from(document.querySelectorAll('.doc-page .doc-fmt-space'))
      .slice(0, 3)
      .map((el) => ({ text: el.textContent, mark: getComputedStyle(el, '::after').content })),
    nbsp: document.querySelectorAll('.doc-page .doc-fmt-nbsp').length,
    paras: Array.from(document.querySelectorAll('.doc-page p')).map((p) => {
      const r = p.getBoundingClientRect()
      return [Math.round(r.x), Math.round(r.y), Math.round(r.width), Math.round(r.height)]
    }),
  }))

/** in the justified paragraph's first line: each space's width and how far its dot is from its middle */
const justifiedSpaces = (page: Page) =>
  page.evaluate(
    (start) => {
      const p = Array.from(document.querySelectorAll<HTMLElement>('.doc-page p')).find((el) =>
        el.textContent?.startsWith(start),
      )
      const spans = Array.from(p?.querySelectorAll<HTMLElement>('.doc-fmt-space') ?? [])
      const firstTop = spans[0]?.getBoundingClientRect().top ?? 0
      return (
        spans
          .filter((s) => Math.abs(s.getBoundingClientRect().top - firstTop) < 2)
          .map((s) => {
            // the ::after box is not in the DOM: its used left says where it sits
            const cs = getComputedStyle(s, '::after')
            return {
              width: s.getBoundingClientRect().width,
              left: parseFloat(cs.left),
              position: cs.position,
            }
          })
          // the space the line wraps at hangs at its natural width
          .slice(0, -1)
      )
    },
    JUSTIFIED.slice(0, 20),
  )

test('formatting marks draw · over spaces without moving the text', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-space-')))
  const docPath = join(dir, 'spaces.docx')
  writeFileSync(
    docPath,
    await docxWith(
      para('Opening paragraph') +
        `<w:p>${run('Two  spaces and 10\u00a0km')}</w:p>` +
        `<w:p><w:pPr><w:jc w:val="both"/></w:pPr>${run(JUSTIFIED)}</w:p>` +
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="3600" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>',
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
    const opening = page.locator('.doc-page p', { hasText: 'Opening paragraph' })
    await expect(opening).toBeVisible({ timeout: 30_000 })
    const off = await layout(page)
    expect(off.spaces).toBe(0)

    const words = (s: string) => s.split(' ').length - 1
    const expected =
      words('Opening paragraph') + words('Two  spaces and 10\u00a0km') + words(JUSTIFIED)

    await opening.click()
    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+8' : 'Control+Shift+8')
    await expect(canvas).toHaveClass(/\bshow-marks\b/)
    await expect.poll(async () => (await layout(page)).spaces).toBe(expected)
    const on = await layout(page)
    expect(on.marks).toEqual([
      { text: ' ', mark: '"·"' },
      { text: ' ', mark: '"·"' },
      { text: ' ', mark: '"·"' },
    ])
    // the non-breaking space keeps its ° and gets no dot
    expect(on.nbsp).toBe(1)
    // nothing moved
    expect(on.paras).toEqual(off.paras)

    // justified: the first line's spaces are stretched, each dot out of flow at its middle
    const line = await justifiedSpaces(page)
    expect(line.length).toBeGreaterThan(3)
    // the opening paragraph's space is left-aligned, so at its natural width
    const natural = await page.evaluate(
      () =>
        document.querySelector<HTMLElement>('.doc-page .doc-fmt-space')?.getBoundingClientRect()
          .width ?? 0,
    )
    expect(natural).toBeGreaterThan(0)
    expect(Math.min(...line.map((s) => s.width))).toBeGreaterThan(natural * 1.5)
    for (const s of line) {
      expect(s.position).toBe('absolute')
      expect(Math.abs(s.left - s.width / 2)).toBeLessThan(0.5)
    }
    await page.screenshot({ path: test.info().outputPath('space-marks.png') })

    // a space typed with the marks on gets its dot
    await opening.click()
    await page.keyboard.press('End')
    await page.keyboard.type(' more')
    await expect.poll(async () => (await layout(page)).spaces).toBe(expected + 1)

    await page.keyboard.press(process.platform === 'darwin' ? 'Meta+8' : 'Control+Shift+8')
    await expect(canvas).not.toHaveClass(/\bshow-marks\b/)
    await expect.poll(async () => (await layout(page)).spaces).toBe(0)
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
