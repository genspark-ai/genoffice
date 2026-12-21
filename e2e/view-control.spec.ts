import { test, expect, type Page } from '@playwright/test'
import { mkdtemp, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { PDFDocument } from 'pdf-lib'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'

/**
 * The `view` request of `window.__genofficeControl`: what voice control sends for
 * "next page", "back to the top" or "zoom in". Each app moves its own view and
 * answers with whether it moved and where it is.
 */

const DECK = resolve(__dirname, '../packages/pptx-engine/tests/fixtures/01_standard_business.pptx')
const DOC = resolve(__dirname, 'assets/justify-pagegap-fr.docx')
const BOOK = resolve(__dirname, '../apps/sheets/fixtures/generated/compatibility-basic.xlsx')

type Reply =
  | { status: 'ok'; result: { moved: boolean; at: string } }
  | { status: 'not_ready' }
  | { status: 'error'; error: { reason: string; message: string } }

async function view(page: Page, request: Record<string, unknown>): Promise<Reply> {
  const deadline = Date.now() + 30_000
  for (;;) {
    const reply = await page.evaluate(async (sent) => {
      const hook = (window as unknown as { __genofficeControl?: (req: unknown) => unknown })
        .__genofficeControl
      return hook ? await hook({ cmd: 'view', view: sent }) : { status: 'not_ready' }
    }, request)
    if ((reply as Reply).status !== 'not_ready' || Date.now() > deadline) return reply as Reply
    await page.waitForTimeout(250)
  }
}

const moved = (at: string | RegExp) => ({
  status: 'ok',
  result: { moved: true, at: typeof at === 'string' ? at : expect.stringMatching(at) },
})

const scrollTop = (page: Page, selector: string): Promise<number> =>
  page.evaluate((sel) => document.querySelector(sel)?.scrollTop ?? -1, selector)

const paragraphs = (count: number): string[] =>
  Array.from(
    { length: count },
    (_, n) => `Paragraph ${n + 1} makes the page taller than the window.`,
  )

test.describe('view control', () => {
  test('a deck steps through its slides and zooms', async () => {
    test.setTimeout(120_000)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'view-slides',
      openFile: DECK,
    })
    try {
      const page = await waitForPageWithUrl(launched.app, '://slides/')
      expect(await view(page, { step: 'next' })).toMatchObject(moved(/^slide 2 of \d+$/))
      await expect(page.locator('.thumb').nth(1)).toHaveClass(/\bactive\b/)
      expect(await view(page, { step: 'start' })).toMatchObject(moved(/^slide 1 of /))
      expect(await view(page, { step: 'previous' })).toMatchObject({ result: { moved: false } })
      expect(await view(page, { page: 3 })).toMatchObject(moved(/^slide 3 of /))
      await expect(page.locator('.thumb').nth(2)).toHaveClass(/\bactive\b/)
      expect(await view(page, { page: 999 })).toMatchObject({ error: { reason: 'out_of_range' } })
      expect(await view(page, { zoom: 200 })).toMatchObject(moved('zoom 200%'))

      // a running show takes its own keys: the request steps the show, and the editor follows on exit
      await page.keyboard.press('F5')
      await expect(page.locator('.slideshow')).toBeVisible()
      expect(await view(page, { page: 2 })).toMatchObject(
        moved(/^slide 2 of \d+ in the slide show$/),
      )
      expect(await view(page, { step: 'start' })).toMatchObject(moved(/^slide 1 of /))
      expect(await view(page, { step: 'previous' })).toMatchObject({ result: { moved: false } })
      expect(await view(page, { page: 2 })).toMatchObject(moved(/^slide 2 of /))
      expect(await view(page, { zoom: 'in' })).toMatchObject({ error: { reason: 'unsupported' } })
      await page.keyboard.press('Escape')
      await expect(page.locator('.slideshow')).toHaveCount(0)
      await expect(page.locator('.thumb').nth(1)).toHaveClass(/\bactive\b/)
    } finally {
      await closeAndSaveVideo(launched, 'view-slides')
    }
  })

  test('a document scrolls by the screen and turns to a page', async () => {
    test.setTimeout(120_000)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'view-docs',
      openFile: DOC,
    })
    try {
      const page = await waitForPageWithUrl(launched.app, '://docs/')
      const end = await view(page, { step: 'end' })
      expect(end).toMatchObject(moved(/^page \d+ of \d+$/))
      expect(await scrollTop(page, '.editor-scroll')).toBeGreaterThan(0)
      expect(await view(page, { step: 'down' })).toMatchObject({ result: { moved: false } })
      expect(await view(page, { step: 'start' })).toMatchObject(moved(/^page 1 of /))
      expect(await scrollTop(page, '.editor-scroll')).toBe(0)

      const pages = Number(/of (\d+)$/.exec((end as { result: { at: string } }).result.at)![1])
      expect(pages).toBeGreaterThan(1)
      expect(await view(page, { step: 'next' })).toMatchObject(moved(`page 2 of ${pages}`))
      const second = await scrollTop(page, '.editor-scroll')
      expect(second).toBeGreaterThan(0)
      expect(await view(page, { page: 1 })).toMatchObject(moved(`page 1 of ${pages}`))
      expect(await view(page, { page: 2 })).toMatchObject(moved(`page 2 of ${pages}`))
      expect(await scrollTop(page, '.editor-scroll')).toBe(second)
      expect(await view(page, { zoom: 'in' })).toMatchObject(moved(/^zoom \d+%$/))
    } finally {
      await closeAndSaveVideo(launched, 'view-docs')
    }
  })

  test('a workbook pages down with its active cell and zooms', async () => {
    test.setTimeout(120_000)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'view-sheets',
      openFile: BOOK,
    })
    try {
      const page = await waitForPageWithUrl(launched.app, '://sheets/')
      // the grid takes its first selection a moment after the window is up
      await expect
        .poll(async () => (await view(page, { step: 'down' })) as unknown, { timeout: 30_000 })
        .toMatchObject({ result: { moved: true } })
      expect(await view(page, { step: 'start' })).toMatchObject(moved(/, cell A1$/))
      const down = await view(page, { step: 'down' })
      expect(down).toMatchObject(moved(/^sheet .+, cell [A-Z]+\d+$/))
      const row = Number(/(\d+)$/.exec((down as { result: { at: string } }).result.at)![1])
      expect(row).toBeGreaterThan(5)
      expect(await view(page, { step: 'up' })).toMatchObject(moved(/, cell [A-Z]+\d+$/))
      expect(await view(page, { sheet: 'no such sheet' })).toMatchObject({
        error: { reason: 'sheet_not_found' },
      })
      expect(await view(page, { zoom: 150 })).toMatchObject(moved('zoom 150%'))
    } finally {
      await closeAndSaveVideo(launched, 'view-sheets')
    }
  })

  test('a PDF turns its pages', async () => {
    test.setTimeout(120_000)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-view-pdf-'))
    const pdfPath = join(dir, 'five.pdf')
    const doc = await PDFDocument.create()
    for (let n = 0; n < 5; n++) doc.addPage([400, 600])
    await writeFile(pdfPath, await doc.save())
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'view-pdf',
      openFile: pdfPath,
    })
    try {
      const page = await waitForPageWithUrl(launched.app, '://pdf/')
      await expect(page.locator('.pdf-thumb')).toHaveCount(5)
      expect(await view(page, { step: 'next' })).toMatchObject(moved('page 2 of 5'))
      expect(await view(page, { step: 'next', times: 2 })).toMatchObject(moved('page 4 of 5'))
      const fourth = await scrollTop(page, '.pdf-scroll')
      expect(await view(page, { step: 'previous' })).toMatchObject(moved('page 3 of 5'))
      expect(await view(page, { page: 4 })).toMatchObject(moved('page 4 of 5'))
      expect(await scrollTop(page, '.pdf-scroll')).toBe(fourth)
      expect(await view(page, { step: 'start' })).toMatchObject(moved('page 1 of 5'))
      expect(await scrollTop(page, '.pdf-scroll')).toBe(0)
      expect(await view(page, { zoom: 'in' })).toMatchObject(moved(/^zoom \d+%$/))
    } finally {
      await closeAndSaveVideo(launched, 'view-pdf')
    }
  })

  test('a Markdown file scrolls by the screen', async () => {
    test.setTimeout(120_000)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-view-md-'))
    const mdPath = join(dir, 'long.md')
    await writeFile(mdPath, `# Long note\n\n${paragraphs(200).join('\n\n')}\n`)
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'view-markdown',
      openFile: mdPath,
    })
    try {
      const page = await waitForPageWithUrl(launched.app, '://markdown/')
      await expect(page.locator('.doc-editor h1')).toHaveText('Long note')
      expect(await view(page, { step: 'down' })).toMatchObject(moved(/% of the way down$/))
      expect(await scrollTop(page, '.editor-scroll')).toBeGreaterThan(0)
      expect(await view(page, { step: 'end' })).toMatchObject(moved('the end'))
      expect(await view(page, { step: 'start' })).toMatchObject(moved('the top'))
      expect(await scrollTop(page, '.editor-scroll')).toBe(0)
      expect(await view(page, { page: 2 })).toMatchObject({ error: { reason: 'unsupported' } })
      expect(await view(page, { zoom: 'in' })).toMatchObject(moved('zoom 110%'))
    } finally {
      await closeAndSaveVideo(launched, 'view-markdown')
    }
  })

  test('an HTML page scrolls inside its preview frame', async () => {
    test.setTimeout(120_000)
    const dir = await mkdtemp(join(tmpdir(), 'genoffice-view-html-'))
    const htmlPath = join(dir, 'long.html')
    const body = paragraphs(200)
      .map((text) => `<p>${text}</p>`)
      .join('\n')
    await writeFile(
      htmlPath,
      `<!doctype html><html><head><title>Long page</title></head><body>${body}</body></html>`,
    )
    const launched = await launchShell({
      onboardingSeen: true,
      videoDir: 'view-html',
      openFile: htmlPath,
    })
    try {
      const page = await waitForPageWithUrl(launched.app, '://html/')
      await expect(page.locator('.preview-frame')).toBeVisible()
      await expect
        .poll(async () => (await view(page, { step: 'down' })).status, { timeout: 30_000 })
        .toBe('ok')
      expect(await view(page, { step: 'end' })).toMatchObject(moved('the end'))
      expect(await view(page, { step: 'down' })).toMatchObject({ result: { moved: false } })
      expect(await view(page, { step: 'start' })).toMatchObject(moved('the top'))
      expect(await view(page, { zoom: 'out' })).toMatchObject(moved('zoom 90%'))
    } finally {
      await closeAndSaveVideo(launched, 'view-html')
    }
  })
})
