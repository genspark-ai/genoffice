/**
 * A header that is not open shows the red line under its misspelled words on every page's
 * strip, and a text box shows its own without being in text mode. Hide Spelling Errors takes
 * them off, correcting the word takes its line off, and nothing of it reaches the saved file.
 * A right-click on a misspelled word of a text box in text mode offers the spelling items.
 */
import { test, expect, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, saveFromMenu, shapeParagraph } from './docs-objects-fixture'
import { clickMenu } from './docs-word-acceptance-kit'

const VIDEO_DIR = 'docs-spelling-closed-stories'
const POLL = { timeout: 20_000, intervals: [250, 500, 1000] }
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const HEADER_XML = `<?xml version="1.0" encoding="UTF-8"?><w:hdr ${W}><w:p><w:r><w:t>A hedder line</w:t></w:r></w:p></w:hdr>`
const HIDE_SPELLING = ['Tools', 'Spelling and Grammar', 'Hide Spelling Errors']
const FIRST_HEADER = '.page-wrap > .page-hf-header'
const GAP_HEADER = '.page-gap-hf.page-hf-header'
const BOX = '.doc-page .doc-textbox'

/** two pages under a header reading "A hedder line", with a text box reading "Box wrnog text" */
async function fixture(): Promise<Buffer> {
  const box = shapeParagraph(1, 260, 10, 200, 60).replace(
    '<wps:bodyPr/>',
    '<wps:txbx><w:txbxContent><w:p><w:r><w:t>Box wrnog text</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/>',
  )
  const filler = Array.from({ length: 70 }, (_, i) => para(`Body line ${i + 1}`)).join('')
  const sect =
    '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/>' +
    '<w:pgSz w:w="12240" w:h="15840"/>' +
    '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>' +
    '</w:sectPr>'
  const zip = await JSZip.loadAsync(await docxWith(para('A clean line') + box + filler + sect))
  zip.file('word/header1.xml', HEADER_XML)
  const patch = async (path: string, close: string, add: string) =>
    zip.file(path, (await zip.file(path)!.async('string')).replace(close, add + close))
  await patch(
    '[Content_Types].xml',
    '</Types>',
    '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
  )
  await patch(
    'word/_rels/document.xml.rels',
    '</Relationships>',
    `<Relationship Id="rIdHeader" Type="${REL}/header" Target="header1.xml"/>`,
  )
  return zip.generateAsync({ type: 'nodebuffer' })
}

/** the words under a red line inside the first element matching `selector` */
const linesIn = (page: Page, selector: string) =>
  page.evaluate((selector) => {
    const root = document.querySelector(selector)
    const highlight = (CSS as unknown as { highlights: Map<string, Set<Range>> }).highlights.get(
      'docs-spelling',
    )
    return [...(highlight ?? [])]
      .filter((range) => !!root?.contains(range.startContainer))
      .sort((a, b) => a.compareBoundaryPoints(Range.START_TO_START, b))
      .map((range) => range.toString())
      .filter((word) => word !== '')
  }, selector)

const allLines = (page: Page) => linesIn(page, 'body')

/** the middle of `word` inside the first element matching `selector`, in window coordinates */
const wordPoint = (page: Page, selector: string, word: string) =>
  page.evaluate(
    ({ selector, word }) => {
      const root = document.querySelector(selector)
      if (!root) return null
      const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT)
      for (let node = walker.nextNode(); node; node = walker.nextNode()) {
        const at = node.textContent!.indexOf(word)
        if (at === -1) continue
        const range = document.createRange()
        range.setStart(node, at)
        range.setEnd(node, at + word.length)
        const box = range.getBoundingClientRect()
        return { x: box.left + box.width / 2, y: box.top + box.height / 2 }
      }
      return null
    },
    { selector, word },
  )

const dictionaryKnows = (page: Page, wrong: string[], right: string[]) =>
  page.evaluate(
    async ({ wrong, right }) => {
      const api = (window as unknown as { desktop: { spellIsMisspelled?(w: string): boolean } })
        .desktop
      for (let i = 0; i < 40; i++) {
        if (
          wrong.every((w) => api.spellIsMisspelled?.(w) === true) &&
          !right.some((w) => api.spellIsMisspelled?.(w))
        )
          return true
        await new Promise((resolve) => setTimeout(resolve, 500))
      }
      return false
    },
    { wrong, right },
  )

const menuItem = (page: Page, label: RegExp) =>
  page.locator('.ctx-menu .ctx-item', { has: page.locator('.ctx-label', { hasText: label }) })

async function open(docPath: string) {
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: VIDEO_DIR,
    openFile: docPath,
  })
  const page = await waitForPageWithUrl(launched.app, '://docs/')
  await expect(page.locator('.doc-page p', { hasText: 'Body line 1' }).first()).toBeVisible({
    timeout: 30_000,
  })
  return { launched, page }
}

test('closed header strips and a text box show their misspelled words; hiding, saving and correcting follow', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-spelling-closed-')))
  const docPath = join(dir, 'closed.docx')
  writeFileSync(docPath, await fixture())
  const { launched, page } = await open(docPath)
  try {
    const known = await dictionaryKnows(
      page,
      ['hedder', 'wrnog'],
      ['A', 'Box', 'line', 'text', 'Body', 'clean', 'header', 'too'],
    )
    test.skip(!known, 'no dictionary in this environment')

    // nothing is opened: the first page's header and the text box carry their lines
    await expect.poll(() => linesIn(page, FIRST_HEADER), POLL).toEqual(['hedder'])
    await expect.poll(() => linesIn(page, BOX), POLL).toEqual(['wrnog'])
    await expect(page.locator('.page-hf-editor')).toHaveCount(0)
    await expect(page.locator('.doc-content-editing')).toHaveCount(0)
    await page.screenshot({ path: test.info().outputPath('closed-first-page.png') })

    // the second page's strip of the same header carries its own
    const gapHeader = page.locator(GAP_HEADER).first()
    await gapHeader.scrollIntoViewIfNeeded()
    await expect(gapHeader).toContainText('A hedder line')
    await expect.poll(() => linesIn(page, GAP_HEADER), POLL).toEqual(['hedder'])
    await expect(page.locator('.page-hf-editor')).toHaveCount(0)
    await page.screenshot({ path: test.info().outputPath('closed-second-page.png') })
    const stripHtml = () => gapHeader.evaluate((el) => el.innerHTML)
    const withLines = await stripHtml()

    // Hide Spelling Errors takes every line off, and puts them back
    await clickMenu(launched.app, HIDE_SPELLING)
    await expect.poll(() => allLines(page), POLL).toEqual([])
    // the lines are highlight ranges: the strip's own markup is the same with and without them
    expect(await stripHtml()).toBe(withLines)
    await clickMenu(launched.app, HIDE_SPELLING)
    await expect.poll(() => linesIn(page, GAP_HEADER), POLL).toEqual(['hedder'])

    // a save after a change to the body alone writes the header part as it was read
    await page.locator('.doc-page p', { hasText: 'A clean line' }).first().click()
    await page.keyboard.press('End')
    await page.keyboard.type(' too', { delay: 20 })
    await expect(page.locator('.doc-page p', { hasText: 'A clean line too' })).toHaveCount(1)
    await saveFromMenu(launched.app)
    const saved = async () => JSZip.loadAsync(readFileSync(docPath))
    await expect
      .poll(async () => (await saved()).file('word/document.xml')!.async('string'), POLL)
      .toContain('A clean line too')
    expect(await (await saved()).file('word/header1.xml')!.async('string')).toBe(HEADER_XML)
    await expect.poll(() => linesIn(page, FIRST_HEADER), POLL).toEqual(['hedder'])

    // the word corrected in the header: its line goes from every strip, the text box keeps its own
    await page.locator(FIRST_HEADER).dblclick()
    const editor = page.locator('.page-hf-editor')
    await expect(editor).toBeVisible()
    await page.keyboard.press('End')
    for (let i = 0; i < 'hedder line'.length; i++) await page.keyboard.press('Backspace')
    await page.keyboard.type('header line', { delay: 20 })
    await expect(editor).toContainText('A header line')
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
    await expect(page.locator(FIRST_HEADER)).toContainText('A header line')
    await expect.poll(() => linesIn(page, FIRST_HEADER), POLL).toEqual([])
    await expect.poll(() => linesIn(page, BOX), POLL).toEqual(['wrnog'])
    await gapHeader.scrollIntoViewIfNeeded()
    await expect(gapHeader).toContainText('A header line')
    await expect.poll(() => linesIn(page, GAP_HEADER), POLL).toEqual([])
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('a right-click on a misspelled word of a text box in text mode offers the spelling items, and they act on the box', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-spelling-closed-')))
  const docPath = join(dir, 'box.docx')
  writeFileSync(docPath, await fixture())
  const { launched, page } = await open(docPath)
  try {
    const known = await dictionaryKnows(page, ['hedder', 'wrnog'], ['Box', 'text', 'Body', 'line'])
    test.skip(!known, 'no dictionary in this environment')
    await expect.poll(() => linesIn(page, BOX), POLL).toEqual(['wrnog'])

    // text mode, as a double-click makes it; the line stays under the word
    const start = (await wordPoint(page, BOX, 'Box'))!
    await page.mouse.dblclick(start.x, start.y)
    await expect(page.locator('.doc-content-editing')).toHaveCount(1)
    const end = (await wordPoint(page, BOX, 'text'))!
    await page.mouse.click(end.x, end.y)
    await expect
      .poll(() => page.evaluate(() => !!document.activeElement?.closest('.doc-textbox-editor')))
      .toBe(true)
    await expect.poll(() => linesIn(page, BOX), POLL).toEqual(['wrnog'])

    const wrnog = (await wordPoint(page, BOX, 'wrnog'))!
    await page.mouse.click(wrnog.x, wrnog.y, { button: 'right' })
    await expect(menuItem(page, /^Ignore Once$/)).toBeVisible()
    await expect(menuItem(page, /^Ignore All$/)).toBeVisible()
    await expect(menuItem(page, /^Add to Dictionary$/)).toBeVisible()
    await expect(page.locator('.ctx-menu [data-ctx="spell-dialog"]')).toBeVisible()
    await page.screenshot({ path: test.info().outputPath('text-box-spelling-menu.png') })

    // a suggestion replaces the word in the box; without one, Ignore Once sets it aside
    const suggestion = page.locator('.ctx-menu [data-ctx="spell-suggestion"]').first()
    if (await suggestion.count()) {
      const to = (await suggestion.locator('.ctx-label').innerText()).trim()
      await suggestion.click()
      await expect(page.locator(BOX).first()).toContainText(`Box ${to} text`)
    } else {
      await menuItem(page, /^Ignore Once$/).click()
    }
    await expect(page.locator('.ctx-menu')).toHaveCount(0)
    await expect.poll(() => linesIn(page, BOX), POLL).toEqual([])
    // the body and the header were not touched
    await expect(page.locator('.doc-page p', { hasText: 'A clean line' })).toHaveText(
      'A clean line',
    )
    await expect.poll(() => linesIn(page, FIRST_HEADER), POLL).toEqual(['hedder'])
  } finally {
    await closeAndSaveVideo(launched, VIDEO_DIR)
    rmSync(dir, { recursive: true, force: true })
  }
})
