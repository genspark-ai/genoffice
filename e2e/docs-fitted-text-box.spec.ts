/**
 * A text box with "Wrap text in shape" off and "Resize shape to fit text" on is
 * as wide as its longest line, whatever width the file holds (#3547): at every
 * zoom, while its text grows, and after Undo in the box. Showing it is no edit.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, reveal } from './helpers'
import { docxWith, para, saveFromMenu, shapeParagraph } from './docs-objects-fixture'

const VIDEO = 'docs-fitted-text-box'
// the spaces at the end of the longest line take no width
const LINES = [`route customer_orders to warehouse_north on weekdays${' '.repeat(12)}`, 'repeat']

/** saved far too narrow for its lines, and too high */
const box = (wrap: string, lines: string[], x = 0, from: 'text' | 'margin' = 'text') =>
  shapeParagraph(1, x, 0, 192, 192, from)
    .replace('<wp:wrapNone/>', wrap)
    .replace(
      '<wps:bodyPr/>',
      `<wps:txbx><w:txbxContent>${lines.map(para).join('').replaceAll('<w:t>', '<w:t xml:space="preserve">')}</w:txbxContent></wps:txbx>` +
        '<wps:bodyPr wrap="none"><a:spAutoFit/></wps:bodyPr>',
    )

/** each box and the paragraph after them, px of the page at 100% */
const layout = (page: Page) =>
  page.evaluate(() => {
    const paper = document.querySelector('.doc-page')!
    const zoom = parseFloat(getComputedStyle(paper.closest('.doc-zoom')!).zoom) || 1
    const px = (v: number) => Math.round(v / zoom)
    const range = document.createRange()
    const boxes = Array.from(paper.querySelectorAll('.doc-textbox'), (el) => {
      const rows = Array.from(el.querySelectorAll('.doc-textbox-para'), (p) => {
        range.selectNodeContents(p)
        const rects = Array.from(range.getClientRects()).filter((r) => r.width > 0)
        return new Set(rects.map((r) => px(r.top))).size
      })
      const { top, width, height } = el.getBoundingClientRect()
      return { rows, width: px(width), bottom: px(top + height) }
    })
    const below = paper.querySelector(':scope > p:last-of-type')!.getBoundingClientRect()
    return { boxes, below: px(below.top) }
  })

test('a text box that fits its text is as wide as its longest line', async () => {
  test.setTimeout(120_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-fitted-box-')))
  const docPath = join(dir, 'fitted.docx')
  const beside = box('<wp:wrapSquare wrapText="bothSides"/>', ['short code'])
  const band = box('<wp:wrapTopAndBottom/>', LINES)
  writeFileSync(docPath, await docxWith(beside + para('Example') + band + para('The next section')))
  const launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO, openFile: docPath })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const shown = page.locator('.doc-page .doc-textbox')
    await expect(shown).toHaveCount(2, { timeout: 30_000 })
    const zoom = async (to: number) => {
      await page.locator('input[type=range]').first().fill(String(to))
      await expect
        .poll(() => page.locator('.doc-zoom').evaluate((el) => getComputedStyle(el).zoom))
        .toBe(String(to / 100))
    }
    await zoom(100)
    await expect.poll(async () => (await layout(page)).boxes[1].rows).toEqual([1, 1])
    // the text below starts under the lines, past the line of the box's own paragraph
    const gap = ({ boxes, below }: Awaited<ReturnType<typeof layout>>) => below - boxes[1].bottom
    await expect.poll(async () => gap(await layout(page))).toBeLessThan(45)
    const opened = await layout(page)
    expect(opened.boxes[0].width).toBeLessThan(150)
    expect(opened.boxes[1].width).toBeGreaterThan(300)
    expect(opened.boxes[1].width).toBeLessThan(440)
    for (const to of [120, 150]) {
      await zoom(to)
      await expect.poll(async () => (await layout(page)).boxes[1].rows).toEqual([1, 1])
      expect(Math.abs((await layout(page)).boxes[1].width - opened.boxes[1].width)).toBeLessThan(4)
    }
    await zoom(100)
    await expect(page.locator('.qa-btn[aria-label^="Save"]')).toBeDisabled()

    // a line that fills the row leaves no room beside the box, and Undo in the box brings it back
    await shown.first().dblclick({ position: { x: 20, y: 9 } })
    await page.keyboard.press('End')
    await page.keyboard.type(
      ' and then the order goes on to the next warehouse where it waits a day',
    )
    await expect.poll(async () => (await layout(page)).boxes[0].width).toBeGreaterThan(560)
    await page.locator('.doc-page > p').last().click()
    await shown.first().dblclick({ position: { x: 20, y: 9 } })
    await page.keyboard.press('Control+z')
    await expect.poll(async () => (await layout(page)).boxes[0]).toEqual(opened.boxes[0])
  } finally {
    await closeAndSaveVideo(launched, VIDEO)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('moving and sizing such a box goes by the width it is drawn at', async () => {
  test.setTimeout(120_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-fitted-box-')))
  const docPath = join(dir, 'moved.docx')
  const band = box('<wp:wrapTopAndBottom/>', LINES, 50, 'margin')
  // saved past the edge of the paper, which holds it back
  const beside = box('<wp:wrapSquare wrapText="bothSides"/>', [LINES[0].trim()], 400)
  const gap = Array.from({ length: 8 }, () => para('Example')).join('')
  writeFileSync(docPath, await docxWith(band + gap + beside + gap))
  const launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO, openFile: docPath })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    const shown = page.locator('.doc-page .doc-textbox')
    await expect(shown).toHaveCount(2, { timeout: 30_000 })
    await page.locator('input[type=range]').first().fill('100')
    await expect
      .poll(async () => (await layout(page)).boxes.map((b) => b.rows))
      .toEqual([[1, 1], [1]])
    const left = (index: number) =>
      shown.nth(index).evaluate((el) => {
        const paper = el.closest('.doc-page')!.getBoundingClientRect()
        return Math.round(el.getBoundingClientRect().left - paper.left)
      })

    // the caret behind the spaces of a line: the box grows, and the line stays in sight
    const drawn = (await layout(page)).boxes[0].width
    await shown.first().dblclick({ position: { x: 20, y: 9 } })
    await page.keyboard.press('Control+Home')
    await page.keyboard.press('End')
    await page.keyboard.type('   ')
    await expect.poll(async () => (await layout(page)).boxes[0].width).toBeGreaterThan(drawn + 40)
    expect(await shown.first().evaluate((el) => el.scrollLeft)).toBe(0)
    await page.locator('.doc-page > p').last().click()
    await expect.poll(async () => (await layout(page)).boxes[0].width).toBe(drawn)

    // Size and Position shows that width, and its OK alone changes nothing
    await shown.first().click({ position: { x: 20, y: 9 } })
    await shown.first().click({ button: 'right', position: { x: 60, y: 1 } })
    await page
      .getByText(/^Size and Position/)
      .first()
      .click()
    const size = page.locator('.shape-size-dialog')
    const inches = await size.locator('input:not([type=radio])').first().inputValue()
    expect(Math.abs(parseFloat(inches) * 96 - drawn)).toBeLessThan(2)
    await size.getByRole('button', { name: 'OK' }).click()
    await expect(shown.first()).toHaveClass(/doc-textbox-fits/)

    // dragged from where it shows, not from where it is saved
    const from = await left(1)
    // (the paragraphs beside it lie over its left part)
    await shown.nth(1).click({ position: { x: drawn - 20, y: 9 } })
    const grip = page.locator('.ProseMirror-selectednode .doc-move-handle')
    const at = (await grip.boundingBox())!
    await page.mouse.move(at.x + at.width / 2, at.y + at.height / 2)
    await page.mouse.down()
    await page.mouse.move(at.x + at.width / 2 - 60, at.y + at.height / 2, { steps: 6 })
    await page.mouse.up()
    await expect.poll(async () => Math.abs((await left(1)) - (from - 60))).toBeLessThan(3)

    // aligned with the edge of the paper, and saved there
    await shown.first().click()
    await page.locator('.ribbon-tab', { hasText: /^Layout$/ }).click()
    await (
      await reveal(page.locator('.rb-big:not(.rb-group-fold)', { hasText: /^Align$/ }))
    ).click()
    await page.locator('.layout-menu button', { hasText: /^Align Left$/ }).click()
    await expect.poll(() => left(0)).toBe(0)
    await saveFromMenu(launched.app)
    await expect(page.locator('.qa-btn[aria-label^="Save"]')).toBeDisabled()
    expect(await left(0)).toBe(0)
    const zip = await JSZip.loadAsync(readFileSync(docPath))
    const xml = await zip.file('word/document.xml')!.async('string')
    const placed = /<wp:posOffset>(-?\d+)/.exec(xml)![1]
    expect(Math.abs(Number(placed) / 9525 + 96)).toBeLessThan(1)
    expect(xml.match(/<wp:extent cx="1828800" cy="1828800"/g)).toHaveLength(2)
  } finally {
    await closeAndSaveVideo(launched, VIDEO)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('an indented paragraph leaves such a box the rest of the column', async () => {
  test.setTimeout(120_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-fitted-box-')))
  const docPath = join(dir, 'indented.docx')
  const long = `${LINES[0].trim()} and then ${LINES[0].trim()}`
  const inLine = (xml: string) =>
    xml
      .replace(/<wp:anchor[^>]*>[\s\S]*?(?=<wp:extent)/, '<wp:inline>')
      .replace(/<wp:wrap[^>]*>/, '')
      .replace('</wp:anchor>', '</wp:inline>')
  const beside = '<wp:wrapSquare wrapText="bothSides"/>'
  const indented = (xml: string, ind: string) =>
    xml.replace('<w:p>', `<w:p><w:pPr><w:ind ${ind}/></w:pPr>`)
  const boxes = [
    inLine(box(beside, [long])),
    indented(inLine(box(beside, [long])), 'w:left="2880"'),
    indented(box(beside, [long]), 'w:left="2880"'),
    indented(inLine(box(beside, [long])), 'w:right="2880"'),
    indented(inLine(box(beside, [long])), 'w:firstLine="1440"'),
    inLine(box(beside, ['short code'])),
    indented(inLine(box(beside, ['short code'])), 'w:left="2880"'),
  ]
  writeFileSync(docPath, await docxWith(boxes.map((xml) => xml + para('Example')).join('')))
  const launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO, openFile: docPath })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(page.locator('.doc-page .doc-textbox')).toHaveCount(boxes.length, {
      timeout: 30_000,
    })
    await page.locator('input[type=range]').first().fill('100')
    // the left and right edge of each box, from the left edge of the column
    const edges = () =>
      page.evaluate(() => {
        const column = document.querySelector('.doc-page > p')!.getBoundingClientRect()
        return Array.from(document.querySelectorAll('.doc-page .doc-textbox'), (el) => {
          const { left, right } = el.getBoundingClientRect()
          return [left, right].map((x) => Math.round(x - column.left))
        })
      })
    await expect.poll(async () => (await edges())[0][0]).toBe(0)
    const [[, end], ...rest] = await edges()
    const short = rest[4][1]
    expect(short).toBeLessThan(150)
    expect(rest).toEqual([
      [192, end],
      [192, end],
      [0, end],
      [0, end],
      [0, short],
      [192, 192 + short],
    ])
  } finally {
    await closeAndSaveVideo(launched, VIDEO)
    rmSync(dir, { recursive: true, force: true })
  }
})
