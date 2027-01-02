/**
 * A shape that text flows around, dragged by its move handle: it stays where
 * it was let go, a second drag goes on from there, and the box and every line
 * of text stand in the same place once the saved file is opened again.
 */
import { test, expect, type Page } from '@playwright/test'
import { mkdtempSync, realpathSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, saveFromMenu, shapeParagraph } from './docs-objects-fixture'

const VIDEO = 'docs-moved-text-box'
const TEXT = 'The driver calls before each stop so that nobody waits at the door. '.repeat(4)
const WRAPS = {
  square: '<wp:wrapSquare wrapText="bothSides"/>',
  'top and bottom': '<wp:wrapTopAndBottom/>',
}

/** the shape and the lines of the body text, px from the page's corner */
const layout = (page: Page) =>
  page.evaluate(() => {
    const paper = document.querySelector('.doc-page')!
    const { left, top } = paper.getBoundingClientRect()
    const at = (r: DOMRect) => [r.left - left, r.top - top, r.width].map(Math.round)
    const range = document.createRange()
    return {
      box: at(paper.querySelector('.doc-textbox')!.getBoundingClientRect()),
      text: Array.from(paper.querySelectorAll(':scope > p'), (p) => {
        range.selectNodeContents(p)
        return Array.from(range.getClientRects(), at)
      }),
    }
  })

type Layout = Awaited<ReturnType<typeof layout>>

/** the furthest any edge or line of one layout stands from the other, px; a line at half a pixel rounds either way */
function apart(a: Layout, b: Layout): number {
  const [from, to] = [a, b].map(({ box, text }) => [box, ...text.flat()].flat())
  return from.length === to.length ? Math.max(...from.map((v, i) => Math.abs(v - to[i]))) : Infinity
}

/** the layout once the text has settled around the shape */
async function settled(page: Page): Promise<Layout> {
  let last = await layout(page)
  await expect(async () => {
    const before = last
    await page.waitForTimeout(500)
    last = await layout(page)
    expect(last).toEqual(before)
  }).toPass({ timeout: 15_000 })
  return last
}

async function drag(page: Page, dx: number, dy: number): Promise<void> {
  // let go of the shape first: the frame of a selected one shifts it by a pixel
  await page.locator('.doc-page > p').last().click()
  const start = await layout(page)
  const shape = (await page.locator('.doc-page .doc-textbox').boundingBox())!
  await page.mouse.click(shape.x + shape.width / 2, shape.y + shape.height / 2)
  const handle = (await page.locator('.doc-protected-textboxes .doc-move-handle').boundingBox())!
  // the handle stands at the shape, wherever that is
  expect(Math.abs(handle.x + handle.width - shape.x)).toBeLessThan(8)
  expect(Math.abs(handle.y + handle.height - shape.y)).toBeLessThan(8)
  const x = handle.x + handle.width / 2
  const y = handle.y + handle.height / 2
  await page.mouse.move(x, y)
  await page.mouse.down()
  await page.mouse.move(x + dx, y + dy, { steps: 8 })
  await page.mouse.up()
  await expect
    .poll(async () => {
      const { box } = await layout(page)
      return Math.max(Math.abs(box[0] - start.box[0] - dx), Math.abs(box[1] - start.box[1] - dy))
    })
    .toBeLessThanOrEqual(3)
}

for (const [name, wrap] of Object.entries(WRAPS)) {
  test(`a dragged shape with ${name} wrapping stays, and reopens the same`, async () => {
    test.setTimeout(180_000)
    const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-moved-box-')))
    const docPath = join(dir, 'moved.docx')
    const shape = shapeParagraph(1, 0, 0, 200, 70).replace('<wp:wrapNone/>', wrap)
    writeFileSync(docPath, await docxWith(para(TEXT) + shape + para(TEXT).repeat(3)))
    const open = () => launchShell({ onboardingSeen: true, videoDir: VIDEO, openFile: docPath })
    let launched = await open()
    try {
      let page = await waitForPageWithUrl(launched.app, '://docs/')
      await expect(page.locator('.doc-page .doc-textbox')).toBeVisible({ timeout: 30_000 })
      await drag(page, 330, 40)
      await drag(page, -120, 25)
      await drag(page, 40, -45)
      await page.locator('.doc-page > p').last().click()
      const dropped = await settled(page)
      const before = statSync(docPath).mtimeMs
      await saveFromMenu(launched.app)
      await expect
        .poll(() => statSync(docPath).mtimeMs, { timeout: 15_000 })
        .toBeGreaterThan(before)
      await closeAndSaveVideo(launched, VIDEO)
      launched = await open()
      page = await waitForPageWithUrl(launched.app, '://docs/')
      await expect(page.locator('.doc-page .doc-textbox')).toBeVisible({ timeout: 30_000 })
      await expect.poll(async () => apart(await layout(page), dropped)).toBeLessThanOrEqual(1)
    } finally {
      await closeAndSaveVideo(launched, VIDEO)
      rmSync(dir, { recursive: true, force: true })
    }
  })
}
