/**
 * Drawings anchored in the same paragraph are selected one by one with Shift,
 * together with each other and with objects elsewhere: Align and Distribute
 * move the selected ones, a drag takes them all along, each in one undo step,
 * and the saved file changes only the anchors of the drawings that moved.
 */
import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, reveal } from './helpers'
import {
  boxRects,
  docxWith,
  para,
  pictureRun,
  rects,
  saveFromMenu,
  shapeParagraph,
  type Rect,
} from './docs-objects-fixture'

const VIDEO = 'docs-shared-paragraph-select'
const EMU_PER_PX = 9525
const PICTURE = '.doc-page .doc-img-wrap'

const run = (xml: string, prst: string) =>
  xml.slice('<w:p>'.length, -'</w:p>'.length).replace('prst="rect"', `prst="${prst}"`)

/** one paragraph anchoring three shapes at different places, and a picture alone in a paragraph further down */
const docxWithShared = (prst: string): Promise<Buffer> =>
  docxWith(
    para('First') +
      `<w:p>${run(shapeParagraph(1, 40, 30, 120, 60), prst)}${run(shapeParagraph(2, 260, 120, 80, 90), prst)}` +
      `${run(shapeParagraph(3, 150, 260, 100, 40), prst)}</w:p>` +
      ['Second', 'Third', 'Fourth', 'Fifth', 'Sixth', 'Seventh', 'Eighth', 'Ninth']
        .map(para)
        .join('') +
      `<w:p>${pictureRun(9, 30, 20, 90, 70)}</w:p>` +
      ['Tenth', 'Eleventh', 'Twelfth', 'Last'].map(para).join(''),
  )

const anchorsIn = (xml: string): string[] =>
  Array.from(xml.matchAll(/<wp:anchor[\s\S]*?<\/wp:anchor>/g), (m) => m[0])

const anchorsOf = async (file: string): Promise<string[]> => {
  const zip = await JSZip.loadAsync(readFileSync(file))
  return anchorsIn((await zip.file('word/document.xml')?.async('string')) ?? '')
}

/** the anchor's offsets from its column and its paragraph, px */
const offsetsOf = (anchor: string): number[] =>
  Array.from(anchor.matchAll(/<wp:posOffset>(-?\d+)<\/wp:posOffset>/g), (m) =>
    Math.round(Number(m[1]) / EMU_PER_PX),
  )

const undo = (app: ElectronApplication) =>
  app.evaluate(({ Menu }) => {
    const edit = Menu.getApplicationMenu()?.items.find((item) => item.label === 'Edit')
    edit?.submenu?.items.find((candidate) => candidate.label.startsWith('Undo'))?.click()
  })

const zoomOf = (page: Page) =>
  page.evaluate(() => {
    const el = document.querySelector('.doc-zoom')
    return el ? parseFloat(getComputedStyle(el).zoom || '1') || 1 : 1
  })

/** selects the drawings `picks` of the shared paragraph together, the first by a plain click */
async function pickDrawings(page: Page, picks: number[]) {
  const boxes = page.locator('.doc-page .doc-textbox')
  await page.locator('.doc-page p', { hasText: 'Last' }).click()
  await boxes.nth(picks[0]).click()
  for (const i of picks.slice(1)) await boxes.nth(i).click({ modifiers: ['Shift'] })
  await expect(page.locator('.doc-page .doc-box-selected')).toHaveCount(
    picks.length > 1 ? picks.length : 0,
  )
}

async function alignEachOther(page: Page, item: string) {
  const layout = page.locator('.ribbon-tab', { hasText: /^Layout$/ })
  if ((await page.locator('.ribbon-tab.active', { hasText: /^Layout$/ }).count()) === 0)
    await layout.click()
  const alignButton = page.locator('.rb-big:not(.rb-group-fold)', { hasText: /^Align$/ })
  await expect(alignButton).toBeEnabled()
  await (await reveal(alignButton)).click()
  const each = page.locator('.layout-menu button', { hasText: /^Align Selected Objects$/ })
  await expect(each).toBeEnabled()
  if ((await each.getAttribute('aria-checked')) !== 'true') await each.click()
  await page.locator('.layout-menu button', { hasText: new RegExp(`^${item}$`) }).click()
}

const near = (a: Rect, b: Rect, by = 1.5) =>
  Math.abs(a.left - b.left) < by && Math.abs(a.top - b.top) < by

const sameAsStart = async (page: Page, start: Rect[]) =>
  (await boxRects(page)).map((r, i) => near(r, start[i]))

async function openShared(prst: string, name: string) {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), `genoffice-e2e-shared-${name}-`)))
  const docPath = join(dir, 'shared.docx')
  writeFileSync(docPath, await docxWithShared(prst))
  const original = await anchorsOf(docPath)
  expect(original).toHaveLength(4)
  const launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO, openFile: docPath })
  const page = await waitForPageWithUrl(launched.app, '://docs/')
  await expect(page.locator('.doc-page .doc-textbox')).toHaveCount(3, { timeout: 30_000 })
  await expect(page.locator(PICTURE)).toHaveCount(1)
  return { dir, docPath, original, launched, app: launched.app, page }
}

test('Shift+click picks two of three drawings of a paragraph and Align Top moves only what it has to', async () => {
  test.setTimeout(180_000)
  const { dir, docPath, original, launched, app, page } = await openShared('rect', 'align')
  try {
    const start = await boxRects(page)
    await pickDrawings(page, [0, 1])
    // each selected drawing has a frame of its own; the third has none
    expect(
      await page.evaluate(() =>
        Array.from(document.querySelectorAll('.doc-page .doc-textbox')).map((el) =>
          el.classList.contains('doc-box-selected'),
        ),
      ),
    ).toEqual([true, true, false])
    // drawings of one paragraph are not nodes of their own: Group is not offered
    await page.locator('.ribbon-tab', { hasText: /^Layout$/ }).click()
    await expect(page.locator('.rb-big:not(.rb-group-fold)', { hasText: /^Group$/ })).toBeDisabled()
    await page.screenshot({ path: test.info().outputPath('two-selected.png') })

    await alignEachOther(page, 'Align Top')
    await expect
      .poll(async () => Math.abs((await boxRects(page))[1].top - start[0].top))
      .toBeLessThan(1)
    const topped = await boxRects(page)
    expect(near(topped[0], start[0])).toBe(true)
    expect(Math.abs(topped[1].left - start[1].left)).toBeLessThan(1)
    expect(near(topped[2], start[2])).toBe(true)
    await expect(page.locator('.doc-page .doc-box-selected')).toHaveCount(2)
    await page.screenshot({ path: test.info().outputPath('aligned-top.png') })

    // one undo takes the alignment back
    await undo(app)
    await expect.poll(() => sameAsStart(page, start)).toEqual([true, true, true])

    await pickDrawings(page, [0, 1])
    await alignEachOther(page, 'Align Top')
    await expect
      .poll(async () => Math.abs((await boxRects(page))[1].top - start[0].top))
      .toBeLessThan(1)
    await saveFromMenu(app)
    await expect
      .poll(
        async () => {
          const saved = await anchorsOf(docPath)
          return [
            saved.length,
            saved[0] === original[0],
            offsetsOf(saved[1] ?? ''),
            saved[2] === original[2],
            saved[3] === original[3],
          ]
        },
        { timeout: 30_000 },
      )
      .toEqual([4, true, [260, 30], true, true])
  } finally {
    await closeAndSaveVideo(launched, VIDEO)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('Distribute spreads all three drawings of a paragraph and saves the one that moved', async () => {
  test.setTimeout(180_000)
  const { dir, docPath, original, launched, app, page } = await openShared('rect', 'distribute')
  try {
    const start = await boxRects(page)
    const zoom = await zoomOf(page)
    await pickDrawings(page, [0, 1, 2])
    // left to right they stand first, third, second: the third goes midway between the other two
    await alignEachOther(page, 'Distribute Horizontally')
    const gaps = async () => {
      const [a, b, c] = await boxRects(page)
      return Math.abs(c.left - (a.left + a.width) - (b.left - (c.left + c.width)))
    }
    await expect.poll(gaps).toBeLessThan(1)
    const spread = await boxRects(page)
    expect(near(spread[0], start[0])).toBe(true)
    expect(near(spread[1], start[1])).toBe(true)
    expect(Math.abs(spread[2].top - start[2].top)).toBeLessThan(1)
    expect(Math.abs(spread[2].left - start[2].left)).toBeGreaterThan(5 * zoom)
    await page.screenshot({ path: test.info().outputPath('distributed.png') })

    await undo(app)
    await expect.poll(() => sameAsStart(page, start)).toEqual([true, true, true])

    await pickDrawings(page, [0, 1, 2])
    await alignEachOther(page, 'Distribute Horizontally')
    await expect.poll(gaps).toBeLessThan(1)
    await saveFromMenu(app)
    await expect
      .poll(
        async () => {
          const saved = await anchorsOf(docPath)
          return [
            saved.length,
            saved[0] === original[0],
            saved[1] === original[1],
            offsetsOf(saved[2] ?? ''),
            saved[3] === original[3],
          ]
        },
        { timeout: 30_000 },
      )
      .toEqual([4, true, true, [160, 260], true])
  } finally {
    await closeAndSaveVideo(launched, VIDEO)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('a drag on a picture takes along the one drawing of a paragraph selected with it', async () => {
  test.setTimeout(180_000)
  const { dir, docPath, original, launched, app, page } = await openShared('rect', 'picture')
  try {
    const start = await boxRects(page)
    const [pictureStart] = await rects(page, PICTURE)
    const select = async () => {
      await pickDrawings(page, [2])
      await page.locator(PICTURE).click({ modifiers: ['Shift'] })
      await expect(page.locator('.doc-page .doc-multi-selected')).toHaveCount(1)
      await expect(page.locator('.doc-page .doc-box-selected')).toHaveCount(1)
    }
    const drag = async () => {
      const [grab] = await rects(page, PICTURE)
      await page.mouse.move(grab.left + grab.width / 2, grab.top + grab.height / 2)
      await page.mouse.down()
      await page.mouse.move(grab.left + grab.width / 2 + 60, grab.top + grab.height / 2, {
        steps: 6,
      })
      await page.mouse.up()
    }
    const movedTogether = async () => {
      const now = await boxRects(page)
      const [picture] = await rects(page, PICTURE)
      const by = picture.left - pictureStart.left
      return (
        Math.abs(by) > 20 &&
        Math.abs(now[2].left - start[2].left - by) <= 2 &&
        Math.abs(now[2].top - start[2].top - (picture.top - pictureStart.top)) <= 2 &&
        near(now[0], start[0]) &&
        near(now[1], start[1])
      )
    }
    await select()
    await drag()
    await expect.poll(movedTogether).toBe(true)
    // both are still selected after the drop
    await expect(page.locator('.doc-page .doc-box-selected')).toHaveCount(1)
    await page.screenshot({ path: test.info().outputPath('dragged-with-picture.png') })

    // one undo takes both back
    await undo(app)
    await expect.poll(() => sameAsStart(page, start)).toEqual([true, true, true])
    await expect.poll(async () => near((await rects(page, PICTURE))[0], pictureStart)).toBe(true)

    await select()
    await drag()
    await expect.poll(movedTogether).toBe(true)
    await saveFromMenu(app)
    await expect
      .poll(
        async () => {
          const saved = await anchorsOf(docPath)
          const [x] = offsetsOf(saved[2] ?? '')
          return [
            saved.length,
            saved[0] === original[0],
            saved[1] === original[1],
            x > 170,
            saved[3] === original[3],
          ]
        },
        { timeout: 30_000 },
      )
      .toEqual([4, true, true, true, false])
  } finally {
    await closeAndSaveVideo(launched, VIDEO)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('a drag on one of two selected shapes of a paragraph moves both and leaves the third', async () => {
  test.setTimeout(180_000)
  // a preset shape other than a rectangle is grabbed by its body
  const { dir, docPath, original, launched, app, page } = await openShared('ellipse', 'body')
  try {
    const start = await boxRects(page)
    const zoom = await zoomOf(page)
    const drag = async () => {
      const grab = (await boxRects(page))[1]
      await page.mouse.move(grab.left + grab.width / 2, grab.top + grab.height / 2)
      await page.mouse.down()
      await page.mouse.move(grab.left + grab.width / 2 + 50, grab.top + grab.height / 2 + 30, {
        steps: 6,
      })
      await page.mouse.up()
    }
    const movedTogether = async () => {
      const now = await boxRects(page)
      return [0, 1]
        .map(
          (i) =>
            Math.abs(now[i].left - start[i].left - 50) <= 2 &&
            Math.abs(now[i].top - start[i].top - 30) <= 2,
        )
        .concat(near(now[2], start[2]))
    }
    await pickDrawings(page, [0, 1])
    await drag()
    await expect.poll(movedTogether).toEqual([true, true, true])
    await expect(page.locator('.doc-page .doc-box-selected')).toHaveCount(2)
    await page.screenshot({ path: test.info().outputPath('dragged-two.png') })

    await undo(app)
    await expect.poll(() => sameAsStart(page, start)).toEqual([true, true, true])

    await pickDrawings(page, [0, 1])
    await drag()
    await expect.poll(movedTogether).toEqual([true, true, true])
    await saveFromMenu(app)
    const by = [50 / zoom, 30 / zoom]
    await expect
      .poll(
        async () => {
          const saved = await anchorsOf(docPath)
          const close = (anchor: string, x: number, y: number) => {
            const [ax, ay] = offsetsOf(anchor)
            return Math.abs(ax - x - by[0]) <= 2 && Math.abs(ay - y - by[1]) <= 2
          }
          return [
            saved.length,
            close(saved[0] ?? '', 40, 30),
            close(saved[1] ?? '', 260, 120),
            saved[2] === original[2],
            saved[3] === original[3],
          ]
        },
        { timeout: 30_000 },
      )
      .toEqual([4, true, true, true, true])
  } finally {
    await closeAndSaveVideo(launched, VIDEO)
    rmSync(dir, { recursive: true, force: true })
  }
})
