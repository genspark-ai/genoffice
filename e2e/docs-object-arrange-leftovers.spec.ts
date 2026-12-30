/**
 * Arrange on objects it used to pass over: Bring Forward / Send Backward
 * carry a shape or a picture block past ranks spaced the way Word writes
 * them, Align moves one drawing of a paragraph that anchors several, leaving
 * the others where they are, and Auto Crop trims a picture the file already
 * crops inside the part it shows, and one drawn from an SVG part by a crop
 * that leaves the part alone. Each is driven from the UI and checked in the
 * saved file.
 */
import { test, expect, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { crc32, deflateSync } from 'node:zlib'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, reveal } from './helpers'
import {
  boxRects,
  docxWith,
  para,
  pictureRun,
  rects,
  saveFromMenu,
  shapeParagraph,
} from './docs-objects-fixture'

const VIDEO = 'docs-object-arrange-leftovers'
const BASE_RANK = 251658240
const EMU_PER_PX = 9525

const documentXml = async (file: string): Promise<string> => {
  const zip = await JSZip.loadAsync(readFileSync(file))
  return (await zip.file('word/document.xml')?.async('string')) ?? ''
}

const ranked = (xml: string, rank: number) =>
  xml.replace(/relativeHeight="\d+"/, `relativeHeight="${BASE_RANK + rank}"`)

const ranksIn = (xml: string): number[] =>
  Array.from(xml.matchAll(/relativeHeight="(\d+)"/g), (m) => Number(m[1]) - BASE_RANK)

const control = (page: Page, tip: string) =>
  page.locator(`[data-ribbon-body] button[data-tip="${tip}"]`)

/**
 * Selects an object and runs one item of a dropdown of its tab. A save reads
 * the file back some time after the file is written, which lets go of the
 * object and closes an open dropdown, so the steps up to the item are taken
 * again until the item has been pressed; the item itself is pressed once.
 */
async function pickOn(page: Page, select: () => Promise<void>, tabName: string, tip: string) {
  const panel = page.locator('[data-ribbon-body] [data-rb-panel]')
  const item = panel.locator('button', { hasText: new RegExp(`^${tip}$`) })
  await expect(async () => {
    if (!(await item.isVisible())) {
      await select()
      await expect(page.locator('.ribbon-tab.active')).toHaveText(tabName, { timeout: 3_000 })
      await (await reveal(control(page, tip))).click({ timeout: 3_000 })
    }
    await item.click({ timeout: 3_000 })
  }).toPass({ timeout: 60_000 })
  await expect(panel).toHaveCount(0)
}

test('Bring Forward and Send Backward carry a shape and a picture block past ranks 1024 apart', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-arrange-rank-')))
  const docPath = join(dir, 'ranks.docx')
  writeFileSync(
    docPath,
    await docxWith(
      para('First') +
        ranked(shapeParagraph(1, 40, 30, 120, 60), 1024) +
        para('Second') +
        ranked(shapeParagraph(2, 260, 20, 120, 60), 2048) +
        para('Third') +
        ranked(`<w:p>${pictureRun(3, 30, 20, 90, 70)}</w:p>`, 3072) +
        ['Fourth', 'Fifth', 'Sixth', 'Last'].map(para).join(''),
    ),
  )
  const launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO, openFile: docPath })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    const boxes = page.locator('.doc-page .doc-textbox')
    await expect(boxes).toHaveCount(2, { timeout: 30_000 })
    const shape = () => boxes.nth(0).click({ position: { x: 3, y: 3 }, timeout: 3_000 })

    // one step is past the nearest object above, not one rank
    await pickOn(page, shape, 'Shape Format', 'Bring Forward')
    await saveFromMenu(app)
    await expect
      .poll(async () => ranksIn(await documentXml(docPath)), { timeout: 30_000 })
      .toEqual([2049, 2048, 3072])

    await pickOn(page, shape, 'Shape Format', 'Bring Forward')
    await saveFromMenu(app)
    await expect
      .poll(async () => ranksIn(await documentXml(docPath)), { timeout: 30_000 })
      .toEqual([3073, 2048, 3072])

    const picture = () => page.locator('.doc-page .doc-img-wrap').click({ timeout: 3_000 })
    await pickOn(page, picture, 'Picture Format', 'Send Backward')
    await saveFromMenu(app)
    await expect
      .poll(async () => ranksIn(await documentXml(docPath)), { timeout: 30_000 })
      .toEqual([3073, 2048, 2047])
    await page.screenshot({ path: test.info().outputPath('restacked.png') })
  } finally {
    await closeAndSaveVideo(launched, VIDEO)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('Align moves one drawing of a paragraph that anchors two, on the page and in the file', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-arrange-own-')))
  const docPath = join(dir, 'pair.docx')
  // a preset shape other than a rectangle: its body is pressed to pick it among the drawings of its paragraph
  const run = (xml: string) =>
    xml.slice('<w:p>'.length, -'</w:p>'.length).replace('prst="rect"', 'prst="ellipse"')
  writeFileSync(
    docPath,
    await docxWith(
      para('First') +
        `<w:p>${run(shapeParagraph(1, 40, 30, 120, 60))}${run(shapeParagraph(2, 260, 120, 80, 90))}</w:p>` +
        ['Second', 'Third', 'Fourth', 'Fifth', 'Sixth', 'Seventh', 'Last'].map(para).join(''),
    ),
  )
  const zoomOf = (page: Page) =>
    page.evaluate(() => {
      const el = document.querySelector('.doc-zoom')
      return el ? parseFloat(getComputedStyle(el).zoom || '1') || 1 : 1
    })
  const offsetsIn = (xml: string): number[] =>
    Array.from(xml.matchAll(/<wp:posOffset>(-?\d+)<\/wp:posOffset>/g), (m) => Number(m[1]))
  // how far the drawing that stays is from the paper's left edge
  const stays = { fromPaper: 0 }
  let launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO, openFile: docPath })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    const boxes = page.locator('.doc-page .doc-textbox')
    await expect(boxes).toHaveCount(2, { timeout: 30_000 })
    const start = await boxRects(page)
    const zoom = await zoomOf(page)
    const [paper] = await rects(page, '.doc-page')

    await boxes.nth(1).click()
    await page.locator('.ribbon-tab', { hasText: /^Layout$/ }).click()
    const alignButton = page.locator('.rb-big:not(.rb-group-fold)', { hasText: /^Align$/ })
    await expect(alignButton).toBeEnabled()
    await (await reveal(alignButton)).click()
    // one object lines up against the page; with one there is nothing to line up against each other
    await expect(
      page.locator('.layout-menu button', { hasText: /^Align Selected Objects$/ }),
    ).toBeDisabled()
    await page.locator('.layout-menu button', { hasText: /^Align Left$/ }).click()
    await expect.poll(async () => Math.round((await boxRects(page))[1].left - paper.left)).toBe(0)
    const placed = await boxRects(page)
    stays.fromPaper = placed[0].left - paper.left
    // the other drawing of the paragraph stays, and so does the top of the one that moved
    expect(Math.abs(placed[0].left - start[0].left)).toBeLessThan(1)
    expect(Math.abs(placed[0].top - start[0].top)).toBeLessThan(1)
    expect(Math.abs(placed[1].top - start[1].top)).toBeLessThan(1)
    await page.screenshot({ path: test.info().outputPath('aligned-left.png') })

    await saveFromMenu(app)
    const moved = ((placed[1].left - start[1].left) / zoom) * EMU_PER_PX
    await expect
      .poll(
        async () => {
          const [x1, y1, x2, y2] = offsetsIn(await documentXml(docPath))
          return [x1, y1, Math.abs(x2 - (260 * EMU_PER_PX + moved)) <= 2 * EMU_PER_PX, y2]
        },
        { timeout: 30_000 },
      )
      .toEqual([40 * EMU_PER_PX, 30 * EMU_PER_PX, true, 120 * EMU_PER_PX])
  } finally {
    await closeAndSaveVideo(launched, VIDEO)
  }

  launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO, openFile: docPath })
  try {
    const page = await waitForPageWithUrl(launched.app, '://docs/')
    await expect(page.locator('.doc-page .doc-textbox')).toHaveCount(2, { timeout: 30_000 })
    const [paper] = await rects(page, '.doc-page')
    await expect
      .poll(async () => {
        const again = await boxRects(page)
        return again.length === 2 && Math.abs(again[1].left - paper.left) < 1.5
      })
      .toBe(true)
    const again = await boxRects(page)
    expect(Math.abs(again[0].left - paper.left - stays.fromPaper)).toBeLessThan(1.5)
  } finally {
    await closeAndSaveVideo(launched, VIDEO)
    rmSync(dir, { recursive: true, force: true })
  }
})

type Rgb = [number, number, number]

/** a white PNG of w x h with the boxes painted on it in their colours */
function paintedPng(
  w: number,
  h: number,
  boxes: Array<{ x: number; y: number; w: number; h: number; rgb: Rgb }>,
): Buffer {
  const raw = Buffer.alloc((w * 4 + 1) * h)
  for (let y = 0; y < h; y++) {
    for (let x = 0; x < w; x++) {
      const hit = boxes.find((b) => x >= b.x && x < b.x + b.w && y >= b.y && y < b.y + b.h)
      raw.set([...(hit?.rgb ?? [255, 255, 255]), 255], y * (w * 4 + 1) + 1 + x * 4)
    }
  }
  const chunk = (type: string, data: Buffer) => {
    const body = Buffer.concat([Buffer.from(type, 'ascii'), data])
    const out = Buffer.alloc(body.length + 8)
    out.writeUInt32BE(data.length, 0)
    body.copy(out, 4)
    out.writeUInt32BE(crc32(body), body.length + 4)
    return out
  }
  const head = Buffer.alloc(13)
  head.writeUInt32BE(w, 0)
  head.writeUInt32BE(h, 4)
  head.set([8, 6, 0, 0, 0], 8)
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', head),
    chunk('IDAT', deflateSync(raw)),
    chunk('IEND', Buffer.alloc(0)),
  ])
}

test('Auto Crop trims a picture the file already crops inside the part the crop shows', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-arrange-crop-')))
  const docPath = join(dir, 'cropped.docx')
  const emu = (px: number) => px * EMU_PER_PX
  // the file shows the middle half of an 80 x 30 picture at 200 x 150
  const picture =
    `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="${emu(200)}" cy="${emu(150)}"/><wp:docPr id="1" name="Picture 1"/>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Picture 1"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="rIdImg"/><a:srcRect l="25000" r="25000"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(200)}" cy="${emu(150)}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
    `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
  const zip = await JSZip.loadAsync(await docxWith(para('One') + picture + para('Last')))
  // a green strip the crop hides, and a red box on white inside what it shows
  zip.file(
    'word/media/image1.png',
    paintedPng(80, 30, [
      { x: 0, y: 0, w: 10, h: 30, rgb: [0, 160, 0] },
      { x: 30, y: 5, w: 20, h: 15, rgb: [200, 0, 0] },
    ]),
  )
  writeFileSync(docPath, await zip.generateAsync({ type: 'nodebuffer' }))
  const launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO, openFile: docPath })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    const img = page
      .locator('.doc-page[contenteditable="true"] img:not(.ProseMirror-separator)')
      .first()
    await expect(img).toBeVisible({ timeout: 30_000 })
    await img.click({ button: 'right' })
    const item = page.locator('.ctx-menu .ctx-item', { hasText: /^Auto Crop$/ })
    await expect(item).toBeEnabled()
    await item.click()
    // the red box alone is left, at the scale the crop showed it
    await expect
      .poll(async () => {
        const box = await img.boundingBox().catch(() => null)
        return box ? [Math.round(box.width), Math.round(box.height)] : null
      })
      .toEqual([100, 75])
    await page.screenshot({ path: test.info().outputPath('auto-cropped.png') })

    await saveFromMenu(app)
    await expect
      .poll(
        async () => {
          const saved = await JSZip.loadAsync(readFileSync(docPath))
          const xml = (await saved.file('word/document.xml')?.async('string')) ?? ''
          const media = Object.keys(saved.files).filter((f) => /^word\/media\/.+\.png$/.test(f))
          const sizes = await Promise.all(
            media.map(async (f) => {
              const bytes = await saved.file(f)!.async('nodebuffer')
              return `${bytes.readUInt32BE(16)}x${bytes.readUInt32BE(20)}`
            }),
          )
          return [
            sizes.includes('20x15'),
            /<a:srcRect\b[^>]*\b[lr]="25000"/.test(xml),
            /<wp:extent cx="952500" cy="714375"\/>/.test(xml),
          ]
        },
        { timeout: 30_000 },
      )
      .toEqual([true, false, true])
  } finally {
    await closeAndSaveVideo(launched, VIDEO)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('Auto Crop on a picture drawn from an SVG part writes the crop and leaves both parts as they were', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-arrange-svg-crop-')))
  const docPath = join(dir, 'vector.docx')
  const emu = (px: number) => px * EMU_PER_PX
  // an 80 x 30 picture shown at 160 x 60: a red box on white, as a bitmap and as the SVG it names
  const svg =
    '<svg xmlns="http://www.w3.org/2000/svg" width="80" height="30" viewBox="0 0 80 30">' +
    '<rect width="80" height="30" fill="#fff"/><rect x="30" y="5" width="20" height="15" fill="#c80000"/></svg>'
  const picture =
    `<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
    `<wp:extent cx="${emu(160)}" cy="${emu(60)}"/><wp:docPr id="1" name="Graphic 1"/>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Graphic 1"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="rIdImg"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">` +
    `<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rIdSvg"/>` +
    `</a:ext></a:extLst></a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(160)}" cy="${emu(60)}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
    `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
  const zip = await JSZip.loadAsync(await docxWith(para('One') + picture + para('Last')))
  const bitmap = paintedPng(80, 30, [{ x: 30, y: 5, w: 20, h: 15, rgb: [200, 0, 0] }])
  zip.file('word/media/image1.png', bitmap)
  zip.file('word/media/image2.svg', svg)
  const extend = async (part: string, close: string, add: string) =>
    zip.file(part, (await zip.file(part)!.async('string')).replace(close, add + close))
  await extend(
    'word/_rels/document.xml.rels',
    '</Relationships>',
    '<Relationship Id="rIdSvg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image2.svg"/>',
  )
  await extend(
    '[Content_Types].xml',
    '</Types>',
    '<Default Extension="svg" ContentType="image/svg+xml"/>',
  )
  writeFileSync(docPath, await zip.generateAsync({ type: 'nodebuffer' }))
  const launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO, openFile: docPath })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    const img = page
      .locator('.doc-page[contenteditable="true"] img:not(.ProseMirror-separator)')
      .first()
    await expect(img).toBeVisible({ timeout: 30_000 })
    await expect(img).toHaveAttribute('src', /^data:image\/svg\+xml/)
    await img.click({ button: 'right' })
    const item = page.locator('.ctx-menu .ctx-item', { hasText: /^Auto Crop$/ })
    await expect(item).toBeEnabled()
    await item.click()
    // a window on the red box at the scale it was shown, over the same SVG
    const shown = async () => {
      const box = await img.boundingBox().catch(() => null)
      return box ? [Math.round(box.width), Math.round(box.height)] : null
    }
    const window = /object-view-box: inset\(16\.667% 37\.5% 33\.333%\)/
    await expect.poll(shown).toEqual([40, 30])
    await expect(img).toHaveAttribute('style', window)
    await expect(img).toHaveAttribute('src', /^data:image\/svg\+xml/)
    await page.screenshot({ path: test.info().outputPath('auto-cropped-vector.png') })

    await saveFromMenu(app)
    await expect
      .poll(
        async () => {
          const saved = await JSZip.loadAsync(readFileSync(docPath))
          const xml = (await saved.file('word/document.xml')?.async('string')) ?? ''
          const media = Object.keys(saved.files).filter((f) => /^word\/media\/.+/.test(f))
          return {
            media: media.sort(),
            bitmap: (await saved.file('word/media/image1.png')?.async('nodebuffer'))?.equals(
              bitmap,
            ),
            svg: await saved.file('word/media/image2.svg')?.async('string'),
            crop: /<\/a:blip>(<a:srcRect [^>]*\/>)<a:stretch>/.exec(xml)?.[1],
            extent: /<wp:extent cx="(\d+)" cy="(\d+)"\/>/.exec(xml)?.slice(1, 3).map(Number),
            svgBlip: /<asvg:svgBlip [^>]*r:embed="rIdSvg"/.test(xml),
          }
        },
        { timeout: 30_000 },
      )
      .toEqual({
        media: ['word/media/image1.png', 'word/media/image2.svg'],
        bitmap: true,
        svg,
        crop: '<a:srcRect l="37500" t="16667" r="37500" b="33333"/>',
        extent: [emu(40), emu(30)],
        svgBlip: true,
      })
    // the file read back shows the same window
    await expect.poll(shown).toEqual([40, 30])
    await expect(img).toHaveAttribute('style', window)
  } finally {
    await closeAndSaveVideo(launched, VIDEO)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('a press on the border of a plain rectangle picks it among the drawings of its paragraph', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-arrange-border-')))
  const docPath = join(dir, 'rectangles.docx')
  const run = (xml: string) => xml.slice('<w:p>'.length, -'</w:p>'.length)
  writeFileSync(
    docPath,
    await docxWith(
      para('First') +
        `<w:p>${run(shapeParagraph(1, 40, 30, 120, 60))}${run(shapeParagraph(2, 260, 120, 80, 90))}</w:p>` +
        ['Second', 'Third', 'Fourth', 'Fifth', 'Sixth', 'Seventh', 'Last'].map(para).join(''),
    ),
  )
  const offsetsIn = (xml: string): number[] =>
    Array.from(xml.matchAll(/<wp:posOffset>(-?\d+)<\/wp:posOffset>/g), (m) => Number(m[1]))
  const launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO, openFile: docPath })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    const boxes = page.locator('.doc-page .doc-textbox')
    await expect(boxes).toHaveCount(2, { timeout: 30_000 })
    const start = await boxRects(page)
    const [paper] = await rects(page, '.doc-page')

    // the left edge of the second rectangle
    await boxes.nth(1).click({ position: { x: 1, y: 40 } })
    await page.locator('.ribbon-tab', { hasText: /^Layout$/ }).click()
    const alignButton = page.locator('.rb-big:not(.rb-group-fold)', { hasText: /^Align$/ })
    await expect(alignButton).toBeEnabled()
    await (await reveal(alignButton)).click()
    await page.locator('.layout-menu button', { hasText: /^Align Left$/ }).click()
    await expect.poll(async () => Math.round((await boxRects(page))[1].left - paper.left)).toBe(0)
    const placed = await boxRects(page)
    expect(Math.abs(placed[0].left - start[0].left)).toBeLessThan(1)
    expect(Math.abs(placed[0].top - start[0].top)).toBeLessThan(1)
    expect(Math.abs(placed[1].top - start[1].top)).toBeLessThan(1)
    await page.screenshot({ path: test.info().outputPath('border-picked.png') })

    await saveFromMenu(app)
    await expect
      .poll(
        async () => {
          const [x1, y1, x2, y2] = offsetsIn(await documentXml(docPath))
          return [x1, y1, x2 < 0, y2]
        },
        { timeout: 30_000 },
      )
      .toEqual([40 * EMU_PER_PX, 30 * EMU_PER_PX, true, 120 * EMU_PER_PX])
  } finally {
    await closeAndSaveVideo(launched, VIDEO)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('a stacking step exchanges ranks with its neighbour when the rank past it is taken', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-arrange-swap-')))
  const docPath = join(dir, 'adjacent.docx')
  writeFileSync(
    docPath,
    await docxWith(
      para('First') +
        ranked(shapeParagraph(1, 40, 30, 120, 60), 1024) +
        para('Second') +
        ranked(shapeParagraph(2, 260, 20, 120, 60), 1026) +
        para('Third') +
        ranked(`<w:p>${pictureRun(3, 30, 20, 90, 70)}</w:p>`, 1025) +
        ['Fourth', 'Fifth', 'Sixth', 'Last'].map(para).join(''),
    ),
  )
  const launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO, openFile: docPath })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    const boxes = page.locator('.doc-page .doc-textbox')
    await expect(boxes).toHaveCount(2, { timeout: 30_000 })
    const shape = (n: number) => () =>
      boxes.nth(n).click({ position: { x: 3, y: 3 }, timeout: 3_000 })

    // the picture is next above and the other shape holds the rank past it
    await pickOn(page, shape(0), 'Shape Format', 'Bring Forward')
    await saveFromMenu(app)
    await expect
      .poll(async () => ranksIn(await documentXml(docPath)), { timeout: 30_000 })
      .toEqual([1025, 1026, 1024])

    // on the file as read back: the first shape is next below, the picture past it
    await pickOn(page, shape(1), 'Shape Format', 'Send Backward')
    await saveFromMenu(app)
    await expect
      .poll(async () => ranksIn(await documentXml(docPath)), { timeout: 30_000 })
      .toEqual([1026, 1025, 1024])
    // the picture that gave up its rank still has the text wrapped around it
    expect(await documentXml(docPath)).toContain('<wp:wrapSquare')
  } finally {
    await closeAndSaveVideo(launched, VIDEO)
    rmSync(dir, { recursive: true, force: true })
  }
})
