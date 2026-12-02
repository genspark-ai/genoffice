/**
 * A picture in a line of text is drawn as its file crops it: the part
 * a:srcRect keeps fills the extent, a negative side leaves its share of the
 * extent empty, and the extent itself stays what the file says. The drawing
 * saves as it was, the print preview draws the same, and Auto Crop works
 * inside the part the crop shows.
 */
import { test, expect, type Locator, type Page } from '@playwright/test'
import JSZip from 'jszip'
import { mkdtempSync, readFileSync, realpathSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { crc32, deflateSync } from 'node:zlib'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from './helpers'
import { docxWith, para, saveFromMenu } from './docs-objects-fixture'

const VIDEO = 'docs-inline-picture-file-crop'
const EMU_PER_PX = 9525
const emu = (px: number) => px * EMU_PER_PX

type Rgb = [number, number, number]
const GREEN: Rgb = [0, 160, 0]
const RED: Rgb = [200, 0, 0]
const WHITE: Rgb = [255, 255, 255]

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
      raw.set([...(hit?.rgb ?? WHITE), 255], y * (w * 4 + 1) + 1 + x * 4)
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

/** an 80 x 30 picture: a green strip down its left edge, a red box on white further in */
const BITMAP = paintedPng(80, 30, [
  { x: 0, y: 0, w: 10, h: 30, rgb: GREEN },
  { x: 30, y: 5, w: 20, h: 15, rgb: RED },
])

/** the drawing of a 200 x 150 in-line picture with the given a:srcRect */
const drawing = (id: number, srcRect: string) =>
  `<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">` +
  `<wp:extent cx="${emu(200)}" cy="${emu(150)}"/><wp:docPr id="${id}" name="Picture ${id}"/>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
  `<pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="Picture ${id}"/><pic:cNvPicPr/></pic:nvPicPr>` +
  `<pic:blipFill><a:blip r:embed="rIdImg"/>${srcRect}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
  `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(200)}" cy="${emu(150)}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
  `</a:graphicData></a:graphic></wp:inline></w:drawing>`

const amongText = (label: string, picture: string) =>
  `<w:p><w:r><w:t xml:space="preserve">${label} </w:t></w:r><w:r>${picture}</w:r>` +
  `<w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>`

// the middle half of the bitmap: the green strip is cut away
const CROPPED = drawing(1, '<a:srcRect l="25000" r="25000"/>')
// a quarter of the bitmap's width added on the left: the first fifth of the extent stays empty
const OUTCROPPED = drawing(2, '<a:srcRect l="-25000"/>')

async function fixture(body: string): Promise<Buffer> {
  const zip = await JSZip.loadAsync(await docxWith(body))
  zip.file('word/media/image1.png', BITMAP)
  return zip.generateAsync({ type: 'nodebuffer' })
}

/** the colours the screen shows at points of an element, given in its own px */
async function coloursAt(page: Page, el: Locator, points: Array<[number, number]>): Promise<Rgb[]> {
  await el.scrollIntoViewIfNeeded()
  const box = (await el.boundingBox())!
  const shot = await page.screenshot({ clip: box })
  return page.evaluate(
    async ([png, points, width]) => {
      const image = new Image()
      image.src = `data:image/png;base64,${png}`
      await image.decode()
      const canvas = document.createElement('canvas')
      canvas.width = image.naturalWidth
      canvas.height = image.naturalHeight
      const context = canvas.getContext('2d')!
      context.drawImage(image, 0, 0)
      const scale = image.naturalWidth / width
      return points.map(([x, y]) => {
        const { data } = context.getImageData(Math.round(x * scale), Math.round(y * scale), 1, 1)
        return [data[0], data[1], data[2]] as [number, number, number]
      })
    },
    [shot.toString('base64'), points, box.width] as const,
  )
}

const near = (colour: Rgb, wanted: Rgb) => colour.every((v, i) => Math.abs(v - wanted[i]) <= 40)

const sizeOf = async (el: Locator) => {
  const box = await el.boundingBox().catch(() => null)
  return box ? [Math.round(box.width), Math.round(box.height)] : null
}

const viewBoxOf = (el: Locator) =>
  el.evaluate((node) => getComputedStyle(node).getPropertyValue('object-view-box'))

test('a picture in a line of text shows the part its file crops it to and saves as it was', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-inline-crop-')))
  const docPath = join(dir, 'cropped.docx')
  writeFileSync(
    docPath,
    await fixture(para('One') + amongText('In', CROPPED) + amongText('Out', OUTCROPPED)),
  )
  const launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO, openFile: docPath })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    const imgs = page.locator('.doc-page[contenteditable="true"] img.doc-inline-img')
    await expect(imgs).toHaveCount(2, { timeout: 30_000 })
    const [cropped, outcropped] = [imgs.nth(0), imgs.nth(1)]
    await expect(cropped).toBeVisible()

    // the extent is the file's; the kept half fills it, so the red box is twice as wide
    await expect.poll(() => sizeOf(cropped)).toEqual([200, 150])
    expect(await viewBoxOf(cropped)).toBe('inset(0% 25%)')
    await expect
      .poll(async () => {
        const [edge, box, right] = await coloursAt(page, cropped, [
          [8, 75],
          [100, 60],
          [190, 75],
        ])
        return [near(edge, WHITE), near(box, RED), near(right, WHITE)]
      })
      .toEqual([true, true, true])

    // a negative side: nothing on the first fifth, then the whole bitmap from its green strip on
    await expect.poll(() => sizeOf(outcropped)).toEqual([200, 150])
    await expect
      .poll(async () => {
        const [empty, strip, box] = await coloursAt(page, outcropped, [
          [20, 75],
          [50, 75],
          [136, 60],
        ])
        return [near(empty, WHITE), near(strip, GREEN), near(box, RED)]
      })
      .toEqual([true, true, true])
    await page.screenshot({ path: test.info().outputPath('cropped-in-line.png') })

    // the print preview draws the same
    await page.evaluate(() =>
      (window as unknown as { __openPagePreview(): void }).__openPagePreview(),
    )
    const printed = page.locator('.pv-page img.doc-inline-img')
    await expect(printed).toHaveCount(2, { timeout: 30_000 })
    expect(await viewBoxOf(printed.nth(0))).toBe('inset(0% 25%)')
    expect(await viewBoxOf(printed.nth(1))).toBe('inset(0% 0% 0% -25%)')
    await page.keyboard.press('Escape')
    await expect(printed).toHaveCount(0)

    // an edit elsewhere and a save: both drawings are written as the file had them
    await page.locator('.doc-page p', { hasText: 'One' }).first().click()
    await page.keyboard.press('End')
    await page.keyboard.type(' more')
    await saveFromMenu(app)
    await expect
      .poll(
        async () => {
          const saved = await JSZip.loadAsync(readFileSync(docPath))
          const xml = (await saved.file('word/document.xml')?.async('string')) ?? ''
          return [xml.includes('One more'), xml.includes(CROPPED), xml.includes(OUTCROPPED)]
        },
        { timeout: 30_000 },
      )
      .toEqual([true, true, true])
  } finally {
    await closeAndSaveVideo(launched, VIDEO)
    rmSync(dir, { recursive: true, force: true })
  }
})

test('Auto Crop trims a cropped picture in a line of text inside the part the crop shows', async () => {
  test.setTimeout(180_000)
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'genoffice-e2e-inline-auto-crop-')))
  const docPath = join(dir, 'cropped.docx')
  writeFileSync(docPath, await fixture(para('One') + amongText('In', CROPPED) + para('Last')))
  const launched = await launchShell({ onboardingSeen: true, videoDir: VIDEO, openFile: docPath })
  try {
    const { app } = launched
    const page = await waitForPageWithUrl(app, '://docs/')
    const img = page.locator('.doc-page[contenteditable="true"] img.doc-inline-img').first()
    await expect(img).toBeVisible({ timeout: 30_000 })
    await expect.poll(() => sizeOf(img)).toEqual([200, 150])
    await img.click({ button: 'right' })
    const item = page.locator('.ctx-menu .ctx-item', { hasText: /^Auto Crop$/ })
    await expect(item).toBeEnabled()
    await item.click()
    // the red box alone is left, at the scale the crop showed it, and nothing crops it any more
    await expect.poll(() => sizeOf(img)).toEqual([100, 75])
    expect(await viewBoxOf(img)).toBe('none')
    await expect
      .poll(async () => {
        const colours = await coloursAt(page, img, [
          [5, 5],
          [50, 37],
          [95, 70],
        ])
        return colours.map((colour) => near(colour, RED))
      })
      .toEqual([true, true, true])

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
