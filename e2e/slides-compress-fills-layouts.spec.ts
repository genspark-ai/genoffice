import { test, expect } from '@playwright/test'
import { randomBytes } from 'node:crypto'
import { crc32, deflateSync } from 'node:zlib'
import { mkdtemp, readFile, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import {
  addElement,
  addPicture,
  createBlankPptx,
  ensurePageMaster,
  listMasterParts,
  openPptx,
  savePptx,
  setElementImageFill,
  setSlideBackgroundImage,
  solidPng,
} from '../packages/pptx-engine/src/index'
import { launchShell, waitForPageWithUrl, revealInGroup } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * Compress Pictures on the whole file reaches the picture that fills a shape and the
 * picture on a layout, as PowerPoint's "All pictures in this file" does, and one Undo
 * brings every part back as it was.
 */

const INCH = 914400
const pick = { timeout: 20_000 }
const LAYOUT_PIC =
  '<p:pic><p:nvPicPr><p:cNvPr id="90" name="Layout picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
  '<p:blipFill><a:blip r:embed="rIdPic"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
  `<p:spPr><a:xfrm><a:off x="0" y="${4 * INCH}"/><a:ext cx="${2 * INCH}" cy="${1.5 * INCH}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'

/** a 3 x 2.25 in picture, a 3 x 2.25 in ellipse another image fills, a 2 x 1.5 in picture on the first layout; each image 2000 x 1500 */
async function buildDeck(): Promise<{ bytes: Uint8Array; layout: string }> {
  const opened = await openPptx(await createBlankPptx())
  const frame = (x: number) => ({ x, y: INCH, cx: 3 * INCH, cy: 2.25 * INCH })
  const slide = opened.deck.slides[0]!
  const oval = addElement(slide, { kind: 'ellipse', offset: frame(4 * INCH) }).id
  expect(
    addPicture(opened, slide, {
      bytes: solidPng(2000, 1500, [200, 40, 40]),
      ext: 'png',
      offset: frame(0),
    }),
  ).not.toBeNull()
  expect(
    setElementImageFill(opened, slide, oval, {
      bytes: solidPng(2000, 1500, [40, 200, 40]),
      ext: 'png',
    }),
  ).not.toBeNull()
  const layout = listMasterParts(opened.archive).find((p) => p.kind === 'layout')!.partPath
  const zip = await JSZip.loadAsync(await savePptx(opened))
  const rels = layout.replace(/([^/]+)$/, '_rels/$1.rels')
  zip.file('ppt/media/image90.png', solidPng(2000, 1500, [40, 40, 200]))
  zip.file(
    layout,
    (await zip.file(layout)!.async('string')).replace('</p:spTree>', `${LAYOUT_PIC}</p:spTree>`),
  )
  zip.file(
    rels,
    (await zip.file(rels)!.async('string')).replace(
      '</Relationships>',
      '<Relationship Id="rIdPic" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image90.png"/></Relationships>',
    ),
  )
  return { bytes: await zip.generateAsync({ type: 'uint8array' }), layout }
}

/** the image parts of the saved file: bytes, and the pixel width a PNG states */
async function media(pptx: string): Promise<Array<{ bytes: string; width: number }>> {
  const zip = await JSZip.loadAsync(await readFile(pptx))
  const names = Object.keys(zip.files)
    .filter((n) => n.startsWith('ppt/media/') && !zip.files[n]!.dir)
    .sort()
  return Promise.all(
    names.map(async (n) => {
      const bytes = await zip.file(n)!.async('nodebuffer')
      return { bytes: bytes.toString('base64'), width: bytes.readUInt32BE(16) }
    }),
  )
}

test('Compress Pictures on the whole file resamples a picture fill and a layout picture, and one Undo restores them', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-compress-all-'))
  const pptx = join(dir, 'deck.pptx')
  const deck = await buildDeck()
  await writeFile(pptx, deck.bytes)
  const before = await media(pptx)
  expect(before.map((m) => m.width)).toEqual([2000, 2000, 2000])
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'slides-compress-fills-layouts',
    openFile: pptx,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://slides/')
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    const save = async () =>
      expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)

    // Email (96 ppi): 3 in and 2 in wide frames
    const done = await page.evaluate(() =>
      window.slidesApi.compressPictures({ slideIndex: 0, ppi: 96, deleteCropped: true }),
    )
    expect(done?.changed).toBe(3)
    expect(done?.reparsed).toBe(true)
    await save()
    const after = await media(pptx)
    expect(after.map((m) => m.width).sort((a, b) => a - b)).toEqual([192, 288, 288])
    // the layout still shows its picture: the part its relationship names is in the file
    const zip = await JSZip.loadAsync(await readFile(pptx))
    const rels = await zip.file(deck.layout.replace(/([^/]+)$/, '_rels/$1.rels'))!.async('string')
    const target = /Target="\.\.\/(media\/[^"]+)"/.exec(rels)?.[1]
    expect(target).toBeTruthy()
    expect((await zip.file(`ppt/${target}`)!.async('nodebuffer')).readUInt32BE(16)).toBe(192)

    // one step back, and every part is the one the file came with
    await page.evaluate(() => window.slidesApi.undo())
    await save()
    await expect.poll(() => media(pptx), pick).toEqual(before)
    await page.evaluate(() => window.slidesApi.redo())
    await save()
    expect((await media(pptx)).map((m) => m.width).sort((a, b) => a - b)).toEqual([192, 288, 288])
  } finally {
    launched.app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
    await rm(launched.userDataDir, { recursive: true, force: true }).catch(() => {})
  }
})

test('a selected shape offers Picture Format, and Selected pictures only compresses the picture that fills it', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-compress-fill-'))
  const pptx = join(dir, 'deck.pptx')
  await writeFile(pptx, (await buildDeck()).bytes)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'slides-compress-selected-fill',
    openFile: pptx,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://slides/')
    const canvas = page.locator('.stage-wrap canvas').first()
    await expect(canvas).toBeVisible({ timeout: 30_000 })
    // the ellipse: 4 in from the left, 1 in down, 3 x 2.25 in on a 13.33 x 7.5 in slide
    const box = (await canvas.boundingBox())!
    await page.mouse.click(box.x + (box.width * 5.5) / 13.333, box.y + (box.height * 2.125) / 7.5)
    const tab = page.locator('.ribbon-tab', { hasText: 'Picture Format' })
    await expect(tab).toBeVisible(pick)
    await expect(page.locator('.ribbon-tab', { hasText: 'Shape Format' })).toBeVisible(pick)
    await tab.click(pick)
    const control = page.locator('.ribbon-body button[aria-label="Picture Quality"]').first()
    const folded = page.locator(
      '.ribbon-body [data-ribbon-group="picAdjust"] > button.rb-group-fold',
    )
    await revealInGroup(control.first(), folded.first())
    await control.click(pick)
    await page.locator('.ribbon-body .rb-drop .rb-menu button').first().click(pick)
    const dialog = page.getByRole('dialog', { name: 'Compress Pictures' })
    await expect(dialog).toBeVisible(pick)
    await dialog.getByRole('button', { name: 'Picture Quality', exact: true }).click(pick)
    await dialog.getByRole('option', { name: 'Email (96 ppi)', exact: true }).click(pick)
    await dialog.getByLabel('Selected pictures only').check(pick)
    await dialog.getByRole('button', { name: 'OK' }).click(pick)
    await expect(dialog).toBeHidden(pick)
    await expect
      .poll(async () => {
        await page.evaluate(() => window.slidesApi.save())
        return (await media(pptx)).map((m) => m.width).sort((a, b) => a - b)
      }, pick)
      .toEqual([288, 2000, 2000])
  } finally {
    launched.app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
    await rm(launched.userDataDir, { recursive: true, force: true }).catch(() => {})
  }
})

/** an opaque RGB PNG of noise: it does not shrink the way a flat colour does */
function noisePng(w: number, h: number): Buffer {
  const chunk = (type: string, data: Buffer): Buffer => {
    const body = Buffer.concat([Buffer.from(type, 'latin1'), data])
    const out = Buffer.alloc(body.length + 8)
    out.writeUInt32BE(data.length, 0)
    body.copy(out, 4)
    out.writeUInt32BE(crc32(body), body.length + 4)
    return out
  }
  const ihdr = Buffer.alloc(13)
  ihdr.writeUInt32BE(w, 0)
  ihdr.writeUInt32BE(h, 4)
  ihdr[8] = 8
  ihdr[9] = 2
  const raw = randomBytes(h * (1 + w * 3))
  for (let y = 0; y < h; y++) raw[y * (1 + w * 3)] = 0
  return Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]),
    chunk('IHDR', ihdr),
    chunk('IDAT', deflateSync(raw)),
    chunk('IEND', Buffer.alloc(0)),
  ])
}

test('Compress Pictures runs in Slide Master view, takes the slide background, and rewrites an opaque PNG as a JPEG at On-screen', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-compress-master-'))
  const pptx = join(dir, 'deck.pptx')
  // a 3 x 2.25 in picture of 1200 x 900 noise over a 1600 x 900 background picture
  const opened = await openPptx(await createBlankPptx())
  const slide = opened.deck.slides[0]!
  expect(
    addPicture(opened, slide, {
      bytes: noisePng(1200, 900),
      ext: 'png',
      offset: { x: INCH, y: INCH, cx: 3 * INCH, cy: 2.25 * INCH },
    }),
  ).not.toBeNull()
  expect(
    setSlideBackgroundImage(opened, slide, { bytes: noisePng(1600, 900), ext: 'png' }),
  ).not.toBeNull()
  await writeFile(pptx, await savePptx(opened))
  const before = await media(pptx)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'slides-compress-master-view',
    openFile: pptx,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://slides/')
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    const compress = (ppi: number) =>
      page.evaluate(
        (at) => window.slidesApi.compressPictures({ slideIndex: 0, ppi: at, deleteCropped: true }),
        ppi,
      )
    expect(
      (await page.evaluate(() => window.slidesApi.masterEnter(1280)))?.items.length,
    ).toBeTruthy()
    // On-screen: the picture becomes a 450 px wide JPEG; the page needs more than the background has
    const screen = await compress(150)
    expect(screen?.changed).toBe(1)
    expect(screen?.master?.length).toBeTruthy()
    // Email: the background is scaled to the page, 1280 x 720
    expect((await compress(96))?.changed).toBe(2)
    await page.evaluate(() => window.slidesApi.masterClose())
    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)

    const zip = await JSZip.loadAsync(await readFile(pptx))
    const names = Object.keys(zip.files)
      .filter((n) => n.startsWith('ppt/media/') && !zip.files[n]!.dir)
      .sort()
    expect(names.map((n) => n.split('.').pop()).sort()).toEqual(['jpeg', 'png'])
    const png = await zip.file(names.find((n) => n.endsWith('.png'))!)!.async('nodebuffer')
    expect([png.readUInt32BE(16), png.readUInt32BE(20)]).toEqual([1280, 720])
    // each new part declares the resolution of its last run, Email for both: 3780 pixels a metre
    expect([png.toString('latin1', 37, 41), png.readUInt32BE(41), png[49]]).toEqual([
      'pHYs',
      3780,
      1,
    ])
    const jpeg = await zip.file(names.find((n) => n.endsWith('.jpeg'))!)!.async('nodebuffer')
    expect([jpeg.toString('latin1', 6, 10), jpeg[13], jpeg.readUInt16BE(14)]).toEqual([
      'JFIF',
      1,
      96,
    ])
    expect(await zip.file('[Content_Types].xml')!.async('string')).toContain(
      'Extension="jpeg" ContentType="image/jpeg"',
    )
    // the slide names both parts: its picture and its background
    const rels = await zip.file('ppt/slides/_rels/slide1.xml.rels')!.async('string')
    for (const n of names) expect(rels).toContain(n.replace('ppt/', '../'))
    expect(await zip.file('ppt/slides/slide1.xml')!.async('string')).toMatch(
      /<p:bg><p:bgPr><a:blipFill><a:blip r:embed="[^"]+"\/>/,
    )

    // each run is one step back
    await page.evaluate(() => window.slidesApi.undo())
    await page.evaluate(() => window.slidesApi.undo())
    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    await expect.poll(() => media(pptx), pick).toEqual(before)
  } finally {
    launched.app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
    await rm(launched.userDataDir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Compress Pictures runs in Handout Master and Notes Master view on the picture selected there', async () => {
  test.setTimeout(180_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-compress-page-master-'))
  const pptx = join(dir, 'deck.pptx')
  const opened = await openPptx(await createBlankPptx())
  const entries = opened.archive.entries as Map<string, Uint8Array>
  const put = (path: string, edit: (xml: string) => string): void => {
    entries.set(path, Buffer.from(edit(opened.archive.readText(path)!), 'utf8'))
  }
  // a 2.4 x 1.6 in picture of 1200 x 800 noise on each of the two masters
  for (const kind of ['handout', 'notes'] as const) {
    const part = ensurePageMaster(opened.archive, kind)!
    entries.set(`ppt/media/${kind}.png`, noisePng(1200, 800))
    put(part, (xml) =>
      xml.replace(
        '</p:spTree>',
        '<p:pic><p:nvPicPr><p:cNvPr id="93" name="Master picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
          '<p:blipFill><a:blip r:embed="rIdPic"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
          `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${2.4 * INCH}" cy="${1.6 * INCH}"/></a:xfrm>` +
          '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:spTree>',
      ),
    )
    put(part.replace(/([^/]+)$/, '_rels/$1.rels'), (xml) =>
      xml.replace(
        '</Relationships>',
        `<Relationship Id="rIdPic" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${kind}.png"/></Relationships>`,
      ),
    )
  }
  await writeFile(pptx, await savePptx(opened))
  const before = await media(pptx)
  const launched = await launchShell({
    onboardingSeen: true,
    videoDir: 'slides-compress-page-master-view',
    openFile: pptx,
  })
  try {
    const page = await waitForPageWithUrl(launched.app, '://slides/')
    await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
    const widths = async () => (await media(pptx)).map((m) => m.width).sort((a, b) => a - b)
    for (const [kind, saved] of [
      ['handout', [230, 1200]],
      ['notes', [230, 230]],
    ] as const) {
      const run = await page.evaluate(async (view) => {
        const entered = await window.slidesApi.masterEnter(540, view)
        const picture = entered?.items[0]?.slide.nodes.find((n) => n.type === 'picture')
        const r = await window.slidesApi.compressPictures({
          slideIndex: 0,
          ppi: 96,
          deleteCropped: true,
          sourceIds: picture ? [picture.sourceId] : [],
        })
        // the view is given its page again, the picture under the id it was selected by
        const shown = r?.master?.[0]?.slide.nodes.some((n) => n.sourceId === picture?.sourceId)
        await window.slidesApi.masterClose()
        return { changed: r?.changed, parts: r?.master?.length, shown }
      }, kind)
      expect(run).toEqual({ changed: 1, parts: 1, shown: true })
      expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
      await expect.poll(widths, pick).toEqual(saved)
    }

    // each run is one step back
    await page.evaluate(() => window.slidesApi.undo())
    await page.evaluate(() => window.slidesApi.undo())
    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    await expect.poll(() => media(pptx), pick).toEqual(before)
  } finally {
    launched.app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
    await rm(launched.userDataDir, { recursive: true, force: true }).catch(() => {})
  }
})
