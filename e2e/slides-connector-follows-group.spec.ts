import {
  test,
  expect,
  _electron as electron,
  type ElectronApplication,
  type Page,
} from '@playwright/test'
import { mkdtemp, readFile, writeFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { createRequire } from 'node:module'
import JSZip from 'jszip'
import type { SlidesApi } from '../apps/slides/src/shared/ipc'
import { holdEvaluations } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * A connector glued to a shape inside a group, the group shown at half the
 * size of its own space: dragging the group, and then nudging the shape
 * inside it, takes the glued end along to the shape's connection site on the
 * slide, as PowerPoint does. The other end stays on the shape it is glued to,
 * and the move with the connector is one undo step.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const SLIDE_W = 9144000
const SLIDE_H = 5143500

// no text in the boxes: a click on one cannot land on its text
const box = (id: number, name: string, [x, y, cx, cy]: number[]): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  '<a:solidFill><a:srgbClr val="DDEBF7"/></a:solidFill></p:spPr></p:sp>'

const LEFT = box(11, 'Left box', [0, 0, 1828800, 1097280])
const LOW = box(12, 'Low box', [0, 1645920, 3657600, 1097280])
const FAR = box(13, 'Far box', [5486400, 2743200, 1828800, 914400])
const PAIR_XFRM =
  '<a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="1371600"/>' +
  '<a:chOff x="0" y="0"/><a:chExt cx="3657600" cy="2743200"/></a:xfrm>'
const PAIR =
  '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="Pair"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  `<p:grpSpPr>${PAIR_XFRM}</p:grpSpPr>${LEFT}${LOW}</p:grpSp>`
// from the right of Left box, (1828800,1188720) on the slide, to the left of Far box
const LINK_START: [number, number] = [1828800, 1188720]
const LINK_END: [number, number] = [5486400, 3200400]
const LINK =
  '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="14" name="Link"/><p:cNvCxnSpPr>' +
  '<a:stCxn id="11" idx="3"/><a:endCxn id="13" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>' +
  '<p:spPr><a:xfrm><a:off x="1828800" y="1188720"/><a:ext cx="3657600" cy="2011680"/></a:xfrm>' +
  '<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>' +
  '<a:ln w="19050"><a:solidFill><a:srgbClr val="1F4E79"/></a:solidFill></a:ln></p:spPr></p:cxnSp>'
const DECK = PAIR + FAR + LINK
/** the middle of Left box on the slide */
const LEFT_AT: [number, number] = [1371600, 1188720]

async function buildPptx(path: string): Promise<void> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
      '</Types>',
  )
  zip.file(
    '_rels/.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/officeDocument" Target="ppt/presentation.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0"?><p:presentation ${P} ${R} ${A}>` +
      '<p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>' +
      `<p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`,
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="slides/slide1.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
      `${DECK}</p:spTree></p:cSld></p:sld>`,
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function open(): Promise<{
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-connector-group-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const require = createRequire(resolve('apps/slides/package.json'))
  const { ELECTRON_RUN_AS_NODE: _node, ...env } = process.env
  const app = await electron.launch({
    executablePath: require('electron'),
    args: [
      ...(process.platform === 'linux' ? ['--no-sandbox', '--disable-gpu'] : []),
      resolve('apps/slides'),
      pptx,
    ],
    env: { ...env, GENOFFICE_USER_DATA: join(dir, 'user-data'), GENOFFICE_LANG: 'en' },
  })
  holdEvaluations(app)
  const page = await app.firstWindow()
  await expect(page.locator('.stage-wrap canvas').first()).toBeVisible({ timeout: 30_000 })
  // the deck is open once the group, the box and the connector are drawn
  await expect
    .poll(() =>
      page.evaluate(async () => (await window.slidesApi.getRenderSlides())?.[0]?.nodes.length),
    )
    .toBe(3)
  return { app, page, dir, pptx }
}

/** a point of the slide, given in EMU, in window coordinates */
async function slidePoint(page: Page, x: number, y: number): Promise<[number, number]> {
  const r = await page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const content = document.querySelector('.stage-wrap .konvajs-content')!
    const b = content.getBoundingClientRect()
    // the stage carries the same bleed ring on every side of the slide
    const k = b.width / (slide!.widthPx + 320)
    return { x: b.x + 160 * k, y: b.y + 160 * k, w: slide!.widthPx * k, h: slide!.heightPx * k }
  })
  return [r.x + (x / SLIDE_W) * r.w, r.y + (y / SLIDE_H) * r.h]
}

const savedSlide = async (page: Page, pptx: string): Promise<string> => {
  expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
  const zip = await JSZip.loadAsync(await readFile(pptx))
  return zip.file('ppt/slides/slide1.xml')!.async('string')
}

const numbers = (m: RegExpExecArray | null): number[] => m!.slice(1).map(Number)

/** the frame of Pair: off, ext, chOff, chExt */
const pairFrame = (xml: string): number[] =>
  numbers(
    new RegExp(
      'name="Pair"[\\s\\S]*?<a:off x="(-?\\d+)" y="(-?\\d+)"/><a:ext cx="(\\d+)" cy="(\\d+)"/>' +
        '<a:chOff x="(-?\\d+)" y="(-?\\d+)"/><a:chExt cx="(\\d+)" cy="(\\d+)"/>',
    ).exec(xml),
  )

/** Left box as its group writes it: off, ext */
const leftBox = (xml: string): number[] =>
  numbers(
    /<a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(
      xml.slice(xml.indexOf('name="Left box"')),
    ),
  )

/** where the middle of Left box's right edge is on the slide, through the frame of its group */
const leftSite = (xml: string): [number, number] => {
  const [gx, gy, gcx, gcy, chx, chy, chcx, chcy] = pairFrame(xml) as [
    number,
    number,
    number,
    number,
    number,
    number,
    number,
    number,
  ]
  const [x, y, cx, cy] = leftBox(xml) as [number, number, number, number]
  return [gx + ((x + cx - chx) * gcx) / chcx, gy + ((y + cy / 2 - chy) * gcy) / chcy]
}

/** the two ends of Link on the slide: its box corners, by its flips */
const linkEnds = (xml: string): { start: [number, number]; end: [number, number] } => {
  const m = /<a:xfrm([^>]*)><a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"\/>/.exec(
    xml.slice(xml.indexOf('name="Link"')),
  )!
  const [x, y, cx, cy] = m.slice(2).map(Number) as [number, number, number, number]
  const h = m[1]!.includes('flipH="1"')
  const v = m[1]!.includes('flipV="1"')
  return {
    start: [h ? x + cx : x, v ? y + cy : y],
    end: [h ? x : x + cx, v ? y : y + cy],
  }
}

const near = (a: [number, number], b: [number, number]): boolean =>
  Math.abs(a[0] - b[0]) <= 1 && Math.abs(a[1] - b[1]) <= 1

const pick = { timeout: 15_000 }

async function finish(app: ElectronApplication, dir: string): Promise<void> {
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

test('a connector glued to a shape in a group follows the dragged group and the nudged shape', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await open()
  try {
    // drag the group by one of its boxes, right and down
    const [x, y] = await slidePoint(page, ...LEFT_AT)
    await page.mouse.move(x, y)
    await page.mouse.down()
    await page.mouse.move(x + 40, y + 20, { steps: 6 })
    await page.mouse.move(x + 90, y + 50, { steps: 6 })
    await page.mouse.up()
    await expect
      .poll(async () => pairFrame(await savedSlide(page, pptx)).slice(0, 2), pick)
      .not.toEqual([914400, 914400])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-connector-follows-group.png' })

    const dragged = await savedSlide(page, pptx)
    const frame = pairFrame(dragged)
    expect(frame[0]).toBeGreaterThan(914400)
    expect(frame[1]).toBeGreaterThan(914400)
    // the group moved as it was: its members keep their bytes
    expect(frame.slice(2)).toEqual([1828800, 1371600, 0, 0, 3657600, 2743200])
    expect(dragged).toContain(LEFT)
    expect(dragged).toContain(LOW)
    expect(dragged).toContain(FAR)
    // the glued end is on the site of Left box where the group now shows it; the other end stays
    const afterDrag = linkEnds(dragged)
    expect(near(afterDrag.start, leftSite(dragged))).toBe(true)
    expect(afterDrag.start).not.toEqual(LINK_START)
    expect(afterDrag.end).toEqual(LINK_END)
    expect(dragged).toContain('<a:stCxn id="11" idx="3"/><a:endCxn id="13" idx="1"/>')

    // the move and the connector are one undo step. Undone in the window itself, so the
    // canvas shows the group back where the next clicks look for it
    await page.keyboard.press('ControlOrMeta+z')
    await expect
      .poll(async () => pairFrame(await savedSlide(page, pptx)).slice(0, 2), pick)
      .toEqual([914400, 914400])
    const undone = await savedSlide(page, pptx)
    expect(undone).toContain(PAIR_XFRM)
    expect(linkEnds(undone)).toEqual({ start: LINK_START, end: LINK_END })

    // the first click takes the group; the next one, past the double-click time, the box in it
    // from nothing selected: an empty spot of the slide drops what the drag left picked
    await page.mouse.click(...(await slidePoint(page, 457200, 4572000)))
    await page.waitForTimeout(700)
    const at = await slidePoint(page, ...LEFT_AT)
    await page.mouse.click(...at)
    await page.waitForTimeout(700)
    await page.mouse.click(...at)
    await page.waitForTimeout(300)
    await page.keyboard.press('ArrowDown')
    await expect
      .poll(async () => linkEnds(await savedSlide(page, pptx)).start, pick)
      .not.toEqual(LINK_START)
    const nudged = await savedSlide(page, pptx)
    // the box moved inside its group, and the glued end went down with it
    expect(leftBox(nudged)[1]).toBeGreaterThan(0)
    const afterNudge = linkEnds(nudged)
    expect(near(afterNudge.start, leftSite(nudged))).toBe(true)
    expect(afterNudge.start[0]).toBe(LINK_START[0])
    expect(afterNudge.start[1]).toBeGreaterThan(LINK_START[1])
    expect(afterNudge.end).toEqual(LINK_END)
    expect(nudged).toContain(LOW)
  } finally {
    await finish(app, dir)
  }
})
