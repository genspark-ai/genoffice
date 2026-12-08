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
 * Copy, cut, paste and duplicate of a shape inside a group inside a group, the inner group
 * turned a quarter, as PowerPoint does them. Duplicate puts the copy in the same group
 * under a new id, one step away each time. A paste never goes into the group: with the
 * member still selected the copy lands on the slide where the shape stands, one step away,
 * turned as its group turns it. A cut leaves the inner group with one member, which takes
 * the group's place; the paste after it lands on the slide where the shape stood. The
 * other members keep their bytes and each command is one undo step. Every key waits for
 * what the one before it did.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const SLIDE_W = 9144000
const SLIDE_H = 5143500
const BLUE = 'DDEBF7'

const box = (id: number, name: string, [x, y, cx, cy]: number[]): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  `<a:solidFill><a:srgbClr val="${BLUE}"/></a:solidFill></p:spPr>` +
  '<p:txBody><a:bodyPr anchor="t"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"/>' +
  `<a:t>${name}</a:t></a:r></a:p></p:txBody></p:sp>`

const group = (id: number, name: string, xfrm: string, inner: string): string =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr>${xfrm}</p:grpSpPr>${inner}</p:grpSp>`

// Outer: Solo on the left, Inner on the right. Inner is a square turned a quarter, so the
// member in the upper half of its own space (Deep) is drawn in its right half on the slide.
const SOLO = box(11, 'Solo', [914400, 914400, 1828800, 2743200])
const DEEP = box(13, 'Deep', [1000000, 1000000, 2743200, 1371600])
const TWIN = box(14, 'Twin', [1000000, 2371600, 2743200, 1371600])
const INNER_XFRM =
  '<a:xfrm rot="5400000"><a:off x="3657600" y="914400"/><a:ext cx="2743200" cy="2743200"/>' +
  '<a:chOff x="1000000" y="1000000"/><a:chExt cx="2743200" cy="2743200"/></a:xfrm>'
const OUTER_XFRM =
  '<a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="2743200"/>' +
  '<a:chOff x="914400" y="914400"/><a:chExt cx="5486400" cy="2743200"/></a:xfrm>'
const DECK = group(10, 'Outer', OUTER_XFRM, SOLO + group(12, 'Inner', INNER_XFRM, DEEP + TWIN))
const DEEP_AT: [number, number] = [5715000, 2286000]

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
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-group-member-copy-'))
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
  // the deck is open once its group is drawn
  await expect
    .poll(() =>
      page.evaluate(async () => (await window.slidesApi.getRenderSlides())?.[0]?.nodes.length),
    )
    .toBe(1)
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

/** the members of Inner as the file has them: [cNvPr id, x, y] of each */
const innerMembers = (xml: string): Array<[number, number, number]> => {
  const from = xml.indexOf('</p:grpSpPr>', xml.indexOf('name="Inner"'))
  const inner = xml.slice(from, xml.indexOf('</p:grpSp>', from))
  return [...inner.matchAll(/<p:cNvPr id="(\d+)"[\s\S]*?<a:off x="(-?\d+)" y="(-?\d+)"\/>/g)].map(
    (m) => [Number(m[1]), Number(m[2]), Number(m[3])],
  )
}

/** how many members Inner has, and how many objects the slide has, as the window is given them */
const counts = (page: Page): Promise<{ top: number; inner: number }> =>
  page.evaluate(async () => {
    const nodes = (await window.slidesApi.getRenderSlides())?.[0]?.nodes ?? []
    const outer = nodes.find((n) => n.type === 'group')
    const inner = outer?.type === 'group' ? outer.children[1] : undefined
    return { top: nodes.length, inner: inner?.type === 'group' ? inner.children.length : 0 }
  })

const pick = { timeout: 15_000 }
const mod = process.platform === 'darwin' ? 'Meta' : 'Control'

/** Deep picked inside both groups: the frame of the shape is clicked, not its text */
async function pickDeep(page: Page): Promise<void> {
  const at = await slidePoint(page, ...DEEP_AT)
  // the first click takes the outer group; the next one, past the double-click time, the
  // shape under the pointer, through the group it sits in
  await page.mouse.click(...at)
  await page.waitForTimeout(700)
  await page.mouse.click(...at)
  await page.waitForTimeout(300)
}

async function finish(app: ElectronApplication, dir: string): Promise<void> {
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

test('Duplicate of a shape in a group inside a group adds a member to the same group', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await open()
  try {
    await pickDeep(page)
    await page.keyboard.press(`${mod}+d`)
    await expect.poll(async () => (await counts(page)).inner, pick).toBe(3)
    // the copy is the selection: the same key again steps on from it
    await page.keyboard.press(`${mod}+d`)
    await expect.poll(async () => (await counts(page)).inner, pick).toBe(4)
    expect((await counts(page)).top).toBe(1)

    const xml = await savedSlide(page, pptx)
    const members = innerMembers(xml)
    expect(members.map((m) => m[0]).slice(0, 2)).toEqual([13, 14])
    const [, , first, second] = members
    expect(new Set([10, 11, 12, 13, 14, first![0], second![0]]).size).toBe(7)
    // down and right on the slide is right and up in the inner group, which is turned a quarter
    const step = first![1] - 1000000
    expect(step).toBeGreaterThan(0)
    expect(Math.abs(1000000 - first![2] - step)).toBeLessThanOrEqual(1)
    expect(Math.abs(second![1] - first![1] - step)).toBeLessThanOrEqual(1)
    expect(Math.abs(first![2] - second![2] - step)).toBeLessThanOrEqual(1)
    expect(xml).toContain(SOLO)
    expect(xml).toContain(DEEP)
    expect(xml).toContain(TWIN)
    expect(xml.match(/<p:grpSp>/g)).toHaveLength(2)
    // the inner frame is drawn around its members again and keeps its turn
    const innerXfrm = /name="Inner"[\s\S]*?(<a:xfrm[\s\S]*?<\/a:xfrm>)/.exec(xml)![1]!
    expect(innerXfrm).toContain('<a:xfrm rot="5400000">')
    expect(innerXfrm).toContain(`<a:chOff x="1000000" y="${second![2]}"/>`)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-group-member-duplicated.png' })

    for (let i = 0; i < 2; i++) {
      expect((await page.evaluate(() => window.slidesApi.undo()))?.length).toBe(1)
    }
    const undone = await savedSlide(page, pptx)
    expect(undone).toContain(DECK)
    expect(innerMembers(undone)).toHaveLength(2)
  } finally {
    await finish(app, dir)
  }
})

/** the one shape after both groups, as the file has it: its id and where it stands */
const loneAfterGroups = (xml: string) => {
  const lone = xml.slice(xml.lastIndexOf('</p:grpSp>'))
  expect(lone.match(/<p:sp>/g)).toHaveLength(1)
  expect(lone).toContain('name="Deep"')
  const xfrm =
    /<a:xfrm rot="5400000"><a:off x="(\d+)" y="(\d+)"\/><a:ext cx="2743200" cy="1371600"\/><\/a:xfrm>/.exec(
      lone,
    )
  expect(xfrm).not.toBeNull()
  return {
    id: Number(/<p:cNvPr id="(\d+)"/.exec(lone)![1]),
    x: Number(xfrm![1]),
    y: Number(xfrm![2]),
  }
}

test('a copied member pasted while it is still selected lands on the slide, not in its group', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await open()
  try {
    await pickDeep(page)
    await page.keyboard.press(`${mod}+c`)
    // the picture for other apps is the last thing a copy writes
    await expect
      .poll(() => app.evaluate(({ clipboard }) => !clipboard.readImage().isEmpty()), pick)
      .toBe(true)
    expect(await page.evaluate(() => window.slidesApi.clipboardExternal())).toEqual({
      kind: 'internal',
    })

    await page.keyboard.press(`${mod}+v`)
    await expect.poll(async () => (await counts(page)).top, pick).toBe(2)
    expect((await counts(page)).inner).toBe(2)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-group-member-pasted.png' })

    const xml = await savedSlide(page, pptx)
    expect(xml).toContain(DECK)
    // on the slide: after both groups, where Deep stands, turned as Inner turns it
    const copy = loneAfterGroups(xml)
    expect([10, 11, 12, 13, 14]).not.toContain(copy.id)
    // a paste on the page it was copied from steps away from the original, the same way both ways
    const dx = copy.x - 4343400
    const dy = copy.y - 1600200
    expect(dx).toBeGreaterThan(0)
    expect(dx).toBeLessThan(600000)
    expect(Math.abs(dx - dy)).toBeLessThanOrEqual(1)

    expect((await page.evaluate(() => window.slidesApi.undo()))?.length).toBe(1)
    expect(await savedSlide(page, pptx)).toContain(DECK)
  } finally {
    await finish(app, dir)
  }
})

test('a cut member leaves its group, which is dissolved around the one member left, and is pasted on the slide where it stood', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await open()
  try {
    await pickDeep(page)
    await page.keyboard.press(`${mod}+x`)
    // Inner held Deep and Twin: Twin takes its place in Outer
    await expect.poll(async () => (await counts(page)).inner, pick).toBe(0)
    expect((await counts(page)).top).toBe(1)
    const cut = await savedSlide(page, pptx)
    expect(cut.match(/<p:grpSp>/g)).toHaveLength(1)
    expect(cut).not.toContain('name="Inner"')
    expect(cut).not.toContain('name="Deep"')
    expect(cut).toContain(SOLO)
    const twin =
      /name="Twin"[\s\S]*?<a:xfrm rot="5400000"><a:off x="(\d+)" y="(\d+)"\/><a:ext cx="2743200" cy="1371600"\/>/.exec(
        cut,
      )
    expect(twin).not.toBeNull()
    expect(Math.abs(Number(twin![1]) - 2971800)).toBeLessThanOrEqual(1)
    expect(Math.abs(Number(twin![2]) - 1600200)).toBeLessThanOrEqual(1)

    await page.keyboard.press(`${mod}+v`)
    await expect.poll(async () => (await counts(page)).top, pick).toBe(2)
    const pasted = loneAfterGroups(await savedSlide(page, pptx))
    expect(Math.abs(pasted.x - 4343400)).toBeLessThanOrEqual(1)
    expect(Math.abs(pasted.y - 1600200)).toBeLessThanOrEqual(1)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-group-member-cut-pasted.png' })

    for (let i = 0; i < 2; i++) {
      expect((await page.evaluate(() => window.slidesApi.undo()))?.length).toBe(1)
    }
    expect(await savedSlide(page, pptx)).toContain(DECK)
  } finally {
    await finish(app, dir)
  }
})
