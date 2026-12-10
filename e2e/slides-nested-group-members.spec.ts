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
 * A shape inside a group inside a group, the inner group turned a quarter: a
 * click on it while the outer group is selected picks the shape itself, as
 * PowerPoint does. It is moved, typed in and filled where it stands, the
 * frames of both groups follow, and the other members keep their bytes. The
 * Selection Pane picks a shape that deep, and the group between, the same way.
 * Shape Fill is reached through Home whatever the window width.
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
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-nested-group-'))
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

interface Leaf {
  text: string
  fill: string
}

/** Solo, Deep and Twin as the window is given them */
const leaves = (page: Page): Promise<Record<string, Leaf>> =>
  page.evaluate(async () => {
    const outer = (await window.slidesApi.getRenderSlides())?.[0]?.nodes[0]
    const out: Record<string, { text: string; fill: string }> = {}
    const read = (n: unknown, name: string) => {
      const node = n as {
        text?: { lines: Array<{ runs: Array<{ text: string }> }> }
        fill?: { color?: string }
      }
      out[name] = {
        text: (node.text?.lines ?? []).flatMap((l) => l.runs.map((r) => r.text)).join(''),
        fill: (node.fill?.color ?? '').toUpperCase(),
      }
    }
    if (outer?.type !== 'group') return out
    const inner = outer.children[1]
    read(outer.children[0], 'Solo')
    if (inner?.type === 'group') {
      read(inner.children[0], 'Deep')
      read(inner.children[1], 'Twin')
    }
    return out
  })

const savedSlide = async (page: Page, pptx: string): Promise<string> => {
  expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
  const zip = await JSZip.loadAsync(await readFile(pptx))
  return zip.file('ppt/slides/slide1.xml')!.async('string')
}

/** the shape with this name, cut out of the slide */
const shapeXml = (xml: string, name: string): string => {
  const at = xml.indexOf(`name="${name}"`)
  return xml.slice(xml.lastIndexOf('<p:sp>', at), xml.indexOf('</p:sp>', at) + '</p:sp>'.length)
}

const off = (xml: string): [number, number] => {
  const m = /<a:off x="(-?\d+)" y="(-?\d+)"\/>/.exec(xml)!
  return [Number(m[1]), Number(m[2])]
}

const pick = { timeout: 15_000 }

/** Shape Fill on Home: a narrow window folds the Drawing group into one button */
async function pickShapeFill(page: Page, swatch: number): Promise<void> {
  const home = page.locator('.ribbon-tab-scroller .ribbon-tab', { hasText: /^Home$/ })
  // pressing the tab that is already open hides the ribbon
  if (!(await home.getAttribute('class'))?.split(' ').includes('active')) await home.click(pick)
  const control = page.locator('.ribbon-body button[aria-label="Shape Fill"]').first()
  const folded = page
    .locator('.ribbon-body [data-rbgroup="drawing"] button.rb-big')
    .filter({ hasText: 'Drawing' })
  await expect(control.or(folded).first()).toBeVisible(pick)
  if (!(await control.isVisible())) await folded.click(pick)
  await expect(control).toBeEnabled(pick)
  await control.click(pick)
  await page.locator('.gcp-standard-row .gcp-swatch').nth(swatch).click(pick)
}

async function finish(app: ElectronApplication, dir: string): Promise<void> {
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

test('a shape in a group inside a group is picked by a click, moved, typed in and filled where it stands', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await open()
  try {
    const editor = page.locator('.slide-text-editor')
    const at = await slidePoint(page, ...DEEP_AT)
    // the first click takes the outer group; the next one, past the double-click time, the
    // shape under the pointer, through the group it sits in
    await page.mouse.click(...at)
    await page.waitForTimeout(700)
    await page.mouse.click(...at)
    await page.waitForTimeout(300)

    // Right on the slide is up in the inner group's own space, which is turned a quarter
    await page.keyboard.press('ArrowRight')
    await expect
      .poll(async () => off(shapeXml(await savedSlide(page, pptx), 'Deep')), pick)
      .not.toEqual([1000000, 1000000])
    const moved = await savedSlide(page, pptx)
    const [x, y] = off(shapeXml(moved, 'Deep'))
    expect(x).toBe(1000000)
    expect(y).toBeLessThan(1000000)
    // both frames are drawn around their members again; the inner one keeps its turn
    const by = 1000000 - y
    const innerXfrm = /name="Inner"[\s\S]*?(<a:xfrm[\s\S]*?<\/a:xfrm>)/.exec(moved)![1]!
    expect(innerXfrm).toContain('<a:xfrm rot="5400000">')
    expect(innerXfrm).toContain(`<a:chOff x="1000000" y="${y}"/>`)
    expect(innerXfrm).toContain(`<a:chExt cx="2743200" cy="${2743200 + by}"/>`)
    // the outer frame grows to the right by as much, to the EMU its turned member rounds to
    const outerXfrm = /name="Outer"[\s\S]*?(<a:xfrm[\s\S]*?<\/a:xfrm>)/.exec(moved)![1]!
    const outerExt = /<a:chExt cx="(\d+)" cy="(\d+)"\/>/.exec(outerXfrm)!
    expect(Math.abs(Number(outerExt[1]) - (5486400 + by))).toBeLessThanOrEqual(1)
    expect(outerExt[2]).toBe('2743200')
    expect(outerXfrm).toContain('<a:off x="914400" y="914400"/>')
    expect(moved).toContain(SOLO)
    expect(moved).toContain(TWIN)

    // F2 puts the caret after its text, turned as the shape is
    await page.keyboard.press('F2')
    await expect(editor).toBeFocused()
    await page.keyboard.type(' two')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-nested-member-typing.png' })
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
    await expect.poll(async () => (await leaves(page)).Deep?.text, pick).toBe('Deep two')

    // Esc left the shape picked inside the groups: the fill goes to it alone
    await pickShapeFill(page, 3)
    await expect.poll(async () => (await leaves(page)).Deep?.fill, pick).not.toBe(`#${BLUE}`)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-nested-member-filled.png' })
    expect((await leaves(page)).Twin?.fill).toBe(`#${BLUE}`)
    expect((await leaves(page)).Solo?.fill).toBe(`#${BLUE}`)

    const xml = await savedSlide(page, pptx)
    const deep = shapeXml(xml, 'Deep')
    expect([...deep.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1]).join('')).toBe('Deep two')
    expect(deep).not.toContain(BLUE)
    expect(off(deep)).toEqual([x, y])
    expect(xml).toContain(SOLO)
    expect(xml).toContain(TWIN)
    expect(xml.match(/<p:grpSp>/g)).toHaveLength(2)

    // one undo step each: the fill, the text, the move
    for (let i = 0; i < 3; i++) {
      expect((await page.evaluate(() => window.slidesApi.undo()))?.length).toBe(1)
    }
    const undone = await savedSlide(page, pptx)
    expect(undone).toContain(DEEP)
    expect(undone).toContain(INNER_XFRM)
    expect(undone).toContain(OUTER_XFRM)
  } finally {
    await finish(app, dir)
  }
})

test('the Selection Pane picks a shape two groups deep and the group between', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await open()
  try {
    // Through the Arrange menu: Home folds its Arrange button away in a narrow window
    const clicked = await app.evaluate(({ Menu }) => {
      const arrange = Menu.getApplicationMenu()?.items.find((item) => item.label === 'Arrange')
      const item = arrange?.submenu?.items.find((entry) => entry.label === 'Selection Pane…')
      item?.click()
      return !!item
    })
    expect(clicked).toBe(true)
    await expect(page.locator('.selection-pane')).toBeVisible(pick)
    const row = (name: string) => page.locator('.selection-pane-row', { hasText: name })
    await row('Outer').getByRole('button', { name: 'Expand group' }).click(pick)
    await row('Inner').getByRole('button', { name: 'Expand group' }).click(pick)
    await expect(page.locator('.selection-pane-row .selection-pane-name')).toHaveText([
      'Outer',
      'Inner',
      'Twin',
      'Deep',
      'Solo',
    ])

    await row('Twin').click(pick)
    await expect(row('Twin')).toHaveClass(/selected/)
    await expect(row('Outer')).not.toHaveClass(/selected/)
    await pickShapeFill(page, 3)
    await expect.poll(async () => (await leaves(page)).Twin?.fill, pick).not.toBe(`#${BLUE}`)
    expect((await leaves(page)).Deep?.fill).toBe(`#${BLUE}`)
    const twin = (await leaves(page)).Twin!.fill

    // the group between: the fill goes to both of its members, and to nothing beside it
    await row('Inner').click(pick)
    await expect(row('Inner')).toHaveClass(/selected/)
    await expect(row('Twin')).not.toHaveClass(/selected/)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-nested-group-picked.png' })
    await pickShapeFill(page, 5)
    await expect.poll(async () => (await leaves(page)).Deep?.fill, pick).not.toBe(`#${BLUE}`)
    const now = await leaves(page)
    expect(now.Twin!.fill).toBe(now.Deep!.fill)
    expect(now.Twin!.fill).not.toBe(twin)
    expect(now.Solo!.fill).toBe(`#${BLUE}`)

    const xml = await savedSlide(page, pptx)
    expect(xml).toContain(SOLO)
    expect(xml).toContain(INNER_XFRM)
    expect(xml).toContain(OUTER_XFRM)
    expect(shapeXml(xml, 'Deep')).not.toContain(BLUE)
    expect(shapeXml(xml, 'Twin')).not.toContain(BLUE)
  } finally {
    await finish(app, dir)
  }
})
