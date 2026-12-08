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
 * A shape inside a group inside a group, the inner group turned a quarter, with a
 * Fly In from the left the file wrote for it: the effect is listed under the shape's
 * name and played on the shape alone, along the slide's own axes, while the other
 * members stay where they are. With another member selected, an effect from the
 * Animations tab goes on the top-level group, as PowerPoint writes it, and Trigger
 * offers top-level objects only.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const SLIDE_W = 9144000
const SLIDE_H = 5143500
const BLUE = '4472C4'
const RED = 'C00000'
const GREEN = '00B050'

const box = (id: number, name: string, fill: string, [x, y, cx, cy]: number[]): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></p:spPr>` +
  '<p:txBody><a:bodyPr anchor="t"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200"/>' +
  `<a:t>${name}</a:t></a:r></a:p></p:txBody></p:sp>`

const group = (id: number, name: string, xfrm: string, inner: string): string =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr>${xfrm}</p:grpSpPr>${inner}</p:grpSp>`

// Outer: Solo on the left, Inner on the right with a gap between. Inner is a square turned
// a quarter, so the member in the upper half of its own space (Deep) is drawn in its right
// half on the slide and the one in the lower half (Twin) in its left half.
const SOLO = box(11, 'Solo', BLUE, [914400, 914400, 1828800, 2743200])
const DEEP = box(13, 'Deep', RED, [1000000, 1000000, 2743200, 1371600])
const TWIN = box(14, 'Twin', GREEN, [1000000, 2371600, 2743200, 1371600])
const INNER_XFRM =
  '<a:xfrm rot="5400000"><a:off x="3657600" y="914400"/><a:ext cx="2743200" cy="2743200"/>' +
  '<a:chOff x="1000000" y="1000000"/><a:chExt cx="2743200" cy="2743200"/></a:xfrm>'
const OUTER_XFRM =
  '<a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="2743200"/>' +
  '<a:chOff x="914400" y="914400"/><a:chExt cx="5486400" cy="2743200"/></a:xfrm>'
const DECK = group(10, 'Outer', OUTER_XFRM, SOLO + group(12, 'Inner', INNER_XFRM, DEEP + TWIN))

// where each stands on the slide (EMU); all three share the same height
const MID_Y = 2286000
// Solo's left part: Deep, on its way in, passes over the right one
const SOLO_AT: [number, number] = [1214400, MID_Y]
const TWIN_AT: [number, number] = [4343400, MID_Y]
const DEEP_AT: [number, number] = [5715000, MID_Y]
// between Solo and Inner: nothing stands here
const GAP_AT: [number, number] = [3200400, MID_Y]
// Twin away from its own text, which runs down its right edge
const TWIN_CLICK: [number, number] = [4000000, 3000000]

// Fly In from the left on Deep (spid 13), on click; long enough to be caught on its way
const DEEP_EFFECT =
  '<p:par><p:cTn id="3" presetID="2" presetClass="entr" presetSubtype="8" fill="hold" grpId="0" nodeType="clickEffect">' +
  '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>' +
  '<p:set><p:cBhvr><p:cTn id="4" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>' +
  '<p:tgtEl><p:spTgt spid="13"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>' +
  '<p:to><p:strVal val="visible"/></p:to></p:set>' +
  '<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="6" dur="4000" fill="hold"/>' +
  '<p:tgtEl><p:spTgt spid="13"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst></p:cBhvr>' +
  '<p:tavLst><p:tav tm="0"><p:val><p:strVal val="0-#ppt_w/2"/></p:val></p:tav>' +
  '<p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav></p:tavLst></p:anim>' +
  '<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="7" dur="4000" fill="hold"/>' +
  '<p:tgtEl><p:spTgt spid="13"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr>' +
  '<p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav>' +
  '<p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav></p:tavLst></p:anim>' +
  '</p:childTnLst></p:cTn></p:par>'
const TIMING =
  '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>' +
  '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>' +
  '<p:par><p:cTn id="8" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>' +
  '<p:par><p:cTn id="9" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>' +
  DEEP_EFFECT +
  '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>' +
  '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>' +
  '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>' +
  '</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>' +
  '<p:bldLst><p:bldP spid="13" grpId="0"/></p:bldLst></p:timing>'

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
      `${DECK}</p:spTree></p:cSld>${TIMING}</p:sld>`,
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function open(): Promise<{
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-animate-member-'))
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

const pick = { timeout: 15_000 }

/** shows a ribbon tab; pressing the one that is already open would hide the ribbon */
async function openTab(page: Page, name: string): Promise<void> {
  const tab = page.locator('.ribbon-tab-scroller .ribbon-tab', { hasText: new RegExp(`^${name}$`) })
  if (!(await tab.getAttribute('class'))?.split(' ').includes('active')) await tab.click(pick)
}

/** the Entrance gallery's drop-down: a narrow window folds the gallery into its group's one button */
async function pickEntrance(page: Page, name: string): Promise<void> {
  const more = page.locator('.ribbon-body button[data-anim-more="entr"]')
  const folded = page.locator('.ribbon-body [data-rbgroup="animEntr"] button.rb-big').first()
  await expect(more.or(folded).first()).toBeVisible(pick)
  if (!(await more.isVisible())) await folded.click(pick)
  await more.click(pick)
  const drop = page.locator('[data-anim-gallery="entr"]')
  await expect(drop).toBeVisible()
  await drop
    .locator('button')
    .filter({ hasText: new RegExp(`^${name}$`) })
    .click(pick)
  await expect(drop).toHaveCount(0)
}

interface Listed {
  name: string
  effect: string
  /** the target is named as a member of the slide's one top-level group */
  member: boolean
}

const listed = (page: Page): Promise<Listed[]> =>
  page.evaluate(async () => {
    const top = (await window.slidesApi.getRenderSlides())?.[0]?.nodes ?? []
    return (await window.slidesApi.getAnimations(0)).map((a) => ({
      name: a.targetName,
      effect: a.effect,
      member: !!a.groupId && a.groupId === top[0]?.sourceId && a.sourceId !== a.groupId,
    }))
  })

type Rgb = [number, number, number]

/** the colour the preview draws at points of the slide (EMU); null when no preview is up */
const previewAt = (page: Page, points: Array<[number, number]>): Promise<Rgb[] | null> =>
  page.evaluate(
    ({ points, w, h }) => {
      const canvas = document.querySelector<HTMLCanvasElement>('.anim-preview-overlay canvas')
      const ctx = canvas?.getContext('2d')
      if (!canvas || !ctx) return null
      return points.map(([x, y]) => {
        const d = ctx.getImageData(
          Math.round((x / w) * canvas.width),
          Math.round((y / h) * canvas.height),
          1,
          1,
        ).data
        return [d[0]!, d[1]!, d[2]!] as [number, number, number]
      })
    },
    { points, w: SLIDE_W, h: SLIDE_H },
  )

const isRed = ([r, g, b]: Rgb) => r > 150 && g < 60 && b < 60
const isGreen = ([r, g, b]: Rgb) => g > 130 && r < 60 && b < 130
const isBlue = ([r, g, b]: Rgb) => b > 150 && r < 110 && g < 150

async function finish(app: ElectronApplication, dir: string): Promise<void> {
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

test('an effect on a shape two groups deep is listed and plays on that shape alone along the slide; with a member selected the Animations tab animates the top-level group', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await open()
  try {
    await expect
      .poll(() => listed(page), pick)
      .toEqual([{ name: 'Deep', effect: 'flyIn', member: true }])

    await openTab(page, 'Animations')
    await page
      .locator('.ribbon-body button.rb-split')
      .filter({ hasText: /^Preview$/ })
      .locator('.rb-split-main')
      .click(pick)
    // The overlay is first drawn as the slide stands; then Deep comes in from the slide's
    // left at its own height and crosses the gap between Solo and Inner. Were it moved
    // along the axes of its turned group, it would come from above and never be there.
    const points = [GAP_AT, DEEP_AT, TWIN_AT, SOLO_AT]
    let crossing: Rgb[] | null = null
    await expect
      .poll(
        async () => {
          const at = await previewAt(page, points)
          if (at && isRed(at[0]!)) crossing = at
          return !!crossing
        },
        { timeout: 20_000, intervals: [40] },
      )
      .toBe(true)
    const [, deepPlace, twin, solo] = crossing!
    // it has not reached its place yet, and the others have not moved
    expect(isRed(deepPlace!)).toBe(false)
    expect(isGreen(twin!)).toBe(true)
    expect(isBlue(solo!)).toBe(true)
    await expect(page.locator('.anim-preview-overlay')).toHaveCount(0, { timeout: 30_000 })

    // The first click takes the outer group; the next one, past the double-click time, the
    // shape under the pointer, through the group it sits in
    const at = await slidePoint(page, ...TWIN_CLICK)
    await page.mouse.click(...at)
    await page.waitForTimeout(700)
    await page.mouse.click(...at)
    await page.waitForTimeout(300)
    await openTab(page, 'Animations')
    await pickEntrance(page, 'Wheel')
    await expect
      .poll(() => listed(page), pick)
      .toEqual([
        { name: 'Deep', effect: 'flyIn', member: true },
        { name: 'Outer', effect: 'wheel', member: false },
      ])
    // AutoPreview plays the new effect, then lets go of the slide
    await expect(page.locator('.anim-preview-overlay')).toHaveCount(0, { timeout: 30_000 })
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-animate-group-member.png' })

    const trigger = page.locator('.ribbon-body button').filter({ hasText: /^Trigger$/ })
    const folded = page.locator('.ribbon-body [data-rbgroup="animAdvanced"] button.rb-big')
    await expect(trigger.or(folded).first()).toBeVisible(pick)
    if (!(await trigger.first().isVisible())) await folded.first().click(pick)
    await trigger.first().click(pick)
    await expect(page.locator('.rb-drop [data-testid="anim-trigger-menu"] button')).toHaveText([
      'Outer',
    ])

    const xml = await savedSlide(page, pptx)
    const timing = /<p:timing>[\s\S]*<\/p:timing>/.exec(xml)![0]
    expect(timing).toMatch(/presetID="21" presetClass="entr"[\s\S]*?<p:spTgt spid="10"\/>/)
    // the file's effect on Deep went through the edit as it was, and the shapes were not touched
    const ids = (s: string) => s.replace(/(<p:cTn id=")\d+/g, '$1')
    expect(ids(timing)).toContain(ids(DEEP_EFFECT))
    expect(new Set([...timing.matchAll(/<p:spTgt spid="(\d+)"/g)].map((m) => m[1]))).toEqual(
      new Set(['13', '10']),
    )
    for (const kept of [SOLO, DEEP, TWIN, INNER_XFRM, OUTER_XFRM]) expect(xml).toContain(kept)

    // one undo step, through the window; the first click may only close the open menu
    const blank = await slidePoint(page, 300000, 300000)
    await page.mouse.click(...blank)
    await page.waitForTimeout(700)
    await page.mouse.click(...blank)
    await page.keyboard.press('ControlOrMeta+z')
    await expect
      .poll(() => listed(page), pick)
      .toEqual([{ name: 'Deep', effect: 'flyIn', member: true }])
    const undone = await savedSlide(page, pptx)
    expect(undone).not.toContain('<p:spTgt spid="10"/>')
    expect(ids(undone)).toContain(ids(DEEP_EFFECT))
  } finally {
    await finish(app, dir)
  }
})
