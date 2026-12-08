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
 * Shape Effects and Text Effects under PowerPoint's categories, Merge Shapes,
 * Reroute Connectors and Format Text Effects, each read back from the saved file.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PNG = Buffer.from(
  'iVBORw0KGgoAAAANSUhEUgAAAAQAAAADCAIAAAA7ljmRAAAAMElEQVR42mM8YaOhUSHi80buza48hoqKil+/fomIiGwJWMD0KCDlTZ2ekVHPm54bAE1bEfKeOzooAAAAAElFTkSuQmCC',
  'base64',
)

const box = (id: number, x: number, y: number, word: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Box ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="1371600" cy="914400"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>' +
  '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"/>' +
  `<a:t>${word}</a:t></a:r></a:p></p:txBody></p:sp>`

// one box over the slide centre
const ONE = box(4, 3886200, 2114550, 'word')
// two boxes that overlap by half
const OVERLAP = box(4, 3429000, 1885950, 'one') + box(5, 4114800, 2343150, 'two')
// two boxes side by side, joined top to top
const JOINED =
  box(4, 914400, 2114550, 'one') +
  box(5, 5486400, 2114550, 'two') +
  '<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="6" name="Link"/><p:cNvCxnSpPr>' +
  '<a:stCxn id="4" idx="0"/><a:endCxn id="5" idx="0"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>' +
  '<p:spPr><a:xfrm><a:off x="1600200" y="2114550"/><a:ext cx="4572000" cy="0"/></a:xfrm>' +
  '<a:prstGeom prst="line"><a:avLst/></a:prstGeom>' +
  '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></p:spPr></p:cxnSp>'

const bare = (id: number, prst: string, x: number, y: number, cx: number, cy: number) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="Bare ${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
  `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>` +
  '<a:solidFill><a:srgbClr val="ED7D31"/></a:solidFill></p:spPr></p:sp>'

const link = (id: number, ends: string, x: number, y: number, cx: number, cy: number) =>
  `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="Link ${id}"/><p:cNvCxnSpPr>${ends}` +
  '</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>' +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
  '<a:prstGeom prst="line"><a:avLst/></a:prstGeom>' +
  '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></p:spPr></p:cxnSp>'

// a picture four inches wide, and a text-less box over its right half that reaches past it above and below
const PHOTO =
  '<p:pic><p:nvPicPr><p:cNvPr id="4" name="Photo" descr="A photo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
  '<p:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
  '<p:spPr><a:xfrm><a:off x="1828800" y="1371600"/><a:ext cx="3657600" cy="1828800"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>' +
  bare(5, 'rect', 3657600, 914400, 1828800, 2743200)
// a triangle joined from its apex to the top of a box below and to the right of it
const TRIANGLE =
  bare(4, 'triangle', 914400, 914400, 1371600, 914400) +
  bare(5, 'rect', 5486400, 3200400, 1371600, 914400) +
  link(6, '<a:stCxn id="4" idx="0"/><a:endCxn id="5" idx="0"/>', 1600200, 914400, 4572000, 2286000)
// a group turned 30 degrees: two boxes and a connector from the top of the first to the bottom of the second
const TURNED =
  '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="30" name="Turned"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm rot="1800000"><a:off x="914400" y="914400"/><a:ext cx="4114800" cy="2743200"/>' +
  '<a:chOff x="914400" y="914400"/><a:chExt cx="4114800" cy="2743200"/></a:xfrm></p:grpSpPr>' +
  bare(10, 'rect', 914400, 914400, 1371600, 914400) +
  bare(11, 'rect', 3657600, 2743200, 1371600, 914400) +
  link(
    50,
    '<a:stCxn id="10" idx="0"/><a:endCxn id="11" idx="2"/>',
    1600200,
    914400,
    2743200,
    2743200,
  ).replace('w="12700"', 'w="57150"') +
  '</p:grpSp>'
// a box and a connector that is joined to nothing
const LOOSE =
  bare(4, 'rect', 914400, 914400, 1371600, 914400) + link(6, '', 3657600, 3200400, 1828800, 0)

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
  return [r.x + (x / 9144000) * r.w, r.y + (y / 5143500) * r.h]
}

async function buildPptx(path: string, objects: string): Promise<void> {
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    `<p:nvGrpSpPr/><p:grpSpPr/>${objects}</p:spTree></p:cSld></p:sld>`
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="png" ContentType="image/png"/>' +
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
      '<p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="slides/slide1.xml"/>` +
      '</Relationships>',
  )
  zip.file('ppt/slides/slide1.xml', slide)
  zip.file(
    'ppt/slides/_rels/slide1.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/image" Target="../media/image1.png"/>` +
      '</Relationships>',
  )
  zip.file('ppt/media/image1.png', PNG)
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function openDeck(objects: string): Promise<{
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-effects-merge-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx, objects)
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
  return { app, page, dir, pptx }
}

const slideXml = async (page: Page, pptx: string): Promise<string> => {
  await page.evaluate(() => window.slidesApi.save())
  const zip = await JSZip.loadAsync(await readFile(pptx))
  return zip.file('ppt/slides/slide1.xml')!.async('string')
}
const count = (xml: string, re: RegExp) => xml.match(re)?.length ?? 0

/**
 * A ribbon control, whatever the window width: a narrow window folds a tab's
 * groups into one button each, and the control sits in its dropdown.
 */
async function openControl(page: Page, group: string, label: string): Promise<void> {
  const control = page.locator(`.ribbon-body button[aria-label="${label}"]`).first()
  const folded = page.locator(
    `.ribbon-body [data-rbgroup="${group}"] > .ribbon-group-items > .rb-drop-wrap > button.rb-big`,
  )
  await expect(control.or(folded).first()).toBeVisible({ timeout: 15_000 })
  if (!(await control.isVisible())) await folded.first().click({ timeout: 15_000 })
  await control.click({ timeout: 15_000 })
}

async function showTab(page: Page, name: string): Promise<void> {
  const tab = page.locator('.ribbon-tab', { hasText: new RegExp(`^${name}$`) })
  await expect(tab).toBeVisible({ timeout: 15_000 })
  if (!(await tab.evaluate((el) => el.classList.contains('active')))) await tab.click()
}

const pick = { timeout: 15_000 }
const finish = async (app: ElectronApplication, dir: string) => {
  // an unsaved deck asks before closing, and nobody answers
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

/** One pick of an effects gallery: its category row, then the item under it. */
async function pickEffect(page: Page, category: string, item: string): Promise<void> {
  await page.locator('.rb-pic-effects .rb-sub-trigger', { hasText: category }).click(pick)
  await page
    .locator('.rb-fx-items button', { hasText: new RegExp(`^${item}$`) })
    .first()
    .click(pick)
}

test("Shape Effects lists PowerPoint's seven categories; Bevel, 3-D Rotation and a Preset are written as sp3d and scene3d", async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(ONE)
  try {
    await page.locator('.stage-wrap').first().click()
    await showTab(page, 'Shape Format')

    await openControl(page, 'shpStyles', 'Shape Effects')
    await expect(page.locator('.rb-pic-effects .rb-sub-label')).toHaveText([
      'Preset',
      'Shadow',
      'Reflection',
      'Glow',
      'Soft Edges',
      'Bevel',
      '3-D Rotation',
    ])
    await pickEffect(page, 'Bevel', 'Soft Round')
    await expect
      .poll(() => slideXml(page, pptx))
      .toContain(
        '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
          '<a:sp3d><a:bevelT w="152400" h="50800" prst="softRound"/></a:sp3d></p:spPr>',
      )

    await openControl(page, 'shpStyles', 'Shape Effects')
    await pickEffect(page, '3-D Rotation', 'Isometric Left Down')
    await expect.poll(() => slideXml(page, pptx)).toContain('<a:camera prst="isometricLeftDown"/>')
    expect(await slideXml(page, pptx)).toContain('prst="softRound"')

    await page.evaluate(() => window.slidesApi.undo())
    expect(await slideXml(page, pptx)).toContain('<a:camera prst="orthographicFront"/>')

    await openControl(page, 'shpStyles', 'Shape Effects')
    await pickEffect(page, 'Preset', 'Preset 1')
    await expect
      .poll(() => slideXml(page, pptx))
      .toContain(
        '<a:effectLst><a:outerShdw blurRad="107950" dist="12700" dir="5400000" algn="ctr"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>' +
          '<a:scene3d><a:camera prst="orthographicFront"><a:rot lat="0" lon="0" rev="0"/></a:camera>' +
          '<a:lightRig rig="soft" dir="t"><a:rot lat="0" lon="0" rev="0"/></a:lightRig></a:scene3d>' +
          '<a:sp3d contourW="44450" prstMaterial="matte"><a:bevelT w="63500" h="63500" prst="artDeco"/>' +
          '<a:contourClr><a:srgbClr val="FFFFFF"/></a:contourClr></a:sp3d>',
      )

    // None takes the 3-D part away; the preset's shadow stays, as in PowerPoint
    await openControl(page, 'shpStyles', 'Shape Effects')
    await pickEffect(page, 'Preset', 'None')
    await expect.poll(() => slideXml(page, pptx)).not.toMatch(/a:sp3d|a:scene3d/)
    expect(await slideXml(page, pptx)).toContain('<a:outerShdw blurRad="107950"')

    // the Options row opens the pane on that section
    await openControl(page, 'shpStyles', 'Shape Effects')
    await page.locator('.rb-pic-effects .rb-sub-trigger', { hasText: '3-D Rotation' }).click(pick)
    await page
      .locator('.rb-fx-items button', { hasText: /^3-D Rotation Options\u2026$/ })
      .click(pick)
    await expect(page.locator('.fp-subtab.active')).toHaveText('Effects', pick)
    await expect(page.locator('.fp-sec', { hasText: '3-D Rotation' })).toBeVisible(pick)
  } finally {
    await finish(app, dir)
  }
})

const stagePixels = async (page: Page): Promise<string> => {
  // park the pointer off the stage so no hover outline is in the picture
  await page.mouse.move(4, 4)
  return page.evaluate(() =>
    [...document.querySelectorAll<HTMLCanvasElement>('.stage-wrap canvas')]
      .map((c) => c.toDataURL())
      .join('|'),
  )
}

test("Transform lists PowerPoint's kinds in its order; Square, Circle, Button, the rings and Fade Up/Down are drawn and written", async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck(ONE)
  try {
    await page.locator('.stage-wrap').first().click()
    await showTab(page, 'Shape Format')
    const flat = await stagePixels(page)
    const seen = new Set([flat])

    await openControl(page, 'shpWordArt', 'Text Effects')
    await page.locator('.rb-pic-effects .rb-sub-trigger', { hasText: 'Transform' }).click(pick)
    const grid = page.locator('.rb-fx-items .rb-pic-effects-grid button')
    await expect(grid.filter({ hasText: /^Fade Down$/ })).toBeVisible(pick)
    const labels = await grid.allTextContents()
    expect(labels.slice(labels.indexOf('Arch Up'))).toEqual([
      'Arch Up',
      'Arch Down',
      'Circle',
      'Button',
      'Square',
      'Stop',
      'Triangle Up',
      'Triangle Down',
      'Chevron Up',
      'Chevron Down',
      'Ring Inside',
      'Ring Outside',
      'Arch Up',
      'Arch Down',
      'Circle',
      'Button',
      'Curve Up',
      'Curve Down',
      'Can Up',
      'Can Down',
      'Wave 1',
      'Wave 2',
      'Double Wave 1',
      'Double Wave 2',
      'Inflate',
      'Deflate',
      'Inflate Bottom',
      'Deflate Bottom',
      'Inflate Top',
      'Deflate Top',
      'Deflate Inflate',
      'Deflate Inflate Deflate',
      'Fade Right',
      'Fade Left',
      'Fade Up',
      'Fade Down',
      'Slant Up',
      'Slant Down',
      'Cascade Up',
      'Cascade Down',
    ])
    for (const [i, [item, prst]] of (
      [
        ['Square', 'textPlain'],
        ['Circle', 'textCircle'],
        ['Button', 'textButton'],
        ['Ring Inside', 'textRingInside'],
        ['Ring Outside', 'textRingOutside'],
        ['Fade Up', 'textFadeUp'],
        ['Fade Down', 'textFadeDown'],
      ] as const
    ).entries()) {
      // the gallery is still open from the listing for the first pick
      if (i === 0) await grid.filter({ hasText: new RegExp(`^${item}$`) }).click(pick)
      else {
        await openControl(page, 'shpWordArt', 'Text Effects')
        await pickEffect(page, 'Transform', item)
      }
      await expect
        .poll(() => slideXml(page, pptx))
        .toContain(`<a:prstTxWarp prst="${prst}"><a:avLst/></a:prstTxWarp>`)
      // each kind paints the text its own way
      await expect.poll(async () => seen.has(await stagePixels(page)), pick).toBe(false)
      seen.add(await stagePixels(page))
    }

    await page.evaluate(() => window.slidesApi.undo())
    await expect.poll(() => slideXml(page, pptx)).toContain('prst="textFadeUp"')
    await openControl(page, 'shpWordArt', 'Text Effects')
    await page.locator('.rb-pic-effects .rb-sub-trigger', { hasText: 'Transform' }).click(pick)
    await page
      .locator('.rb-fx-items button', { hasText: /^No Transform$/ })
      .last()
      .click(pick)
    await expect.poll(() => slideXml(page, pptx)).not.toContain('prstTxWarp')
    await expect.poll(() => stagePixels(page), pick).toBe(flat)
  } finally {
    await finish(app, dir)
  }
})

test('a transform the file came with keeps its adjust values when the text gets another effect', async () => {
  test.setTimeout(180_000)
  const warp =
    '<a:prstTxWarp prst="textButtonPour"><a:avLst><a:gd name="adj1" fmla="val 9600000"/>' +
    '<a:gd name="adj2" fmla="val 60000"/></a:avLst></a:prstTxWarp>'
  const { app, page, dir, pptx } = await openDeck(
    ONE.replace('<a:bodyPr/>', `<a:bodyPr>${warp}</a:bodyPr>`),
  )
  try {
    await page.locator('.stage-wrap').first().click()
    await showTab(page, 'Shape Format')
    await openControl(page, 'shpWordArt', 'Text Effects')
    await pickEffect(page, 'Glow', 'Glow: 5 point; Accent color 1')
    await expect.poll(() => slideXml(page, pptx)).toContain('<a:glow rad="63500">')
    expect(await slideXml(page, pptx)).toContain(`<a:bodyPr>${warp}</a:bodyPr>`)
  } finally {
    await finish(app, dir)
  }
})

test('Text Effects writes a glow into the runs and a transform and 3-D rotation into the text body', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(ONE)
  try {
    await page.locator('.stage-wrap').first().click()
    await showTab(page, 'Shape Format')

    await openControl(page, 'shpWordArt', 'Text Effects')
    await expect(page.locator('.rb-pic-effects .rb-sub-label')).toHaveText([
      'Shadow',
      'Reflection',
      'Glow',
      'Bevel',
      '3-D Rotation',
      'Transform',
    ])
    await pickEffect(page, 'Glow', 'Glow: 5 point; Accent color 1')
    await expect
      .poll(() => slideXml(page, pptx))
      .toMatch(
        /<a:rPr [^>]*><a:effectLst><a:glow rad="63500"><a:schemeClr val="accent1"><a:satMod val="175000"\/><a:alpha val="40000"\/><\/a:schemeClr><\/a:glow>/,
      )

    await openControl(page, 'shpWordArt', 'Text Effects')
    await pickEffect(page, 'Transform', 'Arch Up')
    await expect
      .poll(() => slideXml(page, pptx))
      .toMatch(/<a:bodyPr[^>]*><a:prstTxWarp prst="textArchUp"><a:avLst\/><\/a:prstTxWarp>/)

    await openControl(page, 'shpWordArt', 'Text Effects')
    await pickEffect(page, '3-D Rotation', 'Perspective Relaxed')
    await expect
      .poll(() => slideXml(page, pptx))
      .toMatch(
        /<\/a:prstTxWarp><a:scene3d><a:camera prst="perspectiveRelaxed"\/>.*<\/a:scene3d><\/a:bodyPr>/,
      )
    // the shape itself is untouched
    expect(await slideXml(page, pptx)).not.toMatch(/<a:scene3d>(?:(?!<\/p:spPr>).)*<\/p:spPr>/)

    // three picks, three undo steps
    for (let i = 0; i < 3; i++) await page.evaluate(() => window.slidesApi.undo())
    expect(await slideXml(page, pptx)).not.toMatch(/a:glow|prstTxWarp|scene3d/)
  } finally {
    await finish(app, dir)
  }
})

test("Merge Shapes > Union turns two selected shapes into one custom shape with the first shape's fill, and Undo brings both back", async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(OVERLAP)
  try {
    // a click on the slide beside the shapes: on a shape's word it would start editing its text
    const stage = page.locator('.stage-wrap').first()
    const area = (await stage.boundingBox())!
    await stage.click({ position: { x: area.width * 0.3, y: area.height / 2 } })
    await page.keyboard.press('ControlOrMeta+a')
    await showTab(page, 'Shape Format')
    await openControl(page, 'shpNone', 'Merge Shapes')
    await expect(page.locator('.rb-drop .rb-menu button')).toHaveText([
      'Union',
      'Combine',
      'Fragment',
      'Intersect',
      'Subtract',
    ])
    await page.locator('.rb-drop .rb-menu button', { hasText: /^Union$/ }).click(pick)
    await expect.poll(async () => count(await slideXml(page, pptx), /<p:sp>/g)).toBe(1)
    const xml = await slideXml(page, pptx)
    expect(xml).toMatch(/<a:custGeom>.*<a:path w="2057400" h="1371600">/)
    expect(xml).toContain('<a:off x="3429000" y="1885950"/><a:ext cx="2057400" cy="1371600"/>')
    expect(xml).toContain('<a:srgbClr val="4472C4"/>')

    await page.evaluate(() => window.slidesApi.undo())
    const back = await slideXml(page, pptx)
    expect(count(back, /<p:sp>/g)).toBe(2)
    expect(back).not.toContain('a:custGeom')
  } finally {
    await finish(app, dir)
  }
})

test('Edit Shape > Reroute Connectors moves a connector to the nearest sides of the two shapes it joins', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(JOINED)
  try {
    await page.locator('.stage-wrap').first().click()
    await page.keyboard.press('ControlOrMeta+a')
    await showTab(page, 'Shape Format')
    await openControl(page, 'shpNone', 'Edit Shape')
    await expect(page.locator('.rb-drop.rb-menu button')).toHaveText([
      'Change Shape',
      'Edit Points',
      'Reroute Connectors',
    ])
    await page.locator('.rb-drop.rb-menu button', { hasText: /^Reroute Connectors$/ }).click(pick)
    await expect
      .poll(() => slideXml(page, pptx))
      .toContain('<a:stCxn id="4" idx="3"/><a:endCxn id="5" idx="1"/>')
    // right edge of the first box to the left edge of the second, at their middle
    expect(await slideXml(page, pptx)).toContain(
      '<a:off x="2286000" y="2571750"/><a:ext cx="3200400" cy="0"/>',
    )
    await page.evaluate(() => window.slidesApi.undo())
    expect(await slideXml(page, pptx)).toContain(
      '<a:stCxn id="4" idx="0"/><a:endCxn id="5" idx="0"/>',
    )
  } finally {
    await finish(app, dir)
  }
})

test('Merge Shapes > Intersect with a picture selected first leaves the picture, clipped to the common area with its image in place', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(PHOTO)
  try {
    // the picture where the box does not cover it, then the box where it reaches above the picture
    await page.mouse.click(...(await slidePoint(page, 2286000, 2286000)))
    await page.keyboard.down('Shift')
    await page.mouse.click(...(await slidePoint(page, 4572000, 1143000)))
    await page.keyboard.up('Shift')
    await showTab(page, 'Shape Format')
    await openControl(page, 'shpNone', 'Merge Shapes')
    await page.locator('.rb-drop .rb-menu button', { hasText: /^Intersect$/ }).click(pick)
    await expect.poll(async () => count(await slideXml(page, pptx), /<p:sp>/g)).toBe(0)
    const xml = await slideXml(page, pptx)
    expect(count(xml, /<p:pic>/g)).toBe(1)
    expect(xml).toContain('descr="A photo"')
    expect(xml).toContain('<a:blip r:embed="rId1"/><a:srcRect l="50000"/>')
    expect(xml).toContain('<a:off x="3657600" y="1371600"/><a:ext cx="1828800" cy="1828800"/>')
    expect(xml).toMatch(/<p:pic>.*<a:custGeom>.*<a:path w="1828800" h="1828800">.*<\/p:pic>/)

    await page.evaluate(() => window.slidesApi.undo())
    const back = await slideXml(page, pptx)
    expect(count(back, /<p:sp>/g)).toBe(1)
    expect(back).not.toContain('a:custGeom')
    expect(back).not.toContain('a:srcRect')
  } finally {
    await finish(app, dir)
  }
})

test('Reroute Connectors joins a triangle at the corner nearest the other shape, and is off for a connector joined to nothing', async () => {
  test.setTimeout(240_000)
  const first = await openDeck(TRIANGLE)
  try {
    const { page, pptx } = first
    // the top right of the slide, clear of the shapes and of the connector
    await page.mouse.click(...(await slidePoint(page, 7772400, 685800)))
    await page.keyboard.press('ControlOrMeta+a')
    await showTab(page, 'Shape Format')
    await openControl(page, 'shpNone', 'Edit Shape')
    await page.locator('.rb-drop.rb-menu button', { hasText: /^Reroute Connectors$/ }).click(pick)
    // a triangle's sites: apex, left edge, bottom left, bottom, bottom right, right edge
    await expect
      .poll(() => slideXml(page, pptx))
      .toContain('<a:stCxn id="4" idx="4"/><a:endCxn id="5" idx="1"/>')
    expect(await slideXml(page, pptx)).toContain(
      '<a:off x="2286000" y="1828800"/><a:ext cx="3200400" cy="1828800"/>',
    )
    await page.evaluate(() => window.slidesApi.undo())
    expect(await slideXml(page, pptx)).toContain(
      '<a:stCxn id="4" idx="0"/><a:endCxn id="5" idx="0"/>',
    )
  } finally {
    await finish(first.app, first.dir)
  }

  const second = await openDeck(LOOSE)
  try {
    const { page } = second
    await page.mouse.click(...(await slidePoint(page, 7772400, 685800)))
    await page.keyboard.press('ControlOrMeta+a')
    await showTab(page, 'Shape Format')
    // nothing under Edit Shape applies to a box and a loose connector, so the button itself is off
    const control = page.locator('.ribbon-body button[aria-label="Edit Shape"]').first()
    const folded = page
      .locator(
        '.ribbon-body [data-rbgroup="shpNone"] > .ribbon-group-items > .rb-drop-wrap > button.rb-big',
      )
      .first()
    await expect(control.or(folded).first()).toBeVisible(pick)
    const wasFolded = !(await control.isVisible())
    if (wasFolded) await folded.click(pick)
    await expect(control).toBeDisabled()
    await expect(
      page.locator('.ribbon-body button[aria-label="Merge Shapes"]').first(),
    ).toBeDisabled()
    if (wasFolded) await folded.click(pick)
  } finally {
    await finish(second.app, second.dir)
  }
})

test('Reroute Connectors on a connector inside a turned group picks the nearest sides in the group and keeps the connector on them', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(TURNED)
  try {
    // the middle of the connector is the middle of the group however it is turned:
    // the first click takes the group, the second the connector under the pointer
    const middle = await slidePoint(page, 2971800, 2286000)
    await page.mouse.click(...middle)
    await page.mouse.click(...middle)
    await showTab(page, 'Shape Format')
    await openControl(page, 'shpNone', 'Edit Shape')
    await page.locator('.rb-drop.rb-menu button', { hasText: /^Reroute Connectors$/ }).click(pick)
    await expect
      .poll(() => slideXml(page, pptx))
      .toContain('<a:stCxn id="10" idx="3"/><a:endCxn id="11" idx="1"/>')
    const xml = await slideXml(page, pptx)
    // right edge of the first box to the left edge of the second, in the group's own space
    expect(xml).toContain('<a:off x="2286000" y="1371600"/><a:ext cx="1371600" cy="1828800"/>')
    expect(xml).toContain(
      '<a:xfrm rot="1800000"><a:off x="914400" y="914400"/><a:ext cx="4114800" cy="2743200"/>',
    )
    await page.screenshot({
      path: 'e2e/artifacts/screenshots/slides-reroute-in-turned-group.png',
    })
    await page.evaluate(() => window.slidesApi.undo())
    expect(await slideXml(page, pptx)).toContain(
      '<a:stCxn id="10" idx="0"/><a:endCxn id="11" idx="2"/>',
    )
  } finally {
    await finish(app, dir)
  }
})

test('right-clicking in text being edited offers Format Text Effects, which opens the pane on Text Options > Effects', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(ONE)
  try {
    const stage = page.locator('.stage-wrap').first()
    await stage.click()
    await stage.click({ button: 'right' })
    const items = page.locator('.ctx-menu .ctx-item')
    await items.filter({ hasText: /^Edit Text$/ }).click(pick)
    await stage.click({ button: 'right' })
    await expect(items.filter({ hasText: /^Exit Edit Text$/ })).toBeVisible(pick)
    const names = await items.allTextContents()
    const at = names.findIndex((n) => n.startsWith('Format Text Effects'))
    expect(at).toBeGreaterThan(0)
    expect(names[at + 1]).toMatch(/^Format /)
    await items.nth(at).click(pick)

    await expect(page.locator('.fp-tab.active')).toHaveText('Text Options', pick)
    await expect(page.locator('.fp-subtab.active')).toHaveText('Effects', pick)
    const shadow = page.locator('.fp-prow', { hasText: 'Presets' }).first()
    await shadow.locator('button').first().click(pick)
    await page.getByRole('option', { name: 'Offset: Bottom', exact: true }).click(pick)
    await expect
      .poll(() => slideXml(page, pptx))
      .toMatch(/<a:rPr [^>]*><a:effectLst><a:outerShdw [^>]*dir="5400000"/)
  } finally {
    await finish(app, dir)
  }
})
