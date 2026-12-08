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
 * The Entrance, Emphasis and Exit galleries of the Animations tab offer
 * PowerPoint's effects under its names: the first few on the ribbon, the rest
 * in each gallery's drop-down. A chosen effect is saved the way PowerPoint
 * writes it, and an effect a file wrote its own way is kept through edits made
 * here. Every control is reached at any window width.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const box = (id: number, name: string, x: number): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="1143000"/><a:ext cx="2743200" cy="2286000"/></a:xfrm>` +
  '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
  '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>' +
  '</p:sp>'

const textBox = (id: number, name: string, text: string): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
  '<p:spPr><a:xfrm><a:off x="1143000" y="3771900"/><a:ext cx="2743200" cy="685800"/></a:xfrm>' +
  '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="FFE699"/></a:solidFill></p:spPr>' +
  `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></p:txBody>` +
  '</p:sp>'

const KEPT_TIMING =
  '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>' +
  '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>' +
  '<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>' +
  '<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>' +
  '<p:par><p:cTn id="5" presetID="3" presetClass="entr" presetSubtype="5" fill="hold" grpId="0" nodeType="clickEffect">' +
  '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:iterate type="lt"><p:tmPct val="0"/></p:iterate><p:childTnLst>' +
  '<p:set><p:cBhvr><p:cTn id="6" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>' +
  '<p:tgtEl><p:spTgt spid="5"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>' +
  '<p:to><p:strVal val="visible"/></p:to></p:set>' +
  '<p:animEffect transition="in" filter="blinds(vertical)"><p:cBhvr><p:cTn id="7" dur="500"/>' +
  '<p:tgtEl><p:spTgt spid="5"/></p:tgtEl></p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par>' +
  '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn>' +
  '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>' +
  '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>' +
  '</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>' +
  '<p:bldLst><p:bldP spid="5" grpId="0" animBg="1"/></p:bldLst></p:timing>'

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
      '<p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="slides/slide1.xml"/>` +
      '</Relationships>',
  )
  zip.file(
    'ppt/slides/slide1.xml',
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
      '<p:nvGrpSpPr/><p:grpSpPr/>' +
      box(4, 'First box', 1143000) +
      box(5, 'Kept box', 4572000) +
      textBox(6, 'Caption', 'Wave') +
      `</p:spTree></p:cSld>${KEPT_TIMING}</p:sld>`,
  )
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function openDeck(): Promise<{
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-anim-galleries-'))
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
  return { app, page, dir, pptx }
}

/** a deck left unsaved asks before closing, and nobody answers: the process is ended instead */
async function endDeck(app: ElectronApplication, dir: string): Promise<void> {
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

async function savedSlide(page: Page, pptx: string, n: number): Promise<string> {
  expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
  const zip = await JSZip.loadAsync(await readFile(pptx))
  return zip.file(`ppt/slides/slide${n}.xml`)!.async('string')
}

/** clicks the middle of the slide's nth object; the stage is the slide plus an equal margin on every side */
async function clickObject(page: Page, index: number): Promise<void> {
  const at = await page.evaluate(async (index) => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const stage = [...document.querySelectorAll('.stage-wrap .konvajs-content')]
      .map((el) => el.getBoundingClientRect())
      .sort((a, b) => b.width - a.width)[0]
    const node = slide?.nodes[index]
    if (!slide || !stage || !node) return null
    const scale = (stage.width - stage.height) / (slide.widthPx - slide.heightPx)
    const margin = (stage.width - scale * slide.widthPx) / 2
    return {
      x: stage.x + margin + (node.box.x + node.box.w / 2) * scale,
      y: stage.y + margin + (node.box.y + node.box.h / 2) * scale,
    }
  }, index)
  expect(at).not.toBeNull()
  await page.mouse.click(at!.x, at!.y)
}

/** selects the nth object; the stage may still be settling into the window when the deck opens */
async function selectObject(page: Page, index: number): Promise<void> {
  const formatTab = page.locator('.ribbon-tab').filter({ hasText: /Format$/ })
  await expect(async () => {
    await clickObject(page, index)
    await expect(formatTab).toHaveCount(1, { timeout: 1_000 })
  }).toPass({ timeout: 20_000 })
}

const openTab = (page: Page, name: string): Promise<void> =>
  page
    .locator('.ribbon-tab')
    .filter({ hasText: new RegExp(`^${name}$`) })
    .click({ timeout: 15_000 })

/** a ribbon control that a narrow window may have folded into its group's one button */
async function ribbonControl(page: Page, group: string, label: RegExp) {
  const control = page.locator('.ribbon-body button').filter({ hasText: label }).first()
  const folded = page.locator(`.ribbon-body [data-rbgroup="${group}"] button.rb-big`).first()
  await expect(control.or(folded).first()).toBeVisible({ timeout: 15_000 })
  if (!(await control.isVisible())) await folded.click({ timeout: 15_000 })
  return control
}

type Gallery = 'entr' | 'emph' | 'exit'
const GROUP: Record<Gallery, string> = { entr: 'animEntr', emph: 'animEmph', exit: 'animExit' }

/** opens a gallery's drop-down: the ribbon itself shows only its first few effects */
async function openGallery(page: Page, gallery: Gallery) {
  const more = page.locator(`.ribbon-body button[data-anim-more="${gallery}"]`)
  const folded = page
    .locator(`.ribbon-body [data-rbgroup="${GROUP[gallery]}"] button.rb-big`)
    .first()
  await expect(more.or(folded).first()).toBeVisible({ timeout: 15_000 })
  if (!(await more.isVisible())) await folded.click({ timeout: 15_000 })
  await more.click({ timeout: 15_000 })
  const drop = page.locator(`[data-anim-gallery="${gallery}"]`)
  await expect(drop).toBeVisible()
  return drop
}

async function pickEffect(page: Page, gallery: Gallery, name: string): Promise<void> {
  const drop = await openGallery(page, gallery)
  await drop
    .locator('button')
    .filter({ hasText: new RegExp(`^${name}$`) })
    .click({ timeout: 15_000 })
  await expect(drop).toHaveCount(0)
}

const effects = (page: Page): Promise<string[]> =>
  page.evaluate(async () =>
    (await window.slidesApi.getAnimations(0)).map((a) => `${a.targetName}:${a.effect}`),
  )

const previewOverlay = (page: Page) => page.locator('.anim-preview-overlay')

test("the galleries offer PowerPoint's effects; a chosen one is saved as PowerPoint writes it, and an effect the file wrote its own way is kept", async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    // the file's Blinds runs vertically, which is not what the gallery's Blinds writes: it goes by that name
    await expect.poll(() => effects(page)).toEqual(['Kept box:blinds'])
    await selectObject(page, 0)
    await openTab(page, 'Animations')

    const exit = await openGallery(page, 'exit')
    await expect(exit.locator('.rb-drop-title')).toHaveText([
      'Basic',
      'Subtle',
      'Moderate',
      'Exciting',
    ])
    // a shape with no text: none of the text effects
    await expect(exit.locator('button')).toHaveCount(33)
    await expect(exit.locator('button').first()).toHaveText('Blinds')
    await expect(exit.locator('button').last()).toHaveText('Basic Swivel')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-animation-exit-gallery.png' })
    await page.locator('.ribbon-body button[data-anim-more="exit"]').click({ timeout: 15_000 })
    await expect(exit).toHaveCount(0)

    for (const [gallery, count] of [
      ['entr', 32],
      ['emph', 16],
    ] as const) {
      const drop = await openGallery(page, gallery)
      await expect(drop.locator('.rb-drop-title')).toHaveText([
        'Basic',
        'Subtle',
        'Moderate',
        'Exciting',
      ])
      await expect(drop.locator('button')).toHaveCount(count)
      await page
        .locator(`.ribbon-body button[data-anim-more="${gallery}"]`)
        .click({ timeout: 15_000 })
      await expect(drop).toHaveCount(0)
    }

    await pickEffect(page, 'entr', 'Wheel')
    await expect.poll(() => effects(page)).toEqual(['Kept box:blinds', 'First box:wheel'])
    // AutoPreview plays the effect just applied from its own behaviours, then lets go of the slide
    await expect(page.locator('.anim-preview-overlay.anim-preview-passive')).toHaveCount(1)
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })

    // Add Animation lists the same effects
    for (const kind of ['darken', 'spiralOut']) {
      await (
        await ribbonControl(page, 'animAdvanced', /^Add Animation$/)
      ).click({ timeout: 15_000 })
      await page.locator(`.rb-anim-menu button[data-anim-add="${kind}"]`).click({ timeout: 15_000 })
      await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })
    }
    await expect
      .poll(() => effects(page))
      .toEqual(['Kept box:blinds', 'First box:wheel', 'First box:darken', 'First box:spiralOut'])

    const xml = await savedSlide(page, pptx, 1)
    // Wheel, Darken and Spiral Out with PowerPoint's preset ids and behaviours
    expect(xml).toMatch(
      /presetID="21" presetClass="entr" presetSubtype="1" fill="hold" grpId="\d+"/,
    )
    expect(xml).toContain('<p:animEffect transition="in" filter="wheel(1)">')
    expect(xml).toContain('presetID="24" presetClass="emph" presetSubtype="0"')
    expect(xml).toContain('<p:by><p:hsl h="0" s="-12549" l="-25098"/></p:by>')
    expect(xml).toContain('presetID="15" presetClass="exit" presetSubtype="0"')
    // the file's own Blinds went through three edits of the list untouched
    expect(xml).toContain('presetID="3" presetClass="entr" presetSubtype="5"')
    expect(xml).toContain('filter="blinds(vertical)"')
    expect(xml).not.toContain('filter="blinds(horizontal)"')

    // Preview plays the whole list, the kept effect included, and ends on its own
    await page
      .locator('.ribbon-body button.rb-split')
      .filter({ hasText: /^Preview$/ })
      .locator('.rb-split-main')
      .click({ timeout: 15_000 })
    await expect(previewOverlay(page)).toHaveCount(1)
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 30_000 })
    await expect.poll(() => effects(page)).toHaveLength(4)

    // a text box: Drop, Flip and Whip join Entrance and Exit, the eight text effects Emphasis
    await selectObject(page, 2)
    const entrance = await openGallery(page, 'entr')
    await expect(entrance.locator('button')).toHaveCount(35)
    await expect(entrance.locator('button').last()).toHaveText('Whip')
    await page.locator('.ribbon-body button[data-anim-more="entr"]').click({ timeout: 15_000 })
    const emphasis = await openGallery(page, 'emph')
    await expect(emphasis.locator('button')).toHaveCount(24)
    await expect(emphasis.locator('button').nth(1)).toHaveText('Font Color')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-animation-emphasis-text.png' })
    await emphasis
      .locator('button')
      .filter({ hasText: /^Wave$/ })
      .click({ timeout: 15_000 })
    await expect.poll(async () => (await effects(page)).at(-1)).toBe('Caption:wave')
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })

    // a gallery effect on a shape that has effects joins them, as in PowerPoint for Mac
    await selectObject(page, 0)
    await pickEffect(page, 'emph', 'Blink')
    await expect
      .poll(() => effects(page))
      .toEqual([
        'Kept box:blinds',
        'First box:wheel',
        'First box:darken',
        'First box:spiralOut',
        'Caption:wave',
        'First box:blink',
      ])
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })
    const withText = await savedSlide(page, pptx, 1)
    // Wave and Blink as PowerPoint writes them: Wave a tenth of its length from letter to letter
    expect(withText).toMatch(
      /presetID="34" presetClass="emph" presetSubtype="0" fill="hold" grpId="\d+" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"\/><\/p:stCondLst><p:iterate type="lt"><p:tmPct val="10000"\/>/,
    )
    expect(withText).toContain('<p:animMotion origin="layout" path="M 0.0 0.0 L 0.0 -0.07213"')
    expect(withText).toContain('presetID="35" presetClass="emph" presetSubtype="0"')
    // a shape with a fill animates its background
    expect(withText).toContain('<p:bldP spid="4" grpId="0" animBg="1"/>')

    // the effect just added is the selected one: the next pick takes its place
    await pickEffect(page, 'emph', 'Teeter')
    await expect
      .poll(async () => (await effects(page)).slice(4))
      .toEqual(['Caption:wave', 'First box:teeter'])
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })

    // with a row of the Animation Pane selected a pick changes that row alone, where it is
    await (await ribbonControl(page, 'animAdvanced', /^Animation Pane$/)).click({ timeout: 15_000 })
    const rows = page.locator('.anim-row')
    await expect(rows).toHaveCount(6)
    await rows.nth(2).click({ timeout: 15_000 })
    await expect(rows.nth(2)).toHaveClass(/selected/)
    await pickEffect(page, 'emph', 'Pulse')
    await expect
      .poll(() => effects(page))
      .toEqual([
        'Kept box:blinds',
        'First box:wheel',
        'First box:pulse',
        'First box:spiralOut',
        'Caption:wave',
        'First box:teeter',
      ])
    await expect(rows.nth(2)).toHaveClass(/selected/)
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })

    // rows of two shapes picked with Shift+click: each becomes the new effect where it is
    await rows.nth(4).click({ modifiers: ['Shift'], timeout: 15_000 })
    await expect(page.locator('.anim-row.selected')).toHaveCount(3)
    await pickEffect(page, 'emph', 'Spin')
    await expect
      .poll(() => effects(page))
      .toEqual([
        'Kept box:blinds',
        'First box:wheel',
        'First box:spin',
        'First box:spin',
        'Caption:spin',
        'First box:teeter',
      ])
    await expect(page.locator('.anim-row.selected')).toHaveCount(3)
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })
    // Cmd/Ctrl+click drops one row from the selection; the next pick leaves it alone
    await rows.nth(3).click({ modifiers: ['ControlOrMeta'], timeout: 15_000 })
    await expect(page.locator('.anim-row.selected')).toHaveCount(2)
    await pickEffect(page, 'emph', 'Pulse')
    await expect
      .poll(async () => (await effects(page)).slice(2, 5))
      .toEqual(['First box:pulse', 'First box:spin', 'Caption:pulse'])
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })

    // selecting the shape again lets go of the row: the pick is added
    await selectObject(page, 0)
    await expect(page.locator('.anim-row.selected')).toHaveCount(0)
    await pickEffect(page, 'entr', 'Wheel')
    await expect
      .poll(async () => (await effects(page)).slice(5))
      .toEqual(['First box:teeter', 'First box:wheel'])
  } finally {
    await endDeck(app, dir)
  }
})

test('a pick for several shapes leaves every new row selected; Delete in the Animation Pane takes the selected row alone; the gallery has no None', async () => {
  test.setTimeout(180_000)
  const { app, page, dir } = await openDeck()
  try {
    await selectObject(page, 0)
    await openTab(page, 'Animations')
    await page.keyboard.press('ControlOrMeta+A')
    await pickEffect(page, 'entr', 'Wheel')
    const triggers = () =>
      page.evaluate(async () =>
        (await window.slidesApi.getAnimations(0)).map((a) => `${a.effect}:${a.trigger}`),
      )
    await expect
      .poll(triggers)
      .toEqual(['blinds:onClick', 'wheel:onClick', 'wheel:withPrev', 'wheel:withPrev'])
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })

    await (await ribbonControl(page, 'animAdvanced', /^Animation Pane$/)).click({ timeout: 15_000 })
    const rows = page.locator('.anim-row')
    await expect(rows).toHaveCount(4)
    await expect(page.locator('.anim-row.selected')).toHaveCount(3)
    await expect(rows.nth(0)).not.toHaveClass(/selected/)

    // effects are removed in the pane only
    await expect(
      page.locator('.ribbon-body [data-rbgroup="animEntr"] button').filter({ hasText: /^None$/ }),
    ).toHaveCount(0)
    await rows.nth(2).click({ timeout: 15_000 })
    await expect(page.locator('.anim-row.selected')).toHaveCount(1)
    await page.keyboard.press('Delete')
    await expect.poll(triggers).toEqual(['blinds:onClick', 'wheel:onClick', 'wheel:withPrev'])
    // the row that moved up is the selected one, and the shapes are all still on the slide
    await expect(rows).toHaveCount(3)
    await expect(rows.nth(2)).toHaveClass(/selected/)
    await expect(page.locator('.anim-row.selected')).toHaveCount(1)
    expect(
      await page.evaluate(
        async () => (await window.slidesApi.getRenderSlides())?.[0]?.nodes.length,
      ),
    ).toBe(3)

    // the row's own button does the same
    await rows.nth(2).hover()
    await rows.nth(2).locator('button').last().click({ timeout: 15_000 })
    await expect.poll(triggers).toEqual(['blinds:onClick', 'wheel:onClick'])
    await expect(rows.nth(1)).toHaveClass(/selected/)
  } finally {
    await endDeck(app, dir)
  }
})

test('a pick lets go of the shapes and leaves its rows selected; Delete then takes those rows; Start goes to every selected row; a row picked in the pane lets go of the shape', async () => {
  test.setTimeout(180_000)
  const { app, page, dir } = await openDeck()
  try {
    const formatTab = page.locator('.ribbon-tab').filter({ hasText: /Format$/ })
    const triggers = () =>
      page.evaluate(async () =>
        (await window.slidesApi.getAnimations(0)).map((a) => `${a.effect}:${a.trigger}`),
      )
    const objects = () =>
      page.evaluate(async () => (await window.slidesApi.getRenderSlides())?.[0]?.nodes.length)

    // one shape: the shape is let go of, and Delete right after the pick takes the new effect, not the shape
    await selectObject(page, 0)
    await openTab(page, 'Animations')
    await pickEffect(page, 'entr', 'Wheel')
    await expect.poll(triggers).toEqual(['blinds:onClick', 'wheel:onClick'])
    await expect(formatTab).toHaveCount(0)
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })
    await page.keyboard.press('Delete')
    await expect.poll(triggers).toEqual(['blinds:onClick'])
    expect(await objects()).toBe(3)

    // several shapes: the same, for every new row
    await selectObject(page, 0)
    await page.keyboard.press('ControlOrMeta+A')
    await pickEffect(page, 'entr', 'Wheel')
    await expect
      .poll(triggers)
      .toEqual(['blinds:onClick', 'wheel:onClick', 'wheel:withPrev', 'wheel:withPrev'])
    await expect(formatTab).toHaveCount(0)
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })
    await page.keyboard.press('Delete')
    await expect.poll(triggers).toEqual(['blinds:onClick'])
    expect(await objects()).toBe(3)

    await selectObject(page, 0)
    await page.keyboard.press('ControlOrMeta+A')
    await pickEffect(page, 'entr', 'Wheel')
    await expect
      .poll(triggers)
      .toEqual(['blinds:onClick', 'wheel:onClick', 'wheel:withPrev', 'wheel:withPrev'])
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })

    // with no shape selected the new rows are what the next pick replaces
    await pickEffect(page, 'emph', 'Teeter')
    await expect
      .poll(triggers)
      .toEqual(['blinds:onClick', 'teeter:onClick', 'teeter:withPrev', 'teeter:withPrev'])
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })

    await (await ribbonControl(page, 'animAdvanced', /^Animation Pane$/)).click({ timeout: 15_000 })
    const rows = page.locator('.anim-row')
    await expect(rows).toHaveCount(4)
    await expect(page.locator('.anim-row.selected')).toHaveCount(3)

    const start = page.locator('.ribbon-body .rb-anim-timing .gs-dd-btn').first()
    const folded = page.locator('.ribbon-body [data-rbgroup="animTiming"] button.rb-big').first()
    await expect(start.or(folded).first()).toBeVisible({ timeout: 15_000 })
    if (!(await start.isVisible())) await folded.click({ timeout: 15_000 })
    await start.click({ timeout: 15_000 })
    await page.locator('.gs-dd-pop [role="option"][data-value="afterPrev"]').click({
      timeout: 15_000,
    })
    await expect
      .poll(triggers)
      .toEqual(['blinds:onClick', 'teeter:afterPrev', 'teeter:afterPrev', 'teeter:afterPrev'])
    await expect(page.locator('.anim-row.selected')).toHaveCount(3)

    // a row clicked in the pane has the focus there: Delete takes the row, not a shape
    await rows.nth(3).click({ timeout: 15_000 })
    await expect(page.locator('.anim-row.selected')).toHaveCount(1)
    // a second click leaves it selected
    await rows.nth(3).click({ timeout: 15_000 })
    await expect(page.locator('.anim-row.selected')).toHaveCount(1)
    await page.keyboard.press('Delete')
    await expect.poll(triggers).toEqual(['blinds:onClick', 'teeter:afterPrev', 'teeter:afterPrev'])
    expect(await objects()).toBe(3)

    // a row picked with a shape selected lets go of the shape; with the focus elsewhere Delete still takes the row
    await selectObject(page, 0)
    await rows.nth(1).click({ timeout: 15_000 })
    await expect(page.locator('.anim-row.selected')).toHaveCount(1)
    await expect(formatTab).toHaveCount(0)
    await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur())
    await page.keyboard.press('Delete')
    await expect.poll(triggers).toEqual(['blinds:onClick', 'teeter:afterPrev'])
    expect(await objects()).toBe(3)

    // a shape selected on the slide lets go of the rows, and Delete is the shape's again;
    // another shape than the one just clicked, which a second click so soon would open for typing
    await selectObject(page, 1)
    await expect(page.locator('.anim-row.selected')).toHaveCount(0)
    await page.keyboard.press('Delete')
    await expect.poll(objects).toBe(2)
  } finally {
    await endDeck(app, dir)
  }
})

test('the arrows of a selected row move the selected rows as a block and are off for rows apart; a path picked with rows selected replaces those effects', async () => {
  test.setTimeout(180_000)
  const { app, page, dir } = await openDeck()
  try {
    const list = () =>
      page.evaluate(async () =>
        (await window.slidesApi.getAnimations(0)).map(
          (a) => `${a.effect}${a.paragraph == null ? '' : `/${a.paragraph}`}`,
        ),
      )
    await selectObject(page, 0)
    await openTab(page, 'Animations')
    for (const [gallery, name] of [
      ['entr', 'Wheel'],
      ['emph', 'Teeter'],
      ['emph', 'Spin'],
    ] as const) {
      await selectObject(page, 0)
      await pickEffect(page, gallery, name)
      await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })
    }
    await expect.poll(list).toEqual(['blinds', 'wheel', 'teeter', 'spin'])

    await (await ribbonControl(page, 'animAdvanced', /^Animation Pane$/)).click({ timeout: 15_000 })
    const rows = page.locator('.anim-row')
    const arrow = (row: number, name: string) =>
      rows.nth(row).locator(`button[aria-label="${name}"]`)
    await expect(rows).toHaveCount(4)

    // rows 3 and 4 go up together, in their order, and stay selected
    await rows.nth(2).click({ timeout: 15_000 })
    await rows.nth(3).click({ modifiers: ['Shift'], timeout: 15_000 })
    await rows.nth(2).hover()
    await arrow(2, 'Move Up').click({ timeout: 15_000 })
    await expect.poll(list).toEqual(['blinds', 'teeter', 'spin', 'wheel'])
    await expect(rows.nth(1)).toHaveClass(/selected/)
    await expect(rows.nth(2)).toHaveClass(/selected/)
    await expect(page.locator('.anim-row.selected')).toHaveCount(2)
    await rows.nth(2).hover()
    await arrow(2, 'Move Up').click({ timeout: 15_000 })
    await expect.poll(list).toEqual(['teeter', 'spin', 'blinds', 'wheel'])
    // at the top of the list the block has nowhere to go
    await rows.nth(0).hover()
    await expect(arrow(0, 'Move Up')).toBeDisabled()
    await expect(arrow(1, 'Move Up')).toBeDisabled()
    await arrow(0, 'Move Down').click({ timeout: 15_000 })
    await expect.poll(list).toEqual(['blinds', 'teeter', 'spin', 'wheel'])

    // rows apart do not move
    await rows.nth(0).click({ timeout: 15_000 })
    await rows.nth(2).click({ modifiers: ['ControlOrMeta'], timeout: 15_000 })
    await expect(page.locator('.anim-row.selected')).toHaveCount(2)
    await rows.nth(0).hover()
    await expect(arrow(0, 'Move Down')).toBeDisabled()
    await rows.nth(2).hover()
    await expect(arrow(2, 'Move Up')).toBeDisabled()
    await expect(arrow(2, 'Move Down')).toBeDisabled()
    // a row outside the selection still moves alone
    await rows.nth(3).hover()
    await arrow(3, 'Move Up').click({ timeout: 15_000 })
    await expect.poll(list).toEqual(['blinds', 'teeter', 'wheel', 'spin'])

    // Path Animation with rows selected and no shape: each selected effect becomes the path where it is
    await rows.nth(1).click({ timeout: 15_000 })
    await rows.nth(2).click({ modifiers: ['Shift'], timeout: 15_000 })
    await page.locator('.ribbon-body button[data-anim-more="path"]').click({ timeout: 15_000 })
    await page
      .locator('[data-anim-gallery="path"] button[data-anim-path-family="lines"]')
      .click({ timeout: 15_000 })
    await expect.poll(list).toEqual(['blinds', 'motionPath', 'motionPath', 'spin'])
    await expect(page.locator('.anim-row.selected')).toHaveCount(2)
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })
  } finally {
    await endDeck(app, dir)
  }
})

test("the Path Animation list offers PowerPoint for Mac's path families; a family applies its first path, Effect Options picks another, and it is saved with its preset id and easing", async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    await selectObject(page, 0)
    await openTab(page, 'Animations')

    await page.locator('.ribbon-body button[data-anim-more="path"]').click({ timeout: 15_000 })
    const drop = page.locator('[data-anim-gallery="path"]')
    await expect(drop.locator('.rb-drop-title')).toHaveText(['Custom', 'Basic', 'Complex'])
    await expect(drop.locator('button')).toHaveText([
      'Draw Curve',
      'Draw Freeform',
      'Draw Line',
      'Draw Scribble',
      'Arcs',
      'Lines',
      'Loops',
      'Shapes',
      'Turns',
      'Bounce',
      'Inverted Shape',
      'Special Curve',
      'Special Shape',
      'Spiral',
      'Star',
      'Waves',
    ])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-animation-path-gallery.png' })

    await drop.locator('button[data-anim-path-family="specialCurve"]').click({ timeout: 15_000 })
    await expect(drop).toHaveCount(0)
    await expect.poll(() => effects(page)).toEqual(['Kept box:blinds', 'First box:motionPath'])
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })
    const presets = () =>
      page.evaluate(async () =>
        (await window.slidesApi.getAnimations(0)).map((a) => a.pathPreset ?? null),
      )
    await expect.poll(presets).toEqual([null, 28])

    // the family's paths are in Effect Options, the one in use marked
    const options = await ribbonControl(page, 'animAdvanced', /^Effect Options$/)
    await options.click({ timeout: 15_000 })
    const menu = page.locator('[data-anim-effect-options]')
    await expect(menu.locator('.rb-drop-title').first()).toHaveText('Curves')
    await expect(menu.locator('button[data-anim-path]')).toHaveText([
      'Figure 8 Four',
      'Funnel',
      'Heartbeat',
      'Spring',
      'Stairs Down',
    ])
    await expect(menu.locator('button[data-anim-path="28"]')).toHaveClass(/active/)
    await expect(menu.locator('button[data-anim-path-reverse]')).toHaveText(
      'Reverse Path Direction',
    )
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-animation-path-options.png' })
    await menu.locator('button[data-anim-path="45"]').click({ timeout: 15_000 })
    await expect(menu).toHaveCount(0)
    await expect.poll(presets).toEqual([null, 45])
    await expect(previewOverlay(page)).toHaveCount(0, { timeout: 20_000 })

    const xml = await savedSlide(page, pptx, 1)
    expect(xml).toMatch(
      /presetID="45" presetClass="path" presetSubtype="0" accel="50000" decel="50000" fill="hold" grpId="\d+"/,
    )
    expect(xml).toContain('pathEditMode="relative" ptsTypes="">')
    expect(xml).toContain('filter="blinds(vertical)"')

    // read back from the file, the effect is still Heartbeat, not a path of its own
    const back = await page.evaluate(async () =>
      (await window.slidesApi.getAnimations(0)).map((a) => [a.effect, a.pathPreset ?? null]),
    )
    expect(back).toEqual([
      ['blinds', null],
      ['motionPath', 45],
    ])
  } finally {
    await endDeck(app, dir)
  }
})
