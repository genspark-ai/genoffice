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
 * The Transitions gallery as PowerPoint has it (48 transitions in three categories, each
 * with its Effect Options), how a transition is saved and played, and on the Animations
 * tab: Fly In from a corner, Effect Options > Sequence, and Preview > AutoPreview.
 * Every control is reached at any window width.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const para = (text: string): string =>
  `<a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p>`

const slideXml = (name: string, color: string): string =>
  `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
  '<p:nvGrpSpPr/><p:grpSpPr/>' +
  `<p:sp><p:nvSpPr><p:cNvPr id="4" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  '<p:spPr><a:xfrm><a:off x="1143000" y="1143000"/><a:ext cx="5486400" cy="2286000"/></a:xfrm>' +
  `<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></p:spPr>` +
  `<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/>${para('One')}${para('Two')}${para('Three')}</p:txBody>` +
  '</p:sp></p:spTree></p:cSld></p:sld>'

async function buildPptx(path: string): Promise<void> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
      '<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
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
      '<p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst>' +
      '<p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>',
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      `<Relationship Id="rId1" Type="${OFFICE_DOC}/slide" Target="slides/slide1.xml"/>` +
      `<Relationship Id="rId2" Type="${OFFICE_DOC}/slide" Target="slides/slide2.xml"/>` +
      '</Relationships>',
  )
  zip.file('ppt/slides/slide1.xml', slideXml('First box', '4472C4'))
  zip.file('ppt/slides/slide2.xml', slideXml('Second box', 'ED7D31'))
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function openDeck(): Promise<{
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-transitions-gallery-'))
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

/** clicks an item of the application menu, wherever it is nested under `top` */
const clickMenu = (app: ElectronApplication, top: string, label: string): Promise<string> =>
  app.evaluate(
    ({ Menu }, [top, label]) => {
      type Item = Electron.MenuItem
      const find = (items: Item[]): Item | undefined => {
        for (const item of items) {
          if (item.label === label) return item
          const nested = item.submenu && find(item.submenu.items)
          if (nested) return nested
        }
        return undefined
      }
      const menu = Menu.getApplicationMenu()?.items.find((item) => item.label === top)
      const item = find(menu?.submenu?.items ?? [])
      if (!item) return 'missing'
      if (!item.enabled) return 'disabled'
      item.click()
      return 'clicked'
    },
    [top, label] as const,
  )

/** clicks the middle of the slide's first object; the stage is the slide plus an equal margin on every side */
async function clickObject(page: Page): Promise<void> {
  const at = await page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const stage = [...document.querySelectorAll('.stage-wrap .konvajs-content')]
      .map((el) => el.getBoundingClientRect())
      .sort((a, b) => b.width - a.width)[0]
    const node = slide?.nodes[0]
    if (!slide || !stage || !node) return null
    const scale = (stage.width - stage.height) / (slide.widthPx - slide.heightPx)
    const margin = (stage.width - scale * slide.widthPx) / 2
    return {
      x: stage.x + margin + (node.box.x + node.box.w / 2) * scale,
      y: stage.y + margin + (node.box.y + node.box.h / 2) * scale,
    }
  })
  expect(at).not.toBeNull()
  await page.mouse.click(at!.x, at!.y)
}

/** selects the first object; the stage may still be settling into the window when the deck opens */
async function selectObject(page: Page): Promise<void> {
  const formatTab = page.locator('.ribbon-tab').filter({ hasText: /Format$/ })
  await expect(async () => {
    await clickObject(page)
    await expect(formatTab).toHaveCount(1, { timeout: 1_000 })
  }).toPass({ timeout: 20_000 })
}

const openTab = (page: Page, name: string): Promise<void> =>
  page
    .locator('.ribbon-tab')
    .filter({ hasText: new RegExp(`^${name}$`) })
    .click({ timeout: 15_000 })

/** a ribbon control that a narrow window may have folded into its group's one button */
async function ribbonControl(page: Page, group: string, control: ReturnType<Page['locator']>) {
  const folded = page.locator(`.ribbon-body [data-rbgroup="${group}"] button.rb-big`).first()
  await expect(control.or(folded).first()).toBeVisible({ timeout: 15_000 })
  if (!(await control.isVisible())) await folded.click({ timeout: 15_000 })
  return control
}

const transitionOf = (page: Page, slide: number) =>
  page.evaluate((slide) => window.slidesApi.getTransitionInfo(slide), slide)

/** opens the whole gallery from the arrow at the end of the strip and picks a transition */
async function pickFromGallery(page: Page, name: string): Promise<void> {
  const more = await ribbonControl(
    page,
    'transGallery',
    page.locator('.ribbon-body button[aria-label="More Transitions"]'),
  )
  await more.click({ timeout: 15_000 })
  await page
    .locator('.rb-trans-gallery button')
    .filter({ hasText: new RegExp(`^${name}$`) })
    .click({ timeout: 15_000 })
}

/** an Entrance effect from the gallery's drop-down: the ribbon itself shows only the first few */
async function pickEntrance(page: Page, name: string): Promise<void> {
  const more = page.locator('.ribbon-body button[data-anim-more="entr"]')
  const folded = page.locator('.ribbon-body [data-rbgroup="animEntr"] button.rb-big').first()
  await expect(more.or(folded).first()).toBeVisible({ timeout: 15_000 })
  if (!(await more.isVisible())) await folded.click({ timeout: 15_000 })
  await more.click({ timeout: 15_000 })
  await page
    .locator('[data-anim-gallery="entr"] button')
    .filter({ hasText: new RegExp(`^${name}$`) })
    .click({ timeout: 15_000 })
}

const menuRows = (page: Page) => page.locator('.rb-drop .rb-menu button')

async function openEffectOptions(page: Page, group: string | null): Promise<void> {
  const button = page.locator('.ribbon-body button').filter({ hasText: /^Effect Options$/ })
  const trigger = group ? await ribbonControl(page, group, button.first()) : button
  await trigger.click({ timeout: 15_000 })
}

test("the Transitions gallery has PowerPoint's transitions by category; a transition and its choice are saved as PowerPoint writes them and play in the show", async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    await openTab(page, 'Transitions')
    const more = await ribbonControl(
      page,
      'transGallery',
      page.locator('.ribbon-body button[aria-label="More Transitions"]'),
    )
    await more.click({ timeout: 15_000 })
    const gallery = page.locator('.rb-trans-gallery')
    await expect(gallery.locator('.rb-drop-title')).toHaveText([
      'Subtle',
      'Exciting',
      'Dynamic Content',
    ])
    const names = await gallery.locator('button').allInnerTexts()
    expect(names).toHaveLength(49)
    expect(names.slice(0, 13)).toEqual([
      'None',
      'Morph',
      'Fade',
      'Push',
      'Wipe',
      'Split',
      'Reveal',
      'Cut',
      'Random Bars',
      'Shape',
      'Uncover',
      'Cover',
      'Flash',
    ])
    expect(names.slice(-7)).toEqual([
      'Pan',
      'Ferris Wheel',
      'Conveyor',
      'Rotate',
      'Window',
      'Orbit',
      'Fly Through',
    ])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-transition-gallery.png' })

    await gallery
      .locator('button')
      .filter({ hasText: /^Vortex$/ })
      .click()
    await expect(gallery).toHaveCount(0)
    await expect
      .poll(() => transitionOf(page, 0))
      .toMatchObject({ kind: 'vortex', variant: 'fromLeft', durationMs: 4000 })
    await openEffectOptions(page, null)
    await expect(menuRows(page)).toHaveText(['From Left', 'From Top', 'From Right', 'From Bottom'])
    await menuRows(page)
      .filter({ hasText: /^From Top$/ })
      .click()
    await expect.poll(async () => (await transitionOf(page, 0)).variant).toBe('fromTop')

    // the second slide: Wipe from a corner, then Shape as a diamond
    await page.locator('.thumb').nth(1).click()
    await expect(page.locator('.thumb').nth(1)).toHaveClass(/active/)
    await pickFromGallery(page, 'Wipe')
    await expect
      .poll(() => transitionOf(page, 1))
      .toMatchObject({ kind: 'wipe', variant: 'fromRight' })
    await openEffectOptions(page, null)
    await expect(menuRows(page)).toHaveText([
      'From Right',
      'From Top',
      'From Left',
      'From Bottom',
      'From Top-Right',
      'From Bottom-Right',
      'From Top-Left',
      'From Bottom-Left',
    ])
    await menuRows(page)
      .filter({ hasText: /^From Top-Left$/ })
      .click()
    await expect.poll(async () => (await transitionOf(page, 1)).variant).toBe('fromTopLeft')
    let xml = await savedSlide(page, pptx, 2)
    expect(xml).toContain('<p:strips dir="rd"/>')

    // Morph matches whole objects unless told to match words or characters
    await pickFromGallery(page, 'Morph')
    await expect
      .poll(() => transitionOf(page, 1))
      .toMatchObject({ kind: 'morph', variant: 'byObject' })
    await openEffectOptions(page, null)
    await expect(menuRows(page)).toHaveText(['Objects', 'Words', 'Characters'])
    await menuRows(page)
      .filter({ hasText: /^Words$/ })
      .click()
    await expect.poll(async () => (await transitionOf(page, 1)).variant).toBe('byWord')
    expect(await savedSlide(page, pptx, 2)).toContain('<p159:morph option="byWord"/>')

    await pickFromGallery(page, 'Shape')
    await expect
      .poll(() => transitionOf(page, 1))
      .toMatchObject({ kind: 'shape', variant: 'circle' })
    await openEffectOptions(page, null)
    await expect(menuRows(page)).toHaveText(['Circle', 'Diamond', 'Plus', 'In', 'Out'])
    await menuRows(page)
      .filter({ hasText: /^Diamond$/ })
      .click()
    await expect.poll(async () => (await transitionOf(page, 1)).variant).toBe('diamond')
    const duration = page.locator('.rb-trans-timing input').first()
    await duration.fill('3')
    await duration.press('Enter')
    await expect.poll(async () => (await transitionOf(page, 1)).durationMs).toBe(3000)

    xml = await savedSlide(page, pptx, 2)
    expect(xml).toContain('<p:diamond/>')
    expect(xml).not.toContain('<p:strips')
    const first = await savedSlide(page, pptx, 1)
    expect(first).toMatch(
      /<mc:Choice[^>]*Requires="p14"><p:transition[^>]*p14:dur="4000"[^>]*><p14:vortex dir="d"\/>/,
    )
    expect(first).toMatch(/<mc:Fallback><p:transition[^>]*><p:fade\/><\/p:transition>/)

    // Undo takes the diamond's duration and choice back one step at a time
    expect(await clickMenu(app, 'Edit', 'Undo')).toBe('clicked')
    await expect.poll(async () => (await transitionOf(page, 1)).durationMs).not.toBe(3000)
    expect(await clickMenu(app, 'Edit', 'Redo')).toBe('clicked')
    await expect.poll(async () => (await transitionOf(page, 1)).durationMs).toBe(3000)

    // the show: turning to the second slide plays its transition on the canvas laid over it
    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe('clicked')
    const counter = page.locator('.slideshow .ss-counter')
    await expect(counter).toHaveText('1 / 2', { timeout: 15_000 })
    await page.keyboard.press('ArrowRight')
    await expect(counter).toHaveText('2 / 2')
    const frame = page.locator('.slideshow .ss-frame[data-transition="shape"]')
    await expect(frame).toHaveCount(1, { timeout: 10_000 })
    expect(
      await frame.evaluate((el: HTMLElement) => [el.dataset.variant, el.dataset.duration]),
    ).toEqual(['diamond', '3000'])
    const playing = page.locator('.slideshow canvas.ss-transition[data-transition="shape"]')
    await expect(playing).toHaveCount(1)
    // it is gone once the three seconds have played, leaving the slide itself
    await expect(playing).toHaveCount(0, { timeout: 20_000 })
    // going back plays nothing
    await page.keyboard.press('ArrowLeft')
    await expect(counter).toHaveText('1 / 2')
    await expect(page.locator('.slideshow canvas.ss-transition')).toHaveCount(0)
  } finally {
    await endDeck(app, dir)
  }
})

test('Animations: Fly In from a corner, Sequence for a text box, AutoPreview under Preview, and no Media group without a video', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    await selectObject(page)
    await openTab(page, 'Animations')
    await expect(page.locator('.ribbon-body [data-rbgroup="animMedia"]')).toHaveCount(0)
    await expect(
      page.locator('.ribbon-body button.rb-big').filter({ hasText: /^By Paragraph$/ }),
    ).toHaveCount(0)

    // Preview is a button with a menu: Preview, AutoPreview (on, as in PowerPoint)
    const preview = page.locator('.ribbon-body button.rb-split').filter({ hasText: /^Preview$/ })
    await preview.locator('.rb-caret-hit').click({ timeout: 15_000 })
    await expect(menuRows(page)).toHaveText(['Preview', 'AutoPreview'])
    const auto = menuRows(page).filter({ hasText: /^AutoPreview$/ })
    await expect(auto).toHaveAttribute('aria-checked', 'true')
    await preview.locator('.rb-caret-hit').click()
    await expect(menuRows(page)).toHaveCount(0)

    const anims = () =>
      page.evaluate(async () =>
        (await window.slidesApi.getAnimations(0)).map((a) => [
          a.effect,
          a.direction ?? null,
          a.paragraph ?? null,
          a.trigger,
        ]),
      )
    const flyIn = await ribbonControl(
      page,
      'animEntr',
      page
        .locator('.ribbon-body button')
        .filter({ hasText: /^Fly In$/ })
        .first(),
    )
    await flyIn.click({ timeout: 15_000 })
    await expect.poll(anims).toEqual([['flyIn', null, null, 'onClick']])
    // AutoPreview plays the effect just applied, and does not take the slide's clicks
    await expect(page.locator('.anim-preview-overlay.anim-preview-passive')).toHaveCount(1)
    await expect(page.locator('.anim-preview-overlay')).toHaveCount(0, { timeout: 15_000 })

    await openEffectOptions(page, 'animAdvanced')
    await expect(menuRows(page)).toHaveText([
      'From Bottom',
      'From Bottom-Left',
      'From Left',
      'From Top-Left',
      'From Top',
      'From Top-Right',
      'From Right',
      'From Bottom-Right',
      'As One Object',
      'All at Once',
      'By Paragraph',
    ])
    await expect(page.locator('.rb-drop .rb-menu button.active')).toHaveText([
      'From Bottom',
      'As One Object',
    ])
    await page.screenshot({
      path: 'e2e/artifacts/screenshots/slides-animation-sequence-options.png',
    })
    await menuRows(page)
      .filter({ hasText: /^From Top-Right$/ })
      .click()
    await expect.poll(anims).toEqual([['flyIn', 'topRight', null, 'onClick']])

    await openEffectOptions(page, 'animAdvanced')
    await menuRows(page)
      .filter({ hasText: /^By Paragraph$/ })
      .click()
    await expect.poll(anims).toEqual([
      ['flyIn', 'topRight', 0, 'onClick'],
      ['flyIn', 'topRight', 1, 'onClick'],
      ['flyIn', 'topRight', 2, 'onClick'],
    ])
    await openEffectOptions(page, 'animAdvanced')
    await menuRows(page)
      .filter({ hasText: /^All at Once$/ })
      .click()
    await expect.poll(anims).toEqual([
      ['flyIn', 'topRight', 0, 'onClick'],
      ['flyIn', 'topRight', 1, 'withPrev'],
      ['flyIn', 'topRight', 2, 'withPrev'],
    ])
    await openEffectOptions(page, 'animAdvanced')
    await expect(page.locator('.rb-drop .rb-menu button.active')).toHaveText([
      'From Top-Right',
      'All at Once',
    ])
    // picking the choice already set closes the menu and changes nothing
    await menuRows(page)
      .filter({ hasText: /^All at Once$/ })
      .click()
    await expect(menuRows(page)).toHaveCount(0)

    expect(await clickMenu(app, 'Edit', 'Undo')).toBe('clicked')
    await expect
      .poll(async () => (await anims()).map((a) => a[3]))
      .toEqual(['onClick', 'onClick', 'onClick'])
    expect(await clickMenu(app, 'Edit', 'Redo')).toBe('clicked')
    await expect
      .poll(async () => (await anims()).map((a) => a[3]))
      .toEqual(['onClick', 'withPrev', 'withPrev'])

    const xml = await savedSlide(page, pptx, 1)
    // PowerPoint's Fly In from the top right: presetID 2, subtype 3 (top 1 + right 2)
    expect(xml).toMatch(/presetID="2" presetClass="entr" presetSubtype="3"/)

    // AutoPreview off: applying an effect plays nothing
    await preview.locator('.rb-caret-hit').click({ timeout: 15_000 })
    await menuRows(page)
      .filter({ hasText: /^AutoPreview$/ })
      .click()
    await preview.locator('.rb-caret-hit').click({ timeout: 15_000 })
    await expect(menuRows(page).filter({ hasText: /^AutoPreview$/ })).toHaveAttribute(
      'aria-checked',
      'false',
    )
    await preview.locator('.rb-caret-hit').click()
    await expect(menuRows(page)).toHaveCount(0)
    // undo, redo and the save in between can let go of the selection
    await selectObject(page)
    // a gallery effect joins the ones the shape has, as in PowerPoint for Mac
    await pickEntrance(page, 'Fade')
    await expect
      .poll(async () => (await anims()).map((a) => a[0]))
      .toEqual(['flyIn', 'flyIn', 'flyIn', 'fade', 'fade', 'fade'])
    await expect(page.locator('.anim-preview-overlay')).toHaveCount(0)

    // PowerPoint gives a new effect on a shape built By Paragraph its paragraphs All at Once
    await openEffectOptions(page, 'animAdvanced')
    await menuRows(page)
      .filter({ hasText: /^By Paragraph$/ })
      .click()
    await expect
      .poll(async () => (await anims()).map((a) => a[3]))
      .toEqual(Array(6).fill('onClick'))
    // the effect just changed is the selected one: with its shape selected again a pick is added
    await selectObject(page)
    await pickEntrance(page, 'Appear')
    await expect
      .poll(async () => (await anims()).slice(6).map((a) => [a[0], a[2], a[3]]))
      .toEqual([
        ['appear', 0, 'onClick'],
        ['appear', 1, 'withPrev'],
        ['appear', 2, 'withPrev'],
      ])

    // the Animation Pane lists an effect laid out by paragraph as one line until it is opened
    const pane = await ribbonControl(
      page,
      'animAdvanced',
      page.locator('.ribbon-body button').filter({ hasText: /^Animation Pane$/ }),
    )
    await pane.click({ timeout: 15_000 })
    const rows = page.locator('.anim-row')
    await expect(rows).toHaveCount(3)
    await expect(rows.locator('.anim-row-target')).toHaveText(Array(3).fill(/^(?!.*paragraph)/))
    const twisty = rows.nth(0).locator('button.anim-row-twisty')
    await expect(twisty).toHaveAttribute('aria-expanded', 'false')
    await twisty.click({ timeout: 15_000 })
    await expect(rows).toHaveCount(5)
    await expect(rows.nth(0).locator('button.anim-row-twisty')).toHaveAttribute(
      'aria-expanded',
      'true',
    )
    await expect(rows.nth(2).locator('.anim-row-target')).toContainText('paragraph 3')
    await page.screenshot({
      path: 'e2e/artifacts/screenshots/slides-animation-pane-paragraphs.png',
    })

    // a folded line is picked and removed with all its steps
    await rows.nth(0).locator('button.anim-row-twisty').click({ timeout: 15_000 })
    await expect(rows).toHaveCount(3)
    await rows.nth(1).click({ timeout: 15_000 })
    await expect(page.locator('.anim-row.selected')).toHaveCount(1)
    await page.keyboard.press('Delete')
    await expect
      .poll(async () => (await anims()).map((a) => a[0]))
      .toEqual(['flyIn', 'flyIn', 'flyIn', 'appear', 'appear', 'appear'])
    await expect(rows).toHaveCount(2)
  } finally {
    await endDeck(app, dir)
  }
})
