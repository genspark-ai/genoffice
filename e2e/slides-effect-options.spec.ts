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
import { holdEvaluations, revealInGroup } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * Effect Options on the Transitions and Animations tabs, and the Transitions
 * tab's timing: the direction a transition or an animation plays in, how long a
 * transition runs, and whether a click or a timer moves on from the slide.
 * Every control is reached at any window width.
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

const slideXml = (name: string): string =>
  `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
  '<p:nvGrpSpPr/><p:grpSpPr/>' +
  box(4, name, 1143000) +
  '</p:spTree></p:cSld></p:sld>'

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
  zip.file('ppt/slides/slide1.xml', slideXml('First box'))
  zip.file('ppt/slides/slide2.xml', slideXml('Second box'))
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function openDeck(): Promise<{
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-effect-options-'))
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
  const control = page
    .locator('.ribbon-body button:not(.rb-group-fold)')
    .filter({ hasText: label })
    .first()
  const folded = page
    .locator(`.ribbon-body [data-ribbon-group="${group}"] button.rb-group-fold`)
    .first()
  await revealInGroup(control.first(), folded.first())
  return control
}

const transitionOf = (page: Page, slide: number) =>
  page.evaluate((slide) => window.slidesApi.getTransitionInfo(slide), slide)

/** opens Effect Options on the tab shown and picks one of its rows */
async function pickEffectOption(page: Page, group: string | null, label: RegExp): Promise<void> {
  const trigger = group
    ? await ribbonControl(page, group, /^Effect Options$/)
    : page
        .locator('.ribbon-body button:not(.rb-group-fold)')
        .filter({ hasText: /^Effect Options$/ })
  await trigger.click({ timeout: 15_000 })
  await page.locator('.rb-drop .rb-menu button').filter({ hasText: label }).click()
}

const timing = (page: Page) => page.locator('.rb-trans-timing')

test('the Transitions tab sets the direction, the duration and how the slide moves on; the file and the show follow', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    await openTab(page, 'Transitions')
    const options = page
      .locator('.ribbon-body button:not(.rb-group-fold)')
      .filter({ hasText: /^Effect Options$/ })
    await expect(options).toBeDisabled()
    await (await ribbonControl(page, 'transGallery', /^Fade$/)).click({ timeout: 15_000 })
    await expect
      .poll(() => transitionOf(page, 0))
      .toMatchObject({ kind: 'fade', variant: 'smoothly' })
    await expect(options).toBeEnabled()
    await (await ribbonControl(page, 'transGallery', /^Cut$/)).click({ timeout: 15_000 })
    await expect.poll(() => transitionOf(page, 0)).toMatchObject({ kind: 'cut', variant: 'plain' })
    // Cut has PowerPoint's two choices; Through Black is written on the cut
    await options.click()
    await expect(page.locator('.rb-drop .rb-menu button')).toHaveText(['None', 'Through Black'])
    await page
      .locator('.rb-drop .rb-menu button')
      .filter({ hasText: /^Through Black$/ })
      .click()
    await expect.poll(async () => (await transitionOf(page, 0)).variant).toBe('throughBlack')
    await page.evaluate(() => window.slidesApi.save())
    expect(
      await (
        await JSZip.loadAsync(await readFile(pptx))
      )
        .file('ppt/slides/slide1.xml')!
        .async('string'),
    ).toContain('<p:cut thruBlk="1"/>')
    await (await ribbonControl(page, 'transGallery', /^Morph$/)).click({ timeout: 15_000 })
    await expect
      .poll(() => transitionOf(page, 0))
      .toMatchObject({ kind: 'morph', variant: 'byObject' })
    // Morph has its own three: Objects, Words, Characters
    await expect(options).toBeEnabled()

    await (await ribbonControl(page, 'transGallery', /^Push$/)).click({ timeout: 15_000 })
    await expect
      .poll(() => transitionOf(page, 0))
      .toMatchObject({ kind: 'push', variant: 'fromBottom' })
    await options.click()
    await expect(page.locator('.rb-drop .rb-menu button')).toHaveText([
      'From Bottom',
      'From Left',
      'From Right',
      'From Top',
    ])
    await expect(page.locator('.rb-drop .rb-menu button.active')).toHaveText('From Bottom')
    await page.screenshot({
      path: 'e2e/artifacts/screenshots/slides-transition-effect-options.png',
    })
    await page
      .locator('.rb-drop .rb-menu button')
      .filter({ hasText: /^From Left$/ })
      .click()
    await expect.poll(async () => (await transitionOf(page, 0)).variant).toBe('fromLeft')

    const duration = timing(page).locator('input').first()
    // a new Push is written slow, as PowerPoint writes it: one second
    await expect(duration).toHaveValue('1.00')
    await duration.fill('1.5')
    await duration.press('Enter')
    await expect.poll(async () => (await transitionOf(page, 0)).durationMs).toBe(1500)

    await timing(page).locator('.rb-check').filter({ hasText: 'On Mouse Click' }).click()
    const after = timing(page).locator('input').nth(1)
    await after.fill('1')
    await after.press('Enter')
    await expect
      .poll(() => transitionOf(page, 0))
      .toEqual({
        kind: 'push',
        variant: 'fromLeft',
        durationMs: 1500,
        advanceOnClick: false,
        advanceMs: 1000,
      })

    await page
      .locator('.ribbon-body button:not(.rb-group-fold)')
      .filter({ hasText: /^Apply To All$/ })
      .click()
    await expect.poll(() => transitionOf(page, 1)).toEqual(await transitionOf(page, 0))

    const xml = await savedSlide(page, pptx, 2)
    expect(xml).toContain('<p:push dir="r"/>')
    expect(xml).toMatch(/<mc:Choice[^>]*Requires="p14"><p:transition[^>]*p14:dur="1500"/)
    expect(xml).toMatch(/<mc:Fallback><p:transition[^>]*spd="slow"/)
    expect(xml.match(/advClick="0"/g)).toHaveLength(2)
    expect(xml.match(/advTm="1000"/g)).toHaveLength(2)

    // the show: a click does not turn the page, the timer does, and the next page comes from the left
    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe('clicked')
    const counter = page.locator('.slideshow .ss-counter')
    await expect(counter).toHaveText('1 / 2', { timeout: 15_000 })
    await page.mouse.click(400, 300)
    await expect(counter).toHaveText('1 / 2')
    const frame = page.locator('.slideshow .ss-frame[data-transition="push"]')
    await expect(frame).toHaveCount(1, { timeout: 10_000 })
    await expect(counter).toHaveText('2 / 2')
    expect(
      await frame.evaluate((el: HTMLElement) => [el.dataset.variant, el.dataset.duration]),
    ).toEqual(['fromLeft', '1500'])
  } finally {
    await endDeck(app, dir)
  }
})

test("Effect Options lists an effect's own choices under PowerPoint's headings; a pick is saved as PowerPoint writes it", async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    await selectObject(page, 0)
    await openTab(page, 'Animations')
    await (await ribbonControl(page, 'animAdvanced', /^Add Animation$/)).click({ timeout: 15_000 })
    await page.locator('.rb-anim-menu button[data-anim-add="shapeIn"]').click({ timeout: 15_000 })
    const variant = () =>
      page.evaluate(async () =>
        (await window.slidesApi.getAnimations(0)).map((a) => `${a.effect}:${a.variant ?? ''}`),
      )
    await expect.poll(variant).toEqual(['shapeIn:'])
    const idle = () =>
      expect(page.locator('.anim-preview-overlay')).toHaveCount(0, { timeout: 20_000 })
    await idle()

    const open = async () => {
      await (
        await ribbonControl(page, 'animAdvanced', /^Effect Options$/)
      ).click({ timeout: 15_000 })
      return page.locator('.rb-drop [data-anim-effect-options]')
    }
    let menu = await open()
    await expect(menu.locator('button[data-anim-option]')).toHaveText([
      'In',
      'Out',
      'Circle',
      'Box',
      'Diamond',
      'Plus',
    ])
    await expect
      .poll(async () => (await menu.locator('.rb-drop-title').allInnerTexts()).slice(0, 2))
      .toEqual(['Direction', 'Shapes'])
    await expect(menu.locator('button[data-anim-option].active')).toHaveText(['In', 'Circle'])
    await menu.locator('button[data-anim-option="direction:out"]').click()
    await expect.poll(variant).toEqual(['shapeIn:out'])
    await idle()
    menu = await open()
    await menu.locator('button[data-anim-option="shapes:box"]').click()
    await expect.poll(variant).toEqual(['shapeIn:out+box'])
    await idle()
    menu = await open()
    await expect(menu.locator('button[data-anim-option].active')).toHaveText(['Out', 'Box'])
    await page.screenshot({
      path: 'e2e/artifacts/screenshots/slides-animation-effect-options-shape.png',
    })
    await page.keyboard.press('Escape')

    expect(await clickMenu(app, 'Edit', 'Undo')).toBe('clicked')
    await expect.poll(variant).toEqual(['shapeIn:out'])
    expect(await clickMenu(app, 'Edit', 'Redo')).toBe('clicked')
    await expect.poll(variant).toEqual(['shapeIn:out+box'])

    const xml = await savedSlide(page, pptx, 1)
    expect(xml).toMatch(/presetID="4" presetClass="entr" presetSubtype="32"/)
    expect(xml).toContain('filter="box(out)"')
  } finally {
    await endDeck(app, dir)
  }
})

test('Effect Options on the Animations tab sets the side an animation comes from; a closing split is saved', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck()
  try {
    await selectObject(page, 0)
    await openTab(page, 'Animations')
    // from the open gallery: a narrow band shows only its first cards
    await revealInGroup(
      page.locator('.ribbon-body button[data-anim-more="entr"]'),
      page.locator('.ribbon-body [data-ribbon-group="animEntr"] > button.rb-group-fold'),
    )
    await page.locator('.ribbon-body button[data-anim-more="entr"]').click({ timeout: 15_000 })
    await page
      .locator('[data-anim-gallery="entr"] button')
      .filter({ hasText: /^Fly In$/ })
      .click({ timeout: 15_000 })
    const direction = () =>
      page.evaluate(async () =>
        (await window.slidesApi.getAnimations(0)).map((a) => a.direction ?? null),
      )
    // null, not undefined: an empty list equals [undefined] and would not wait for the animation
    await expect.poll(direction).toEqual([null])

    const options = await ribbonControl(page, 'animAdvanced', /^Effect Options$/)
    await options.click({ timeout: 15_000 })
    // PowerPoint's Fly In menu: clockwise from the bottom
    await expect
      .poll(async () =>
        (await page.locator('.rb-drop .rb-menu button').allInnerTexts()).slice(0, 8),
      )
      .toEqual([
        'From Bottom',
        'From Bottom-Left',
        'From Left',
        'From Top-Left',
        'From Top',
        'From Top-Right',
        'From Right',
        'From Bottom-Right',
      ])
    await expect(page.locator('.rb-drop .rb-menu button.active').first()).toHaveText('From Bottom')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-animation-effect-options.png' })
    await page
      .locator('.rb-drop .rb-menu button')
      .filter({ hasText: /^From Left$/ })
      .click()
    await expect.poll(direction).toEqual(['left'])
    expect(await clickMenu(app, 'Edit', 'Undo')).toBe('clicked')
    await expect.poll(direction).toEqual([null])
    expect(await clickMenu(app, 'Edit', 'Redo')).toBe('clicked')
    await expect.poll(direction).toEqual(['left'])

    await openTab(page, 'Transitions')
    await (await ribbonControl(page, 'transGallery', /^Split$/)).click({ timeout: 15_000 })
    await expect.poll(async () => (await transitionOf(page, 0)).variant).toBe('verticalOut')
    await pickEffectOption(page, null, /^Vertical In$/)
    await expect.poll(async () => (await transitionOf(page, 0)).variant).toBe('verticalIn')

    const xml = await savedSlide(page, pptx, 1)
    // PowerPoint's Fly In from the left: presetID 2, subtype 8
    expect(xml).toMatch(/presetID="2" presetClass="entr" presetSubtype="8"/)
    expect(xml).toContain('<p:split orient="vert" dir="in"/>')
  } finally {
    await endDeck(app, dir)
  }
})
