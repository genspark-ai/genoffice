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
 * Trigger > On Click of: the effect leaves the slide's own order and plays
 * when its trigger object is clicked in the show. A click anywhere else keeps
 * advancing the slide, and never plays it.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const box = (id: number, name: string, x: number): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="1143000"/><a:ext cx="1828800" cy="1371600"/></a:xfrm>` +
  '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
  '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>' +
  '</p:sp>'

const slideXml = (boxes: string): string =>
  `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
  `${boxes}</p:spTree></p:cSld></p:sld>`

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
  zip.file(
    'ppt/slides/slide1.xml',
    slideXml(box(4, 'Title', 457200) + box(5, 'Button', 3657600) + box(6, 'Answer', 6858000)),
  )
  zip.file('ppt/slides/slide2.xml', slideXml(box(4, 'Next', 457200)))
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function launch(
  dir: string,
  pptx: string,
): Promise<{ app: ElectronApplication; page: Page }> {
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
  return { app, page }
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

/** the middle of slide 1's nth object on the edit stage (the slide plus an equal margin on every side) */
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

/** a ribbon control that a narrow window may have folded into its group's one button */
async function ribbonControl(page: Page, group: string, label: RegExp) {
  const control = page.locator('.ribbon-body button').filter({ hasText: label }).first()
  const folded = page.locator(`.ribbon-body [data-rbgroup="${group}"] button.rb-big`).first()
  await expect(control.or(folded).first()).toBeVisible({ timeout: 15_000 })
  if (!(await control.isVisible())) await folded.click({ timeout: 15_000 })
  return control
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

/** where slide 1's nth object sits in the running show, and whether it is drawn there */
async function inShow(
  page: Page,
  index: number,
): Promise<{ x: number; y: number; drawn: boolean; emptyY: number }> {
  const at = await page.evaluate(async (index) => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const canvas = document.querySelector<HTMLCanvasElement>('.slideshow canvas')
    const node = slide?.nodes[index]
    if (!slide || !canvas || !node) return null
    const rect = canvas.getBoundingClientRect()
    const scale = rect.width / slide.widthPx
    const x = (node.box.x + node.box.w / 2) * scale
    const y = (node.box.y + node.box.h / 2) * scale
    const ratio = canvas.width / rect.width
    const [r, , b, a] = canvas.getContext('2d')!.getImageData(x * ratio, y * ratio, 1, 1).data
    // the boxes are blue on a white slide
    return {
      x: rect.x + x,
      y: rect.y + y,
      drawn: a! > 200 && b! > r! + 60,
      // under every box of the slide
      emptyY: rect.y + rect.height * 0.85,
    }
  }, index)
  expect(at).not.toBeNull()
  return at!
}

test('an effect on a trigger plays when its object is clicked in the show, not when the slide advances', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-anim-trigger-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const pick = { timeout: 15_000 }
  const [TITLE, BUTTON, ANSWER] = [0, 1, 2]

  const { app, page } = await launch(dir, pptx)
  try {
    await page
      .locator('.ribbon-tab')
      .filter({ hasText: /^Animations$/ })
      .click(pick)
    for (const index of [TITLE, ANSWER]) {
      await selectObject(page, index)
      await pickEntrance(page, 'Fade')
      await expect
        .poll(() => page.evaluate(async () => (await window.slidesApi.getAnimations(0)).length))
        .toBe(index === TITLE ? 1 : 2)
    }

    await (await ribbonControl(page, 'animAdvanced', /^Trigger$/)).click(pick)
    const menu = page.locator('.rb-drop [data-testid="anim-trigger-menu"]')
    await expect(menu.locator('.rb-drop-title')).toHaveText('On Click of')
    await expect(menu.locator('button')).toHaveText(['Answer', 'Button', 'Title'])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-animation-trigger-menu.png' })
    await menu.locator('button', { hasText: 'Button' }).click(pick)
    const triggers = () =>
      page.evaluate(async () =>
        (await window.slidesApi.getAnimations(0)).map((a) => [a.targetName, a.triggerName ?? null]),
      )
    await expect.poll(triggers).toEqual([
      ['Title', null],
      ['Answer', 'Button'],
    ])

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const zip = await JSZip.loadAsync(await readFile(pptx))
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    const click = '<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="5"/></p:tgtEl></p:cond>'
    expect(xml).toContain(`nodeType="interactiveSeq"><p:stCondLst>${click}</p:stCondLst>`)
    expect(xml).toContain(`<p:nextCondLst>${click}</p:nextCondLst></p:seq>`)
    // the main sequence keeps the title's effect alone
    const main = xml.slice(
      xml.indexOf('nodeType="mainSeq"'),
      xml.indexOf('nodeType="interactiveSeq"'),
    )
    expect(main).toContain('<p:spTgt spid="4"/>')
    expect(main).not.toContain('<p:spTgt spid="6"/>')

    expect(await clickMenu(app, 'Slide Show', 'Play from Start')).toBe('clicked')
    const counter = page.locator('.slideshow .ss-counter')
    await expect(counter).toHaveText('1 / 2', { timeout: 15_000 })
    const drawn = (index: number) => async () => (await inShow(page, index)).drawn
    await expect.poll(drawn(BUTTON)).toBe(true)
    expect(await drawn(TITLE)()).toBe(false)
    expect(await drawn(ANSWER)()).toBe(false)

    // a click off the trigger advances the slide's own order: the title comes in, the answer does not
    const button = await inShow(page, BUTTON)
    await page.mouse.click(button.x, button.emptyY)
    await expect.poll(drawn(TITLE)).toBe(true)
    expect(await drawn(ANSWER)()).toBe(false)
    await expect(counter).toHaveText('1 / 2')

    await page.mouse.click(button.x, button.y)
    await expect.poll(drawn(ANSWER)).toBe(true)
    await expect(counter).toHaveText('1 / 2')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-animation-trigger-show.png' })

    await page.mouse.click(button.x, button.emptyY)
    await expect(counter).toHaveText('2 / 2')
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
