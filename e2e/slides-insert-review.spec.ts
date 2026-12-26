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
 * Insert and Review as PowerPoint has them: Action Settings and action
 * buttons (in the file and in the show), Object, Screenshot, Record Audio,
 * the Draw tab's erasers and Lasso Select, and Review > Hide Ink.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

// boxes sit in the top band so the middle and the bottom of the slide stay free
const box = (id: number, name: string, x: number): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${x}" y="228600"/><a:ext cx="1828800" cy="914400"/></a:xfrm>` +
  '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
  '</p:sp>'

const slideXml = (boxes: string): string =>
  `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
  `${boxes}</p:spTree></p:cSld></p:sld>`

/** `shows` is a p:custShowLst; `extra` is more objects for the first slide */
async function buildPptx(path: string, shows = '', extra = ''): Promise<void> {
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      [1, 2, 3]
        .map(
          (n) =>
            `<Override PartName="/ppt/slides/slide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
        )
        .join('') +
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
      '<p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/><p:sldId id="258" r:id="rId3"/></p:sldIdLst>' +
      `<p:sldSz cx="9144000" cy="5143500"/><p:notesSz cx="6858000" cy="9144000"/>${shows}</p:presentation>`,
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
      [1, 2, 3]
        .map(
          (n) =>
            `<Relationship Id="rId${n}" Type="${OFFICE_DOC}/slide" Target="slides/slide${n}.xml"/>`,
        )
        .join('') +
      '</Relationships>',
  )
  zip.file('ppt/slides/slide1.xml', slideXml(box(4, 'Button', 457200) + extra))
  zip.file('ppt/slides/slide2.xml', slideXml(box(4, 'Middle', 457200)))
  zip.file('ppt/slides/slide3.xml', slideXml(box(4, 'Hover', 6858000)))
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function launch(
  dir: string,
  pptx: string,
  flags: string[] = [],
): Promise<{ app: ElectronApplication; page: Page }> {
  const require = createRequire(resolve('apps/slides/package.json'))
  const { ELECTRON_RUN_AS_NODE: _node, ...env } = process.env
  const app = await electron.launch({
    executablePath: require('electron'),
    args: [
      ...(process.platform === 'linux' ? ['--no-sandbox', '--disable-gpu'] : []),
      ...flags,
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

/** clicks an item of the application menu by the labels leading to it */
const clickMenu = (app: ElectronApplication, path: string[]): Promise<string> =>
  app.evaluate(({ Menu }, path) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    let item: Electron.MenuItem | undefined
    for (const label of path) {
      item = items.find((candidate) => candidate.label === label)
      if (!item) return `missing ${label}`
      items = item.submenu?.items ?? []
    }
    if (!item!.enabled) return 'disabled'
    item!.click()
    return 'clicked'
  }, path)

interface Seen {
  sourceId: string
  type: string
  name: string
  ole: boolean
  media: boolean
  x: number
  y: number
  w: number
  h: number
}

/** the objects of a slide, with their boxes as fractions of the slide */
const seen = (page: Page, slideIndex = 0): Promise<Seen[]> =>
  page.evaluate(async (slideIndex) => {
    const slide = (await window.slidesApi.getRenderSlides())?.[slideIndex]
    if (!slide) return []
    return slide.nodes.map((n) => {
      const node = n as typeof n & { name?: string; ole?: boolean; media?: unknown }
      return {
        sourceId: n.sourceId,
        type: n.type,
        name: node.name ?? '',
        ole: !!node.ole,
        media: !!node.media,
        x: n.box.x / slide.widthPx,
        y: n.box.y / slide.heightPx,
        w: n.box.w / slide.widthPx,
        h: n.box.h / slide.heightPx,
      }
    })
  }, slideIndex)

const inkCount = async (page: Page, slideIndex = 0): Promise<number> =>
  (await seen(page, slideIndex)).filter((n) => n.name.startsWith('aislides-ink')).length

/** a point of the slide (fractions of its width and height) in window coordinates */
async function slidePoint(page: Page, fx: number, fy: number): Promise<[number, number]> {
  const r = await page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    const content = document.querySelector('.stage-wrap .konvajs-content')!
    const b = content.getBoundingClientRect()
    // the stage carries the same bleed ring on every side of the slide
    const k = b.width / (slide!.widthPx + 320)
    return { x: b.x + 160 * k, y: b.y + 160 * k, w: slide!.widthPx * k, h: slide!.heightPx * k }
  })
  return [r.x + fx * r.w, r.y + fy * r.h]
}

/** the same for the slide as the show (or the presenter's stage) draws it */
async function shownPoint(
  page: Page,
  selector: string,
  fx: number,
  fy: number,
): Promise<[number, number]> {
  const b = (await page.locator(selector).first().boundingBox())!
  return [b.x + fx * b.width, b.y + fy * b.height]
}

async function drag(page: Page, from: [number, number], via: Array<[number, number]>) {
  await page.mouse.move(from[0], from[1])
  await page.mouse.down()
  for (const [x, y] of via) await page.mouse.move(x, y, { steps: 8 })
  await page.mouse.up()
}

const tab = (page: Page, name: string) =>
  page.locator('.ribbon-tab').filter({ hasText: new RegExp(`^${name}$`) })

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

const pickFrom = async (page: Page, dropdown: number, label: string) => {
  await page.locator('.action-settings-dlg .gs-dd-btn').nth(dropdown).click()
  await page.locator('.gs-dd-pop .gs-dd-item', { hasText: label }).first().click()
}

const centre = (n: Seen): [number, number] => [n.x + n.w / 2, n.y + n.h / 2]

test('Action Settings are written as PowerPoint writes them and run in the show and Presenter View', async () => {
  test.setTimeout(300_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-actions-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const { app, page } = await launch(dir, pptx)
  try {
    // nothing selected: the command is off
    await expect.poll(() => clickMenu(app, ['Insert', 'Action Settings…'])).toBe('disabled')
    // each slide of the deck holds one box; a shape's render node does not carry its name
    const button = (await seen(page))[0]!
    await page.mouse.click(...(await slidePoint(page, ...centre(button))))
    await expect.poll(() => clickMenu(app, ['Insert', 'Action Settings…'])).toBe('clicked')

    const dialog = page.getByRole('dialog', { name: 'Action Settings' })
    await expect(dialog).toBeVisible()
    await expect(dialog.getByRole('radio', { name: 'None' })).toBeChecked()
    await dialog.getByRole('radio', { name: 'Hyperlink to' }).check()
    // a deck without custom shows: the entry is there, greyed
    await page.locator('.action-settings-dlg .gs-dd-btn').first().click()
    await expect(page.locator('.gs-dd-pop .gs-dd-item', { hasText: 'Custom Show…' })).toBeDisabled()
    await page.locator('.gs-dd-pop .gs-dd-item', { hasText: 'Last Slide' }).first().click()
    await dialog.getByRole('checkbox', { name: 'Highlight click' }).check()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-action-settings.png' })
    await dialog.getByRole('button', { name: 'OK' }).click()
    await expect(dialog).toHaveCount(0)
    await expect
      .poll(() => page.evaluate(async () => (await window.slidesApi.getSlideActions(0))[0]?.click))
      .toEqual({ link: { kind: 'action', action: 'lastslide' }, highlight: true })

    // the pointer over the box on the last slide goes back to the first one
    await page.locator('.thumb').nth(2).click()
    await expect(page.locator('.thumb').nth(2)).toHaveClass(/active/)
    const hover = (await seen(page, 2))[0]!
    // the canvas is still settling on the slide just picked: click until the box is selected
    await expect
      .poll(async () => {
        await page.mouse.click(...(await slidePoint(page, ...centre(hover))))
        return clickMenu(app, ['Insert', 'Action Settings…'])
      })
      .toBe('clicked')
    await expect(dialog).toBeVisible()
    await dialog.getByRole('tab', { name: 'Mouse Over' }).click()
    await dialog.getByRole('radio', { name: 'Hyperlink to' }).check()
    await pickFrom(page, 0, 'First Slide')
    await dialog.getByRole('button', { name: 'OK' }).click()
    await expect(dialog).toHaveCount(0)
    await expect
      .poll(() => page.evaluate(async () => (await window.slidesApi.getSlideActions(2))[0]?.hover))
      .toEqual({ link: { kind: 'action', action: 'firstslide' } })

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const zip = await JSZip.loadAsync(await readFile(pptx))
    expect(await zip.file('ppt/slides/slide1.xml')!.async('string')).toMatch(
      /name="Button"[^>]*><a:hlinkClick [^>]*r:id="" action="ppaction:\/\/hlinkshowjump\?jump=lastslide" highlightClick="1"\/>/,
    )
    expect(await zip.file('ppt/slides/slide3.xml')!.async('string')).toMatch(
      /<a:hlinkHover [^>]*r:id="" action="ppaction:\/\/hlinkshowjump\?jump=firstslide"\/>/,
    )

    // the show: the click jumps instead of turning one page, the pointer alone jumps back
    expect(await clickMenu(app, ['Slide Show', 'Play from Start'])).toBe('clicked')
    const counter = page.locator('.slideshow .ss-counter')
    await expect(counter).toHaveText('1 / 3', { timeout: 15_000 })
    const stage = '.slideshow .ss-frame > div'
    // the show reads every slide's actions as it opens
    await page.waitForTimeout(800)
    await page.mouse.click(...(await shownPoint(page, stage, ...centre(button))))
    await expect(counter).toHaveText('3 / 3')
    await page.mouse.move(...(await shownPoint(page, stage, 0.5, 0.8)))
    await page.mouse.move(...(await shownPoint(page, stage, ...centre(hover))), { steps: 6 })
    await expect(counter).toHaveText('1 / 3')
    await page.keyboard.press('Escape')
    await expect(page.locator('.slideshow')).toHaveCount(0)

    // Presenter View follows the same action from its own stage
    await page.locator('.thumb').first().click()
    expect(await clickMenu(app, ['Slide Show', 'Presenter View'])).toBe('clicked')
    const label = page.locator('.pv-nav-label')
    await expect(label).toHaveText('Slide 1 of 3', { timeout: 15_000 })
    await page.waitForTimeout(800)
    await page.mouse.click(...(await shownPoint(page, '.pv-stagebox', ...centre(button))))
    await expect(label).toHaveText('Slide 3 of 3')
    await page.keyboard.press('Escape')
    await expect(page.locator('.pv-stagebox')).toHaveCount(0)
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Hyperlink to Custom Show is written as PowerPoint writes it, shown again in the dialog, and played with and without return', async () => {
  test.setTimeout(300_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-action-show-'))
  const pptx = join(dir, 'deck.pptx')
  // the show plays slide 3 then slide 2; the second box links to a show the deck does not have
  await buildPptx(
    pptx,
    '<p:custShowLst><p:custShow name="Tail" id="5"><p:sldLst><p:sld r:id="rId3"/><p:sld r:id="rId2"/></p:sldLst></p:custShow></p:custShowLst>',
    box(5, 'Gone', 6858000).replace(
      '<p:cNvPr id="5" name="Gone"/>',
      `<p:cNvPr id="5" name="Gone"><a:hlinkClick ${R} r:id="" action="ppaction://customshow?id=9&amp;return=true"/></p:cNvPr>`,
    ),
  )
  const { app, page } = await launch(dir, pptx)
  const dialog = page.getByRole('dialog', { name: 'Action Settings' })
  const picker = page.getByRole('dialog', { name: 'Link To Custom Show' })
  const openOn = async (index: number) => {
    // the object answers to a new id after each change: look it up again
    await expect
      .poll(async () => {
        const target = (await seen(page))[index]!
        await page.mouse.click(...(await slidePoint(page, ...centre(target))))
        return clickMenu(app, ['Insert', 'Action Settings…'])
      })
      .toBe('clicked')
    await expect(dialog).toBeVisible()
  }
  const clickOf = (index: number) =>
    page.evaluate(async (index) => (await window.slidesApi.getSlideActions(0))[index]?.click, index)
  const savedSlide = async () => {
    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    return (await JSZip.loadAsync(await readFile(pptx)))
      .file('ppt/slides/slide1.xml')!
      .async('string')
  }
  try {
    const [button, gone] = await seen(page)
    await openOn(0)
    await dialog.getByRole('radio', { name: 'Hyperlink to' }).check()
    await page.locator('.action-settings-dlg .gs-dd-btn').first().click()
    await expect(page.locator('.gs-dd-pop .gs-dd-item')).toHaveText([
      'Next Slide',
      'Previous Slide',
      'First Slide',
      'Last Slide',
      'Last Slide Viewed',
      'End Show',
      'Custom Show…',
      'Slide…',
      'URL…',
      'Other PowerPoint Presentation…',
      'Other File…',
    ])
    await page.locator('.gs-dd-pop .gs-dd-item', { hasText: 'Custom Show…' }).click()
    await expect(picker).toBeVisible()
    // nothing is chosen for the reader, and OK waits for a choice
    const tail = picker.getByRole('option', { name: 'Tail' })
    await expect(tail).toHaveAttribute('aria-selected', 'false')
    await expect(picker.getByRole('button', { name: 'OK' })).toBeDisabled()
    await tail.click()
    await expect(tail).toHaveAttribute('aria-selected', 'true')
    await expect(picker.getByRole('checkbox', { name: 'Show and return' })).not.toBeChecked()
    await picker.getByRole('checkbox', { name: 'Show and return' }).check()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-action-custom-show.png' })
    await picker.getByRole('button', { name: 'OK' }).click()
    await expect(picker).toHaveCount(0)
    await expect(dialog.locator('.action-show-name')).toHaveText('Tail')
    await expect(dialog.locator('.action-show-return')).toHaveText('Show and return')
    await dialog.getByRole('button', { name: 'OK' }).click()
    await expect(dialog).toHaveCount(0)
    await expect
      .poll(() => clickOf(0))
      .toEqual({ link: { kind: 'customshow', id: 5, return: true } })

    // the link to a show that is gone reads as itself, and survives a change beside it
    await openOn(1)
    await expect(dialog.getByRole('radio', { name: 'Hyperlink to' })).toBeChecked()
    await expect(dialog.locator('.gs-dd-btn').first()).toHaveText('Custom Show…')
    await expect(dialog.locator('.action-show-name')).toHaveText(
      'This custom show is no longer in the presentation',
    )
    await expect(dialog.locator('.action-show-return')).toBeVisible()
    await dialog.getByRole('checkbox', { name: 'Highlight click' }).check()
    await dialog.getByRole('button', { name: 'OK' }).click()
    await expect(dialog).toHaveCount(0)
    await expect
      .poll(() => clickOf(1))
      .toEqual({ link: { kind: 'customshow', id: 9, return: true }, highlight: true })

    const xml = await savedSlide()
    expect(xml).toMatch(
      /name="Button"[^>]*><a:hlinkClick [^>]*r:id="" action="ppaction:\/\/customshow\?id=5&amp;return=true"\/>/,
    )
    expect(xml).toMatch(
      /name="Gone"[^>]*><a:hlinkClick [^>]*r:id="" action="ppaction:\/\/customshow\?id=9&amp;return=true" highlightClick="1"\/>/,
    )

    // the show: the gone show does nothing; the other plays its two slides and comes back
    expect(await clickMenu(app, ['Slide Show', 'Play from Start'])).toBe('clicked')
    const counter = page.locator('.slideshow .ss-counter')
    await expect(counter).toHaveText('1 / 3', { timeout: 15_000 })
    const stage = '.slideshow .ss-frame > div'
    await page.waitForTimeout(800)
    await page.mouse.click(...(await shownPoint(page, stage, ...centre(gone!))))
    await page.waitForTimeout(300)
    await expect(counter).toHaveText('1 / 3')
    await page.mouse.click(...(await shownPoint(page, stage, ...centre(button!))))
    await expect(counter).toHaveText('1 / 2')
    await page.keyboard.press('ArrowRight')
    await expect(counter).toHaveText('2 / 2')
    await page.keyboard.press('ArrowRight')
    await expect(counter).toHaveText('1 / 3')
    await page.keyboard.press('ArrowRight')
    await expect(counter).toHaveText('2 / 3')
    await page.keyboard.press('Escape')
    await expect(page.locator('.slideshow')).toHaveCount(0)

    // Use Presenter View inside the linked show: Presenter View goes on with it and comes back to the link
    expect(await clickMenu(app, ['Slide Show', 'Play from Start'])).toBe('clicked')
    await expect(counter).toHaveText('1 / 3', { timeout: 15_000 })
    await page.waitForTimeout(800)
    await page.mouse.click(...(await shownPoint(page, stage, ...centre(button!))))
    await expect(counter).toHaveText('1 / 2')
    await page.keyboard.press('ArrowRight')
    await expect(counter).toHaveText('2 / 2')
    await page.locator('.slideshow').click({ button: 'right', position: { x: 40, y: 40 } })
    await page
      .locator('.ctx-menu')
      .first()
      .getByText('Use Presenter View', { exact: true })
      .click({ timeout: 15_000 })
    const handed = page.locator('.pv-nav-label')
    await expect(handed).toHaveText('Slide 2 of 2', { timeout: 15_000 })
    await expect(page.locator('.slideshow')).toHaveCount(0)
    await page.keyboard.press('ArrowRight')
    await expect(handed).toHaveText('Slide 1 of 3')
    await page.keyboard.press('Escape')
    await expect(page.locator('.pv-stagebox')).toHaveCount(0)

    // Presenter View plays the same link, and shows the link's slide as what comes next
    await page.locator('.thumb').first().click()
    expect(await clickMenu(app, ['Slide Show', 'Presenter View'])).toBe('clicked')
    const label = page.locator('.pv-nav-label')
    await expect(label).toHaveText('Slide 1 of 3', { timeout: 15_000 })
    await page.waitForTimeout(800)
    await page.mouse.click(...(await shownPoint(page, '.pv-stagebox', ...centre(button!))))
    await expect(label).toHaveText('Slide 1 of 2')
    await page.keyboard.press('ArrowRight')
    await expect(label).toHaveText('Slide 2 of 2')
    await expect(page.locator('.pv-next .pv-next-none')).toHaveCount(0)
    // Use Slide Show inside the linked show: the show goes on with it and comes back to the link
    await page.locator('.pv-top-btn', { hasText: 'Use Slide Show' }).click()
    await expect(counter).toHaveText('2 / 2', { timeout: 15_000 })
    await expect(page.locator('.pv-stagebox')).toHaveCount(0)
    await page.keyboard.press('ArrowRight')
    await expect(counter).toHaveText('1 / 3')
    await page.keyboard.press('Escape')
    await expect(page.locator('.slideshow')).toHaveCount(0)

    // without Show and return the show goes on as the custom show and ends with it
    await page.locator('.thumb').first().click()
    await openOn(0)
    await expect(dialog.locator('.action-show-name')).toHaveText('Tail')
    await page.locator('.action-settings-dlg .gs-dd-btn').first().click()
    await page.locator('.gs-dd-pop .gs-dd-item', { hasText: 'Custom Show…' }).click()
    await expect(picker.getByRole('checkbox', { name: 'Show and return' })).toBeChecked()
    await picker.getByRole('checkbox', { name: 'Show and return' }).uncheck()
    await picker.getByRole('button', { name: 'OK' }).click()
    await expect(dialog.locator('.action-show-return')).toHaveCount(0)
    await dialog.getByRole('button', { name: 'OK' }).click()
    await expect(dialog).toHaveCount(0)
    await expect.poll(() => clickOf(0)).toEqual({ link: { kind: 'customshow', id: 5 } })
    expect(await savedSlide()).toMatch(
      /name="Button"[^>]*><a:hlinkClick [^>]*r:id="" action="ppaction:\/\/customshow\?id=5"\/>/,
    )

    expect(await clickMenu(app, ['Slide Show', 'Play from Start'])).toBe('clicked')
    await expect(counter).toHaveText('1 / 3', { timeout: 15_000 })
    await page.waitForTimeout(800)
    await page.mouse.click(...(await shownPoint(page, stage, ...centre(button!))))
    await expect(counter).toHaveText('1 / 2')
    await page.keyboard.press('ArrowRight')
    await expect(counter).toHaveText('2 / 2')
    await page.keyboard.press('ArrowRight')
    await expect(page.locator('.slideshow .ss-end')).toBeVisible()
    await page.keyboard.press('Escape')
    await expect(page.locator('.slideshow')).toHaveCount(0)
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('an action button is drawn from the Insert menu with its jump, and Action Settings opens on it', async () => {
  test.setTimeout(240_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-action-button-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const { app, page } = await launch(dir, pptx)
  try {
    expect(await clickMenu(app, ['Insert', 'Action Buttons', 'Home'])).toBe('clicked')
    await drag(page, await slidePoint(page, 0.4, 0.5), [
      await slidePoint(page, 0.5, 0.6),
      await slidePoint(page, 0.6, 0.75),
    ])
    const dialog = page.getByRole('dialog', { name: 'Action Settings' })
    await expect(dialog).toBeVisible({ timeout: 15_000 })
    await expect(dialog.getByRole('radio', { name: 'Hyperlink to' })).toBeChecked()
    await expect(dialog.locator('.gs-dd-btn').first()).toHaveText('First Slide')
    await dialog.getByRole('button', { name: 'Cancel' }).click()

    // the gallery offers the twelve buttons as PowerPoint's Shapes gallery does
    await tab(page, 'Insert').click()
    await (await ribbonControl(page, 'insertIllustrations', /^Shapes$/)).click()
    await expect(page.locator('.rb-shape-cell[aria-label="Back or Previous"]')).toBeVisible()
    await expect(page.locator('.rb-shape-gallery .rb-drop-title').last()).toHaveText(
      'Action Buttons',
    )
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-action-buttons-gallery.png' })
    await page.keyboard.press('Escape')

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const xml = await (
      await JSZip.loadAsync(await readFile(pptx))
    )
      .file('ppt/slides/slide1.xml')!
      .async('string')
    expect(xml).toContain('<a:prstGeom prst="actionButtonHome">')
    expect(xml).toMatch(
      /<a:hlinkClick [^>]*action="ppaction:\/\/hlinkshowjump\?jump=firstslide"\/>/,
    )
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Draw: part erasers, Lasso Select, and Review > Hide Ink with Delete All Ink', async () => {
  test.setTimeout(300_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-ink-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx)
  const { app, page } = await launch(dir, pptx)
  const undo = process.platform === 'darwin' ? 'Meta+z' : 'Control+z'
  try {
    await tab(page, 'Draw').click()
    await expect(page.getByRole('button', { name: 'Erase All' })).toHaveCount(0)
    await page.locator('.ink-pen-slot').first().click()
    const overlay = '.ink-overlay'
    await expect(page.locator(overlay)).toBeVisible()
    // one long stroke across the lower half
    await drag(page, await shownPoint(page, overlay, 0.2, 0.7), [
      await shownPoint(page, overlay, 0.5, 0.7),
      await shownPoint(page, overlay, 0.8, 0.7),
    ])
    await expect.poll(() => inkCount(page)).toBe(1)

    // Eraser menu: PowerPoint's four, and the small one cuts the stroke in two
    await page.getByRole('button', { name: 'Eraser options', exact: true }).click()
    await expect(page.locator('.rb-drop.rb-menu [role="menuitemradio"]')).toHaveText([
      'Stroke Eraser',
      'Small Eraser',
      'Medium Eraser',
      'Segment Eraser',
    ])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-eraser-menu.png' })
    await page.getByRole('menuitemradio', { name: 'Small Eraser' }).click()
    await expect(page.locator(overlay)).toHaveAttribute('data-eraser', 'small')
    await drag(page, await shownPoint(page, overlay, 0.5, 0.6), [
      await shownPoint(page, overlay, 0.5, 0.7),
      await shownPoint(page, overlay, 0.5, 0.8),
    ])
    await expect.poll(() => inkCount(page)).toBe(2)
    // one step back gives the whole stroke again
    await page.keyboard.press('Escape')
    await page.keyboard.press(undo)
    await expect.poll(() => inkCount(page)).toBe(1)

    // Lasso Select: a loop round the stroke selects it, Delete removes it
    await page.getByRole('button', { name: 'Lasso Select', exact: true }).click()
    await expect(page.locator(overlay)).toHaveClass(/ink-tool-lasso/)
    await drag(page, await shownPoint(page, overlay, 0.1, 0.55), [
      await shownPoint(page, overlay, 0.9, 0.55),
      await shownPoint(page, overlay, 0.9, 0.85),
      await shownPoint(page, overlay, 0.1, 0.85),
      await shownPoint(page, overlay, 0.1, 0.56),
    ])
    await expect(page.locator(overlay)).toHaveCount(0)
    await page.keyboard.press('Delete')
    await expect.poll(() => inkCount(page)).toBe(0)
    await page.keyboard.press(undo)
    await expect.poll(() => inkCount(page)).toBe(1)

    // Review > Hide Ink: PowerPoint's three items; Delete All Ink in Presentation empties the deck of ink
    await tab(page, 'Review').click()
    const hideInk = page
      .locator('.ribbon-body button.rb-big:not(.rb-group-fold)')
      .filter({ hasText: /^Hide Ink$/ })
    await hideInk.click()
    const items = page.locator('.rb-drop .rb-menu button')
    await expect(items).toHaveText([
      'Hide Ink',
      'Delete All Ink on Slide',
      'Delete All Ink in Presentation',
    ])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-hide-ink-menu.png' })
    await items.nth(0).click()
    await hideInk.click()
    await expect(items.nth(0)).toHaveAttribute('aria-checked', 'true')
    // hidden ink is still in the file
    expect(await inkCount(page)).toBe(1)
    await items.nth(2).click()
    await expect.poll(() => inkCount(page)).toBe(0)
    await hideInk.click()
    await expect(items.nth(1)).toBeDisabled()
    await expect(items.nth(2)).toBeDisabled()
    await page.keyboard.press('Escape')
    expect(await clickMenu(app, ['Edit', 'Undo'])).toBe('clicked')
    await expect.poll(() => inkCount(page)).toBe(1)
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})

test('Insert: Screenshot of a window and a screen clipping, an embedded Object, and Record Audio', async () => {
  test.setTimeout(300_000)
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-insert-'))
  const pptx = join(dir, 'deck.pptx')
  const docx = join(dir, 'Report.docx')
  await buildPptx(pptx)
  await writeFile(
    docx,
    Buffer.concat([Buffer.from([0x50, 0x4b, 3, 4]), Buffer.from(' embedded document')]),
  )
  const { app, page } = await launch(dir, pptx, [
    '--use-fake-device-for-media-stream',
    '--use-fake-ui-for-media-stream',
  ])
  const pictures = async () => (await seen(page)).filter((n) => n.type === 'picture')
  try {
    // the OS capturer, the file dialog and the hand-off to another app are host-dependent: stub them
    await app.evaluate(
      ({ desktopCapturer, nativeImage, systemPreferences, dialog, shell }, docx) => {
        const pixel =
          'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
        const frame = nativeImage.createFromDataURL(pixel).resize({ width: 800, height: 600 })
        desktopCapturer.getSources = async () =>
          [
            { id: 'screen:0:0', name: 'Mock Screen', thumbnail: frame },
            { id: 'window:7:0', name: 'Mock Window', thumbnail: frame },
          ] as never
        systemPreferences.getMediaAccessStatus = () => 'granted'
        dialog.showOpenDialog = (async () => ({ canceled: false, filePaths: [docx] })) as never
        const scope = globalThis as { __opened?: string[] }
        scope.__opened = []
        shell.openPath = async (path: string) => {
          scope.__opened!.push(path)
          return ''
        }
      },
      docx,
    )

    await tab(page, 'Insert').click()
    await (await ribbonControl(page, 'insertImages', /^Screenshot$/)).click()
    const dialog = page.getByRole('dialog', { name: 'Screenshot' })
    await expect(dialog).toBeVisible()
    await expect(dialog.locator('.screenshot-grid[data-kind="window"] button')).toHaveText([
      'Mock Window',
    ])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-screenshot-picker.png' })
    await dialog.locator('.screenshot-grid[data-kind="window"] button').click()
    await expect(dialog).toHaveCount(0, { timeout: 20_000 })
    await expect.poll(async () => (await pictures()).length).toBe(1)
    const whole = (await pictures())[0]!

    // Screen Clipping: the part dragged over is what goes in
    await tab(page, 'Insert').click()
    await (await ribbonControl(page, 'insertImages', /^Screenshot$/)).click()
    await dialog.locator('.screenshot-grid[data-kind="screen"] button').click()
    const clipping = page.getByRole('dialog', { name: 'Screen Clipping' })
    await expect(clipping.locator('.screenshot-clip img')).toBeVisible({ timeout: 20_000 })
    await drag(page, await shownPoint(page, '.screenshot-clip img', 0.25, 0.25), [
      await shownPoint(page, '.screenshot-clip img', 0.5, 0.4),
      await shownPoint(page, '.screenshot-clip img', 0.75, 0.5),
    ])
    await expect(clipping.getByTestId('screenshot-clip-rect')).toBeVisible()
    await clipping.getByRole('button', { name: 'Insert' }).click()
    await expect(clipping).toHaveCount(0, { timeout: 20_000 })
    await expect.poll(async () => (await pictures()).length).toBe(2)
    const clipped = (await pictures()).find((n) => n.sourceId !== whole.sourceId)!
    // half the width and a quarter of the height of the 4:3 capture, on a 16:9 slide
    const aspect = (n: Seen) => (n.w * 16) / (n.h * 9)
    expect(aspect(whole)).toBeCloseTo(4 / 3, 1)
    expect(aspect(clipped)).toBeGreaterThan(2.3)
    expect(aspect(clipped)).toBeLessThan(3)

    // Object…: the picked file is embedded whole and shown as an icon
    expect(await clickMenu(app, ['Insert', 'Object…'])).toBe('clicked')
    await page
      .getByRole('dialog', { name: 'Insert Object' })
      .getByRole('button', { name: 'From File…' })
      .click()
    await expect.poll(async () => (await seen(page)).filter((n) => n.ole).length).toBe(1)
    const object = (await seen(page)).find((n) => n.ole)!
    await page.keyboard.press('Escape')
    await page.mouse.dblclick(...(await slidePoint(page, ...centre(object))))
    await expect
      .poll(() => app.evaluate(() => (globalThis as { __opened?: string[] }).__opened ?? []))
      .toHaveLength(1)
    const opened = await app.evaluate(() => (globalThis as { __opened?: string[] }).__opened![0]!)
    expect(opened.endsWith('Document.docx')).toBe(true)
    expect(await readFile(opened, 'latin1')).toContain('embedded document')

    // Record Audio…: a take from the (fake) microphone becomes an audio object
    expect(await clickMenu(app, ['Insert', 'Audio', 'Record Audio…'])).toBe('clicked')
    const record = page.getByRole('dialog', { name: 'Record Audio' })
    await expect(record).toBeVisible()
    await expect(record.getByRole('textbox')).toHaveValue('Recorded Sound')
    await record.getByRole('button', { name: 'Record', exact: true }).click()
    await expect(record.getByRole('button', { name: 'Stop', exact: true })).toBeEnabled({
      timeout: 20_000,
    })
    await page.waitForTimeout(1500)
    await record.getByRole('button', { name: 'Stop', exact: true }).click()
    await expect(record.getByRole('button', { name: 'Insert' })).toBeEnabled({ timeout: 20_000 })
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-record-audio.png' })
    await record.getByRole('button', { name: 'Insert' }).click()
    await expect(record).toHaveCount(0, { timeout: 20_000 })
    await expect.poll(async () => (await seen(page)).filter((n) => n.media).length).toBe(1)

    expect((await page.evaluate(() => window.slidesApi.save())).ok).toBe(true)
    const zip = await JSZip.loadAsync(await readFile(pptx))
    const xml = await zip.file('ppt/slides/slide1.xml')!.async('string')
    expect(xml).toMatch(
      /<p:oleObj [^>]*showAsIcon="1" r:id="rId\d+"[^>]* progId="Word\.Document\.12">/,
    )
    expect(
      Buffer.from(
        await zip.file('ppt/embeddings/Microsoft_Word_Document.docx')!.async('uint8array'),
      ).toString('latin1'),
    ).toContain('embedded document')
    expect(xml).toMatch(/<a:audioFile [^>]*r:link="rId\d+"/)
    expect(
      Object.keys(zip.files).filter((name) => /^ppt\/media\/.*\.wav$/.test(name)),
    ).toHaveLength(1)
  } finally {
    app.process().kill('SIGKILL')
    await rm(dir, { recursive: true, force: true }).catch(() => {})
  }
})
