import {
  test,
  expect,
  _electron as electron,
  type ElectronApplication,
  type Locator,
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
 * Format picks that reach more than one object, a picture reflection and table
 * cell margins, each read back from the saved file.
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

// two shapes of their own, then a group of two
const SHAPES =
  box(4, 914400, 457200, 'one') +
  box(5, 2743200, 457200, 'two') +
  '<p:grpSp><p:nvGrpSpPr><p:cNvPr id="6" name="Pair"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr><a:xfrm><a:off x="914400" y="2286000"/><a:ext cx="3200400" cy="914400"/>' +
  '<a:chOff x="914400" y="2286000"/><a:chExt cx="3200400" cy="914400"/></a:xfrm></p:grpSpPr>' +
  box(7, 914400, 2286000, 'three') +
  box(8, 2743200, 2286000, 'four') +
  '</p:grpSp>'

const PICTURE =
  '<p:pic><p:nvPicPr><p:cNvPr id="4" name="Photo"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
  '<p:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
  '<p:spPr><a:xfrm><a:off x="2514600" y="914400"/><a:ext cx="4114800" cy="2286000"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'

const picture = (id: number, x: number, y: number) =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="Photo ${id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
  '<p:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
  `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="1371600" cy="914400"/></a:xfrm>` +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
const group = (id: number, x: number, y: number, cx: number, inner: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="Group ${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="914400"/>` +
  `<a:chOff x="${x}" y="${y}"/><a:chExt cx="${cx}" cy="914400"/></a:xfrm></p:grpSpPr>${inner}</p:grpSp>`

// two pictures of their own; under the slide centre a group holding a picture and a
// group of two shapes
const NESTED =
  picture(4, 457200, 228600) +
  picture(5, 2286000, 228600) +
  group(
    6,
    1828800,
    2114550,
    5486400,
    picture(7, 1828800, 2114550) +
      group(
        8,
        3657600,
        2114550,
        3657600,
        box(9, 3657600, 2114550, 'deep') + box(10, 5943600, 2114550, 'down'),
      ),
  )

const cell = (word: string) =>
  `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${word}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>`
const TABLE =
  '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="Table"/><p:cNvGraphicFramePr>' +
  '<a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
  '<p:xfrm><a:off x="1828800" y="1371600"/><a:ext cx="5486400" cy="1828800"/></p:xfrm>' +
  '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
  '<a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="2743200"/><a:gridCol w="2743200"/></a:tblGrid>' +
  `<a:tr h="914400">${cell('a')}${cell('b')}</a:tr><a:tr h="914400">${cell('c')}${cell('d')}</a:tr>` +
  '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>'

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
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-format-leftovers-'))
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
  const folded = page.locator(`.ribbon-body [data-ribbon-group="${group}"] > button.rb-group-fold`)
  await revealInGroup(control.first(), folded.first())
  await control.click({ timeout: 15_000 })
}

async function showTab(page: Page, name: string): Promise<void> {
  const tab = page.locator('.ribbon-tab', { hasText: new RegExp(`^${name}$`) })
  await expect(tab).toBeVisible({ timeout: 15_000 })
  if (!(await tab.evaluate((el) => el.classList.contains('active')))) await tab.click()
}

/** A click inside the table's left column: the slide centre itself is the border between its two columns. */
async function clickCell(page: Page): Promise<void> {
  const stage = page.locator('.stage-wrap').first()
  const box = (await stage.boundingBox())!
  await stage.click({ position: { x: box.width / 2 - box.width * 0.06, y: box.height / 2 } })
}

/** The first object of the slide, selected as an object: a click on its text would open the text */
async function selectFirst(page: Page): Promise<void> {
  await page
    .locator('.stage-wrap')
    .first()
    .click({ position: { x: 5, y: 5 } })
  await page.keyboard.press('Tab')
}

const pick = { timeout: 15_000 }
const finish = async (app: ElectronApplication, dir: string) => {
  // an unsaved deck asks before closing, and nobody answers
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

test('a Shape Effects or Text Outline pick reaches every selected shape and the members of a selected group, as one undo step', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(SHAPES)
  try {
    await page.locator('.stage-wrap').first().click()
    await page.keyboard.press('ControlOrMeta+a')
    await showTab(page, 'Shape Format')

    await openControl(page, 'shpStyles', 'Shape Effects')
    await page.locator('.rb-pic-effects .rb-sub-trigger', { hasText: 'Shadow' }).click(pick)
    await page.locator('.rb-pic-effects button', { hasText: /^Offset: Bottom Right$/ }).click(pick)
    await expect.poll(async () => count(await slideXml(page, pptx), /<a:outerShdw /g)).toBe(4)

    await page.evaluate(() => window.slidesApi.undo())
    expect(count(await slideXml(page, pptx), /<a:outerShdw /g)).toBe(0)
    await page.evaluate(() => window.slidesApi.redo())
    expect(count(await slideXml(page, pptx), /<a:outerShdw /g)).toBe(4)

    await openControl(page, 'shpWordArt', 'Text Outline')
    await page.locator('.rb-drop .rb-menu button', { hasText: /^1\.5 pt$/ }).click(pick)
    await expect
      .poll(async () => count(await slideXml(page, pptx), /<a:rPr[^>]*><a:ln w="19050">/g))
      .toBe(4)
    await page.evaluate(() => window.slidesApi.undo())
    const xml = await slideXml(page, pptx)
    expect(count(xml, /<a:ln w="19050">/g)).toBe(0)
    expect(count(xml, /<a:outerShdw /g)).toBe(4)
  } finally {
    await finish(app, dir)
  }
})

test("Picture Effects gives a picture a reflection under PowerPoint's name and takes it away", async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(PICTURE)
  try {
    await page.locator('.stage-wrap').first().click()
    await expect(page.locator('.ribbon-tab.active')).toHaveText('Picture Format', pick)

    await openControl(page, 'picStyles', 'Picture Effects')
    await page.locator('.rb-pic-effects .rb-sub-trigger', { hasText: 'Reflection' }).click(pick)
    await page
      .locator('.rb-pic-effects button', { hasText: /^Half Reflection: 4 point offset$/ })
      .click(pick)
    await expect
      .poll(() => slideXml(page, pptx))
      .toContain(
        '<a:effectLst><a:reflection blurRad="6350" stA="50000" endA="300" endPos="55500" dist="50800" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/></a:effectLst>',
      )

    await openControl(page, 'picStyles', 'Picture Effects')
    await page.locator('.rb-pic-effects .rb-sub-trigger', { hasText: 'Reflection' }).click(pick)
    await page.locator('.rb-fx-items button', { hasText: /^None$/ }).click(pick)
    await expect.poll(() => slideXml(page, pptx)).not.toContain('a:reflection')
  } finally {
    await finish(app, dir)
  }
})

for (const [name, objects, tabName, group, label] of [
  ['Shape Effects', SHAPES, 'Shape Format', 'shpStyles', 'Shape Effects'],
  ['Picture Effects', PICTURE, 'Picture Format', 'picStyles', 'Picture Effects'],
] as const)
  test(`in the narrowest window the nine Reflection variations of ${name} are all on screen and the last one works`, async () => {
    test.setTimeout(180_000)
    const { app, page, dir, pptx } = await openDeck(objects)
    try {
      await app.evaluate(({ BrowserWindow }) => {
        for (const w of BrowserWindow.getAllWindows())
          w.setBounds({ x: 0, y: 0, width: 720, height: 800 })
      })
      await expect.poll(() => page.evaluate(() => innerWidth)).toBeLessThanOrEqual(720)
      await page.locator('.stage-wrap').first().click()
      if (objects === SHAPES) await page.keyboard.press('ControlOrMeta+a')
      await showTab(page, tabName)
      await openControl(page, group, label)

      await page.locator('.rb-pic-effects .rb-sub-trigger', { hasText: 'Reflection' }).click(pick)
      const picks = page.locator('.rb-pic-effects-grid button')
      await expect(picks).toHaveCount(9)
      const off = await picks.evaluateAll((buttons) =>
        buttons
          .map((b) => ({ name: b.textContent, r: b.getBoundingClientRect() }))
          .filter(({ r }) => r.left < 0 || r.right > innerWidth || r.bottom > innerHeight)
          .map(({ name }) => name),
      )
      expect(off).toEqual([])

      await picks.filter({ hasText: /^Full Reflection: 8 point offset$/ }).click(pick)
      await expect
        .poll(() => slideXml(page, pptx))
        .toMatch(/<a:reflection [^>]*endA="295" endPos="92000" dist="101600"/)
    } finally {
      await finish(app, dir)
    }
  })

test('Picture Effects reaches every selected picture and the members of a group, through the group inside it, as one undo step', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(NESTED)
  try {
    await page.locator('.stage-wrap').first().click()
    await page.keyboard.press('ControlOrMeta+a')
    await expect(page.locator('.ribbon-tab.active')).toHaveText('Picture Format', pick)

    await openControl(page, 'picStyles', 'Picture Effects')
    await page.locator('.rb-pic-effects .rb-sub-trigger', { hasText: 'Shadow' }).click(pick)
    await page.locator('.rb-pic-effects button', { hasText: /^Offset: Bottom Right$/ }).click(pick)
    // three pictures and the two shapes two groups down
    await expect.poll(async () => count(await slideXml(page, pptx), /<a:outerShdw /g)).toBe(5)
    expect(count(await slideXml(page, pptx), /<p:pic>(?:(?!<\/p:pic>).)*<a:outerShdw /gs)).toBe(3)

    await page.evaluate(() => window.slidesApi.undo())
    expect(count(await slideXml(page, pptx), /<a:outerShdw /g)).toBe(0)
  } finally {
    await finish(app, dir)
  }
})

test('Text Fill and Text Outline on a selected group reach the text of the group inside it', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(NESTED)
  try {
    // the group lies under the slide centre
    await page.locator('.stage-wrap').first().click()
    await showTab(page, 'Shape Format')

    await openControl(page, 'shpWordArt', 'Text Outline')
    await page.locator('.rb-drop .rb-menu button', { hasText: /^1\.5 pt$/ }).click(pick)
    await expect
      .poll(async () => count(await slideXml(page, pptx), /<a:rPr[^>]*><a:ln w="19050">/g))
      .toBe(2)

    await openControl(page, 'shpWordArt', 'Text Fill')
    await page.locator('.rb-color-pop .gcp-standard-row .gcp-swatch').first().click(pick)
    await expect
      .poll(async () =>
        count(await slideXml(page, pptx), /<\/a:ln><a:solidFill><a:srgbClr val="[0-9A-F]{6}"\/>/g),
      )
      .toBe(2)

    await page.evaluate(() => window.slidesApi.undo())
    await page.evaluate(() => window.slidesApi.undo())
    expect(await slideXml(page, pptx)).not.toContain('<a:ln w="19050">')
  } finally {
    await finish(app, dir)
  }
})

/** pick an entry of a dialog's list */
const choose = async (list: Locator, name: string) => {
  await list.click(pick)
  await list.locator('..').getByRole('option', { name, exact: true }).click(pick)
}

test('Cell Margins > Custom Margins sets the sides typed, as one undo step, and reopens with what the cells have', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(TABLE)
  try {
    const openCustom = async () => {
      await showTab(page, 'Table Layout')
      await openControl(page, 'tblAlign', 'Cell Margins')
      await page.locator('.rb-drop .rb-menu button', { hasText: /^Custom Margins…$/ }).click(pick)
      await expect(page.locator('.modal input')).toHaveCount(4)
      return page.locator('.modal input')
    }
    const ok = () => page.locator('.modal .modal-actions button.primary').click(pick)
    const inches = async (input: ReturnType<typeof page.locator>) =>
      parseFloat(await input.inputValue())

    // the table itself, not a cell of it
    await clickCell(page)
    await page.keyboard.press('Escape')
    let fields = await openCustom()
    expect(await inches(fields.nth(0))).toBeCloseTo(0.1, 2)
    expect(await inches(fields.nth(2))).toBeCloseTo(0.05, 2)
    await fields.nth(0).fill('0.3 in')
    await ok()
    await expect
      .poll(async () =>
        count(
          await slideXml(page, pptx),
          /<a:tcPr marL="274320" marR="91440" marT="45720" marB="45720"/g,
        ),
      )
      .toBe(4)

    await page.evaluate(() => window.slidesApi.undo())
    expect(await slideXml(page, pptx)).not.toMatch(/mar[LRTB]=/)
    await page.evaluate(() => window.slidesApi.redo())
    expect(count(await slideXml(page, pptx), /marL="274320"/g)).toBe(4)

    // one cell gets a top margin of its own: the whole table then agrees on three sides
    await clickCell(page)
    fields = await openCustom()
    expect(await inches(fields.nth(0))).toBeCloseTo(0.3, 2)
    await fields.nth(2).fill('0 in')
    await ok()
    await expect.poll(async () => count(await slideXml(page, pptx), /marT="0"/g)).toBe(1)

    await page.keyboard.press('Escape')
    fields = await openCustom()
    expect(await inches(fields.nth(0))).toBeCloseTo(0.3, 2)
    await expect(fields.nth(2)).toHaveValue('')
    // an unreadable value holds OK; a blank side is left as each cell has it
    await fields.nth(1).fill('wide')
    await expect(page.locator('.modal .modal-actions button.primary')).toBeDisabled()
    await fields.nth(1).fill('0 in')
    await ok()
    const xml = await slideXml(page, pptx)
    expect(count(xml, /marR="0"/g)).toBe(4)
    expect(count(xml, /marT="0"/g)).toBe(1)
    expect(count(xml, /marT="45720"/g)).toBe(3)

    // the dialog is PowerPoint's Cell Text Layout: alignment, direction and a margin in one undo step
    fields = await openCustom()
    const modal = page.locator('.modal.cell-text-layout-dlg')
    await expect(modal.locator('h2')).toHaveText('Cell Text Layout')
    await expect(modal.locator('h3')).toHaveText(['Text Layout', 'Internal Margin'])
    const anchor = modal.getByRole('button', { name: 'Vertical Alignment' })
    const direction = modal.getByRole('button', { name: 'Text Direction' })
    await expect(anchor).toHaveAttribute('data-value', 'top')
    await expect(direction).toHaveAttribute('data-value', 'horz')
    await choose(anchor, 'Bottom')
    await choose(direction, 'Rotate all text 270°')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-cell-text-layout.png' })
    await fields.nth(3).fill('0.2 in')
    await ok()
    // the direction is the last of the three commands to land
    await expect
      .poll(async () => count(await slideXml(page, pptx), /<a:tcPr[^>]*\bvert="vert270"/g))
      .toBe(4)
    const laid = await slideXml(page, pptx)
    expect(count(laid, /<a:tcPr[^>]*\banchor="b"/g)).toBe(4)
    expect(count(laid, /marB="182880"/g)).toBe(4)
    // the ribbon's own controls agree, and the dialog reopens on what was set
    fields = await openCustom()
    await expect(anchor).toHaveAttribute('data-value', 'bottom')
    await expect(direction).toHaveAttribute('data-value', 'vert270')
    await page.keyboard.press('Escape')
    await page.evaluate(() => window.slidesApi.undo())
    const undone = await slideXml(page, pptx)
    expect(undone).not.toMatch(/marB="182880"/)
    expect(undone).not.toMatch(/anchor="b"/)
    expect(undone).not.toMatch(/vert="vert270"/)
  } finally {
    await finish(app, dir)
  }
})

const fxPick = async (page: Page, category: string, item: string) => {
  await page.locator('.rb-pic-effects .rb-sub-trigger', { hasText: category }).click(pick)
  await page
    .locator('.rb-fx-items button', { hasText: new RegExp(`^${item}$`) })
    .first()
    .click(pick)
}

test("Bevel > No Bevel after a preset keeps the preset's scene and shadow over an empty sp3d; on a shape with a bevel alone the scene goes", async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(box(4, 3886200, 2114550, 'word'))
  try {
    await page.locator('.stage-wrap').first().click()
    await showTab(page, 'Shape Format')
    const SCENE =
      '<a:scene3d><a:camera prst="orthographicFront"><a:rot lat="0" lon="0" rev="0"/></a:camera>' +
      '<a:lightRig rig="balanced" dir="t"><a:rot lat="0" lon="0" rev="8700000"/></a:lightRig></a:scene3d>'

    await openControl(page, 'shpStyles', 'Shape Effects')
    await fxPick(page, 'Preset', 'Preset 2')
    await expect
      .poll(() => slideXml(page, pptx))
      .toContain(`${SCENE}<a:sp3d><a:bevelT w="190500" h="38100"/></a:sp3d>`)
    await openControl(page, 'shpStyles', 'Shape Effects')
    await fxPick(page, 'Bevel', 'None')
    await expect.poll(() => slideXml(page, pptx)).toContain(`${SCENE}<a:sp3d/></p:spPr>`)
    expect(await slideXml(page, pptx)).toContain('<a:outerShdw blurRad="44450" dist="27940"')

    // the file reopened in the app reads the same scene: saving again changes nothing
    const kept = await slideXml(page, pptx)
    await page.evaluate(() => window.slidesApi.undo())
    await page.evaluate(() => window.slidesApi.redo())
    expect(await slideXml(page, pptx)).toBe(kept)

    // Preset > None puts the light back too, so nothing of the scene is left
    await openControl(page, 'shpStyles', 'Shape Effects')
    await fxPick(page, 'Preset', 'None')
    await expect.poll(() => slideXml(page, pptx)).not.toMatch(/a:scene3d|a:sp3d/)

    await openControl(page, 'shpStyles', 'Shape Effects')
    await fxPick(page, 'Bevel', 'Circle')
    await expect.poll(() => slideXml(page, pptx)).toContain('<a:sp3d><a:bevelT/></a:sp3d>')
    await openControl(page, 'shpStyles', 'Shape Effects')
    await fxPick(page, 'Bevel', 'None')
    await expect.poll(() => slideXml(page, pptx)).not.toMatch(/a:scene3d|a:sp3d/)
  } finally {
    await finish(app, dir)
  }
})

test('Lock aspect ratio in the Format pane is written on the shape and makes Shift+arrow size both sides; 3-D Rotation > None after a preset takes the camera rotation alone', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(box(4, 3886200, 2114550, 'word'))
  try {
    const stage = page.locator('.stage-wrap').first()
    const toCanvas = () =>
      page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur?.())
    await selectFirst(page)
    await showTab(page, 'Shape Format')
    await openControl(page, 'shpStyles', 'Shape Effects')
    await fxPick(page, 'Preset', 'Preset 2')
    await expect.poll(() => slideXml(page, pptx)).toContain('<a:rot lat="0" lon="0" rev="0"/>')
    await openControl(page, 'shpStyles', 'Shape Effects')
    await fxPick(page, '3-D Rotation', 'None')
    await expect
      .poll(() => slideXml(page, pptx))
      .toContain(
        '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="balanced" dir="t">' +
          '<a:rot lat="0" lon="0" rev="8700000"/></a:lightRig></a:scene3d>' +
          '<a:sp3d><a:bevelT w="190500" h="38100"/></a:sp3d></p:spPr>',
      )
    const kept = await slideXml(page, pptx)
    expect(kept).toContain('<a:outerShdw blurRad="44450" dist="27940"')
    // the model agrees with the file: a step back and forth saves the same bytes
    await page.evaluate(() => window.slidesApi.undo())
    await page.evaluate(() => window.slidesApi.redo())
    expect(await slideXml(page, pptx)).toBe(kept)

    await selectFirst(page)
    // no lock: Shift+Right changes the width alone, about the centre
    await page.keyboard.press('Shift+ArrowRight')
    await expect
      .poll(() => slideXml(page, pptx))
      .toContain('<a:off x="3817620" y="2114550"/><a:ext cx="1508760" cy="914400"/>')

    await stage.click({ button: 'right' })
    await page.locator('.ctx-menu .ctx-item', { hasText: /^Size and Position…$/ }).click(pick)
    const lock = page.locator('.fp-checkrow', { hasText: 'Lock aspect ratio' }).locator('input')
    await expect(lock).not.toBeChecked(pick)
    await lock.check(pick)
    await expect
      .poll(() => slideXml(page, pptx))
      .toContain('<p:cNvSpPr><a:spLocks noChangeAspect="1"/></p:cNvSpPr>')
    // the shape is still selected and its tick is read back from the file
    await expect(lock).toBeChecked(pick)
    await toCanvas()
    await page.keyboard.press('Shift+ArrowRight')
    await expect
      .poll(() => slideXml(page, pptx))
      .toContain('<a:off x="3742182" y="2068830"/><a:ext cx="1659636" cy="1005840"/>')
    // one undo step each: the size, then the lock
    await page.evaluate(() => window.slidesApi.undo())
    await page.evaluate(() => window.slidesApi.undo())
    const undone = await slideXml(page, pptx)
    expect(undone).not.toContain('noChangeAspect')
    expect(undone).toContain('<a:ext cx="1508760" cy="914400"/>')
  } finally {
    await finish(app, dir)
  }
})

test("ticking Lock aspect ratio keeps the Size section's own state: Relative to original picture size stays off and the scale stays at 150%", async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(PICTURE)
  try {
    const stage = page.locator('.stage-wrap').first()
    await stage.click()
    await stage.click({ button: 'right' })
    await page.locator('.ctx-menu .ctx-item', { hasText: /^Size and Position…$/ }).click(pick)
    const check = (name: string) => page.locator('.fp-checkrow', { hasText: name }).locator('input')
    const scaleHeight = page.locator('.fp-prow', { hasText: 'Scale Height' }).locator('input')
    const relative = check('Relative to original picture size')
    await expect(relative).toBeChecked(pick)
    await relative.uncheck(pick)
    // the lock as the first edit of a picture another app wrote
    await check('Lock aspect ratio').check(pick)
    await expect.poll(() => slideXml(page, pptx)).toContain('noChangeAspect="1"')
    await expect(relative).not.toBeChecked()
    await check('Lock aspect ratio').uncheck(pick)
    await expect.poll(() => slideXml(page, pptx)).not.toContain('noChangeAspect')
    await expect(relative).not.toBeChecked()
    // against the size the picture was selected at
    await expect(scaleHeight).toHaveValue('100%', pick)
    await scaleHeight.fill('150')
    await scaleHeight.blur()
    await expect(scaleHeight).toHaveValue('150%', pick)
    await expect.poll(() => slideXml(page, pptx)).toContain('cy="3429000"')

    await check('Lock aspect ratio').check(pick)
    await expect.poll(() => slideXml(page, pptx)).toContain('<a:picLocks noChangeAspect="1"/>')
    // the same picture under a new id: nothing of the section starts over
    await expect(check('Lock aspect ratio')).toBeChecked(pick)
    await expect(relative).not.toBeChecked()
    await expect(scaleHeight).toHaveValue('150%')
    // and the next scale typed is taken from the same basis
    await scaleHeight.fill('100')
    await scaleHeight.blur()
    await expect.poll(() => slideXml(page, pptx)).toContain('cy="2286000"')

    // unticking is an edit of the same picture too
    await scaleHeight.fill('150')
    await scaleHeight.blur()
    await check('Lock aspect ratio').uncheck(pick)
    await expect.poll(() => slideXml(page, pptx)).not.toContain('noChangeAspect')
    await expect(relative).not.toBeChecked()
    await expect(scaleHeight).toHaveValue('150%')
  } finally {
    await finish(app, dir)
  }
})

test('a locked shape has the menu of an unlocked one with Unlock for Lock; a locked and an unlocked shape together have both, and Format Object…', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(
    box(4, 3886200, 2114550, 'word') + box(5, 457200, 228600, 'other'),
  )
  try {
    const stage = page.locator('.stage-wrap').first()
    const menu = async () => {
      await stage.click({ button: 'right' })
      await expect(page.locator('.ctx-menu')).toBeVisible(pick)
      return page.locator('.ctx-menu > *').evaluateAll((els) =>
        els.map((el) =>
          el.classList.contains('ctx-sep')
            ? '|'
            : (el.textContent ?? '')
                .replace(/[⌘⇧].*$/, '')
                .replace(/▸$/, '')
                .trim(),
        ),
      )
    }
    const row = (name: string) =>
      page.locator('.ctx-menu .ctx-item', { hasText: new RegExp(`^${name}$`) })
    await selectFirst(page)
    const free = await menu()
    expect(free).toContain('Lock')
    expect(free).toContain('Format Shape…')
    await expect(row('Edit Points')).toBeEnabled()
    await row('Lock').click(pick)
    await expect.poll(() => slideXml(page, pptx)).toContain('noMove="1"')

    const held = await menu()
    expect(held).toEqual(free.map((name) => (name === 'Lock' ? 'Unlock' : name)))
    await expect(row('Edit Points')).toBeDisabled()
    await page.keyboard.press('Escape')

    // both shapes: the locked one and the unlocked one
    await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur?.())
    await page.keyboard.press('ControlOrMeta+a')
    const mixed = await menu()
    const at = mixed.indexOf('Lock')
    expect(mixed.slice(at, at + 3)).toEqual(['Lock', 'Unlock', '|'])
    expect(mixed).toContain('Format Object…')
    expect(mixed).not.toContain('Format Shape…')
    await row('Unlock').click(pick)
    await expect.poll(() => slideXml(page, pptx)).not.toContain('noMove')

    const both = await menu()
    expect(both).toContain('Lock')
    expect(both).not.toContain('Unlock')
    expect(both).toContain('Format Shape…')
    await row('Lock').click(pick)
    await expect.poll(async () => count(await slideXml(page, pptx), /noMove="1"/g)).toBe(2)
  } finally {
    await finish(app, dir)
  }
})

test('Tab goes into a selected group and out past its last member; Shift+arrow changes one side of a shape about its centre', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(SHAPES)
  try {
    // an empty corner of the stage: nothing selected, the keys go to the canvas
    await page
      .locator('.stage-wrap')
      .first()
      .click({ position: { x: 5, y: 5 } })
    // the name of each object whose own frame carries a rotation
    const turned = async () => {
      const tokens = (await slideXml(page, pptx)).match(/ name="[^"]+"|<a:xfrm[^>]*>/g) ?? []
      return tokens.flatMap((tok, n) =>
        tok.startsWith(' name=') && /rot="\d+"/.test(tokens[n + 1] ?? '') ? [tok.slice(7, -1)] : [],
      )
    }
    // Box 4, Box 5, the group, then into it: Box 7
    for (let i = 0; i < 4; i++) await page.keyboard.press('Tab')
    await page.keyboard.press('Alt+ArrowRight')
    await expect.poll(turned).toEqual(['Box 7'])
    // its last member, then out to the next object, which is the first again
    await page.keyboard.press('Tab')
    await page.keyboard.press('Tab')
    await page.keyboard.press('Alt+ArrowRight')
    await expect.poll(turned).toEqual(['Box 4', 'Box 7'])
    // back: the last member, the first member, the group
    for (let i = 0; i < 3; i++) await page.keyboard.press('Shift+Tab')
    await page.keyboard.press('Alt+ArrowRight')
    await expect.poll(turned).toEqual(['Box 4', 'Pair', 'Box 7'])

    // Box 5: taller with Shift+Up, narrower with Shift+Left, each about the centre
    await page.keyboard.press('Shift+Tab')
    await page.keyboard.press('Shift+ArrowUp')
    await expect
      .poll(() => slideXml(page, pptx))
      .toContain('<a:off x="2743200" y="411480"/><a:ext cx="1371600" cy="1005840"/>')
    await page.keyboard.press('Shift+ArrowLeft')
    await expect
      .poll(() => slideXml(page, pptx))
      .toMatch(/<a:off x="2805545" y="411480"\/><a:ext cx="124690\d" cy="1005840"\/>/)
  } finally {
    await finish(app, dir)
  }
})

test("a table's own right-click menu follows PowerPoint, Save as Picture writes it out, and Tab past the last cell adds a row", async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(TABLE)
  try {
    // The frame of the table is the band along its edge. A cell is known to lie under
    // clickCell's point and the far left of the stage is off the table, so the frame is
    // found between them, whatever the window size and zoom.
    const stage = page.locator('.stage-wrap').first()
    const sb = (await stage.boundingBox())!
    const y = sb.y + sb.height / 2
    const menuAt = async (x: number): Promise<'cell' | 'table' | 'canvas'> => {
      // each try starts from nothing selected and no menu open
      await page.mouse.click(sb.x + 4, sb.y + 4)
      await expect(page.locator('.ctx-menu')).toHaveCount(0, pick)
      await page.mouse.click(x, y, { button: 'right' })
      await expect(page.locator('.ctx-menu')).toBeVisible(pick)
      const text = await page.locator('.ctx-menu').innerText()
      return text.includes('Merge Cells')
        ? 'cell'
        : text.includes('View Alt Text')
          ? 'table'
          : 'canvas'
    }
    let inside = sb.x + sb.width / 2 - sb.width * 0.06
    let outside = sb.x + 4
    expect(await menuAt(inside)).toBe('cell')
    expect(await menuAt(outside)).toBe('canvas')
    let edgeX = -1
    for (let i = 0; i < 16 && edgeX < 0; i++) {
      const mid = (inside + outside) / 2
      const kind = await menuAt(mid)
      if (kind === 'table') edgeX = mid
      else if (kind === 'cell') inside = mid
      else outside = mid
    }
    expect(edgeX).toBeGreaterThan(0)
    await page.mouse.click(sb.x + 4, sb.y + 4)
    await expect(page.locator('.ctx-menu')).toHaveCount(0, pick)
    await page.mouse.click(edgeX, y, { button: 'right' })
    const rows = page.locator('.ctx-menu > *')
    await expect(page.locator('.ctx-menu')).toBeVisible(pick)
    const names = await rows.evaluateAll((els) =>
      els.map((el) =>
        el.classList.contains('ctx-sep')
          ? '|'
          : (el.querySelector('span')?.textContent ?? '').trim(),
      ),
    )
    const formatRow = names.findIndex((n) => n.startsWith('Format'))
    expect(names.slice(0, formatRow)).toEqual([
      'Cut',
      'Copy',
      'Paste',
      '|',
      'Save as Picture…',
      '|',
      'Translate…',
      '|',
      'Bring to Front',
      'Send to Back',
      'Lock',
      '|',
      'View Alt Text…',
    ])
    expect(names.slice(formatRow + 1)).toEqual(['|', 'New Comment'])

    const png = join(dir, 'table.png')
    await app.evaluate(({ dialog }, filePath) => {
      dialog.showSaveDialog = (async () => ({
        canceled: false,
        filePath,
      })) as typeof dialog.showSaveDialog
    }, png)
    await page.locator('.ctx-menu .ctx-item', { hasText: /^Save as Picture…$/ }).click(pick)
    await expect
      .poll(async () =>
        (await readFile(png).catch(() => Buffer.alloc(0))).subarray(1, 4).toString(),
      )
      .toBe('PNG')

    // a cell picked: Tab walks to the last of the four cells, and the Tab after it adds a row
    await clickCell(page)
    await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur?.())
    const rowsNow = async () => count(await slideXml(page, pptx), /<a:tr /g)
    let presses = 0
    while (presses < 4 && (await rowsNow()) === 2) {
      await page.keyboard.press('Tab')
      presses++
      await page.waitForTimeout(250)
    }
    expect(await rowsNow()).toBe(3)
    // one more Tab stays in the new row: no second row is added
    await page.keyboard.press('Tab')
    await page.waitForTimeout(250)
    expect(await rowsNow()).toBe(3)
  } finally {
    await finish(app, dir)
  }
})

test('Cell Text Layout lists six alignments and five directions; Middle Centered and Vertical are written on the cells', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(TABLE)
  try {
    await clickCell(page)
    await page.keyboard.press('Escape')
    await showTab(page, 'Table Layout')
    await openControl(page, 'tblAlign', 'Cell Margins')
    await page.locator('.rb-drop .rb-menu button', { hasText: /^Custom Margins…$/ }).click(pick)
    const modal = page.locator('.modal.cell-text-layout-dlg')
    const anchor = modal.getByRole('button', { name: 'Vertical Alignment' })
    const direction = modal.getByRole('button', { name: 'Text Direction' })
    await anchor.click(pick)
    await expect(modal.getByRole('option')).toHaveText([
      'Top',
      'Middle',
      'Bottom',
      'Top Centered',
      'Middle Centered',
      'Bottom Centered',
    ])
    await anchor.click(pick)
    await direction.click(pick)
    await expect(modal.getByRole('option')).toHaveText([
      'Horizontal',
      'Rotate all text 270°',
      'Vertical',
      'Rotate all text 90°',
      'Stacked',
    ])
    await direction.click(pick)
    await choose(anchor, 'Middle Centered')
    await choose(direction, 'Vertical')
    await modal.locator('.modal-actions button.primary').click(pick)
    await expect
      .poll(async () => count(await slideXml(page, pptx), /<a:tcPr[^>]*\bvert="eaVert"/g))
      .toBe(4)
    const centred = await slideXml(page, pptx)
    expect(count(centred, /<a:tcPr[^>]*\banchor="ctr"/g)).toBe(4)
    expect(count(centred, /<a:tcPr[^>]*\banchorCtr="1"/g)).toBe(4)

    // it reopens on what the cells have, and Middle alone takes the centring away
    await openControl(page, 'tblAlign', 'Cell Margins')
    await page.locator('.rb-drop .rb-menu button', { hasText: /^Custom Margins…$/ }).click(pick)
    await expect(anchor).toHaveAttribute('data-value', 'middle-ctr')
    await expect(direction).toHaveAttribute('data-value', 'eaVert')
    await choose(anchor, 'Middle')
    await modal.locator('.modal-actions button.primary').click(pick)
    await expect.poll(() => slideXml(page, pptx)).not.toContain('anchorCtr')
    expect(count(await slideXml(page, pptx), /<a:tcPr[^>]*\banchor="ctr"/g)).toBe(4)
  } finally {
    await finish(app, dir)
  }
})

test('Table Layout > Cell Margins sets the margins of the picked cell alone and Normal takes them away', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(TABLE)
  try {
    // a click on the table picks the cell under it
    await clickCell(page)
    await showTab(page, 'Table Layout')

    await openControl(page, 'tblAlign', 'Cell Margins')
    const row = (name: string) =>
      page.locator('.rb-drop .rb-menu [role="menuitemradio"]', { hasText: new RegExp(`^${name}$`) })
    await expect(row('Normal')).toHaveAttribute('aria-checked', 'true')
    await row('Wide').click(pick)
    await expect
      .poll(async () =>
        count(
          await slideXml(page, pptx),
          /<a:tcPr marL="137160" marR="137160" marT="137160" marB="137160"/g,
        ),
      )
      .toBe(1)
    expect(count(await slideXml(page, pptx), /<a:tcPr\/>/g)).toBe(3)

    await openControl(page, 'tblAlign', 'Cell Margins')
    await expect(row('Wide')).toHaveAttribute('aria-checked', 'true')
    await row('Normal').click(pick)
    await expect.poll(() => slideXml(page, pptx)).not.toMatch(/mar[LRTB]=/)
  } finally {
    await finish(app, dir)
  }
})
