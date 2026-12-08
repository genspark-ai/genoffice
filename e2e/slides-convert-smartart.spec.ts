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
import { holdEvaluations } from './helpers'

declare global {
  interface Window {
    slidesApi: SlidesApi
  }
}

/**
 * Home > Paragraph > Convert to SmartArt: the selected text box becomes a group
 * of shapes of the picked layout in its place, read back from the saved file.
 * Basic Process is a real diagram instead: a graphic frame with its own parts.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

const para = (word: string, lvl = 0) =>
  `<a:p>${lvl ? `<a:pPr lvl="${lvl}"/>` : ''}<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${word}</a:t></a:r></a:p>`

const FRAME = '<a:off x="914400" y="1371600"/><a:ext cx="7315200" cy="2743200"/>'
// the text box leaves the bottom of the slide free: a click there misses it and the open ribbon panel
const LIST =
  '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Steps"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
  `<p:spPr><a:xfrm>${FRAME}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
  `<p:txBody><a:bodyPr/><a:lstStyle/>${para('Plan')}${para('Scope', 1)}${para('Build')}${para('Ship')}</p:txBody></p:sp>`

const PLAIN_LIST =
  '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Steps"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
  `<p:spPr><a:xfrm>${FRAME}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
  `<p:txBody><a:bodyPr/><a:lstStyle/>${para('Plan')}${para('Build')}${para('Ship')}</p:txBody></p:sp>`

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
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

async function openDeck(objects: string): Promise<{
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-convert-smartart-'))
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
/** The saved package: its part names and a reader of their text */
const saved = async (page: Page, pptx: string) => {
  await page.evaluate(() => window.slidesApi.save())
  const zip = await JSZip.loadAsync(await readFile(pptx))
  return {
    diagrams: Object.keys(zip.files)
      .filter((n) => n.startsWith('ppt/diagrams/') && !n.endsWith('/'))
      .sort(),
    // a part the package does not have reads as empty
    read: (part: string) => zip.file(part)?.async('string') ?? Promise.resolve(''),
  }
}
const texts = (xml: string) => [...xml.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((m) => m[1])

async function showTab(page: Page, name: string): Promise<void> {
  const tab = page.locator('.ribbon-tab', { hasText: new RegExp(`^${name}$`) })
  await expect(tab).toBeVisible({ timeout: 15_000 })
  if (!(await tab.evaluate((el) => el.classList.contains('active')))) await tab.click()
}

const pick = { timeout: 15_000 }

/** The Text Pane's outline as text: one item a line, a tab for each level */
const outline = (page: Page) =>
  page
    .locator('.smartart-pane-line')
    .evaluateAll((rows) =>
      rows
        .map(
          (row) =>
            '\t'.repeat(Number((row as HTMLElement).dataset.level)) +
            row.querySelector('input')!.value,
        )
        .join('\n'),
    )

/** The Text Pane on the diagram under the stage's middle: a double-click there edits one item in place */
async function openTextPane(page: Page, stage: Locator): Promise<void> {
  await stage.click({ button: 'right' })
  await page.locator('.ctx-menu .ctx-item', { hasText: /^Edit Text$/ }).click(pick)
}

/**
 * Make the open Text Pane hold these lines (a tab for each level), with its own keys: the
 * items past the first are removed, then each line is added with Enter, moved to its level
 * with Tab or Shift+Tab and typed. The pane is closed and no item is left picked.
 */
async function typeOutline(page: Page, text: string): Promise<void> {
  const rows = page.locator('.smartart-pane-line')
  const input = (i: number) => rows.nth(i).locator('input')
  for (let n = await rows.count(); n > 1; n--) {
    await input(n - 1).fill('')
    await input(n - 1).press('Backspace')
    await expect(rows).toHaveCount(n - 1, pick)
  }
  const lines = text.split('\n').map((line) => ({
    level: /^\t*/.exec(line)![0].length,
    text: line.trim(),
  }))
  for (const [i, line] of lines.entries()) {
    if (i > 0) {
      await input(i - 1).press('Enter')
      await expect(rows).toHaveCount(i + 1, pick)
      const level = async () => Number(await rows.nth(i).getAttribute('data-level'))
      while ((await level()) !== line.level) {
        const now = await level()
        await input(i).press(now < line.level ? 'Tab' : 'Shift+Tab')
        await expect.poll(level, pick).toBe(now < line.level ? now + 1 : now - 1)
      }
    }
    await input(i).fill(line.text)
  }
  await expect.poll(() => outline(page), pick).toBe(text)
  await page.locator('.smartart-pane-close').click()
  await expect(page.locator('.smartart-pane')).toHaveCount(0)
  await page.keyboard.press('Escape')
}
const finish = async (app: ElectronApplication, dir: string) => {
  // an unsaved deck asks before closing, and nobody answers
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

// PowerPoint's gallery, whole and in its order; Basic Pyramid is not in it
const LAYOUTS = [
  'Vertical Bullet List',
  'Vertical Block List',
  'Vertical Picture Accent List',
  'Target List',
  'Horizontal Bullet List',
  'Organization Chart',
  'Hierarchy List',
  'Continuous Picture List',
  'Radial List',
  'Basic Cycle',
  'Vertical Chevron List',
  'Chevron List',
  'Continuous Block Process',
  'Basic Timeline',
  'Basic Process',
  'Bending Picture Accent List',
  'Pyramid List',
  'Basic Matrix',
  'Basic Venn',
  'Basic Target',
]

async function openGallery(page: Page): Promise<void> {
  await showTab(page, 'Home')
  const convert = page.locator('.ribbon-body button[aria-label="Convert to SmartArt"]')
  if (!(await convert.isVisible())) {
    await page.locator('.ribbon-body button.rb-big', { hasText: /^Paragraph$/ }).click(pick)
  }
  await expect(convert).toBeVisible(pick)
}

test('Convert to SmartArt replaces the selected text box with the picked layout in its place, and one Undo brings the text box back', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    const stage = page.locator('.stage-wrap').first()
    const area = (await stage.boundingBox())!
    const beside = { position: { x: area.width / 2, y: area.height * 0.93 } }
    await stage.click(beside)
    await openGallery(page)
    const convert = page.locator('.ribbon-body button[aria-label="Convert to SmartArt"]')
    await expect(convert).toBeDisabled()

    // the open panel covers the slide: its button closes it again
    await page.locator('.ribbon-body button.rb-big', { hasText: /^Paragraph$/ }).click(pick)
    await expect(convert).toBeHidden()
    await stage.click(beside)
    await page.keyboard.press('ControlOrMeta+a')
    await openGallery(page)
    await expect(convert).toBeEnabled()
    await convert.click(pick)
    const items = page.locator('.rb-menu-wide button[data-layout]')
    await expect(items.first()).toBeVisible()
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-convert-smartart-gallery.png' })
    await expect(items).toHaveText(LAYOUTS)
    await items.filter({ hasText: /^Organization Chart$/ }).click(pick)

    await expect.poll(async () => count(await slideXml(page, pptx), /<p:graphicFrame>/g)).toBe(1)
    const xml = await slideXml(page, pptx)
    expect(xml).not.toContain('name="Steps"')
    expect(xml).not.toContain('<p:grpSp>')
    expect(xml).toContain(`<p:xfrm>${FRAME}</p:xfrm><a:graphic>`)

    await page.evaluate(() => window.slidesApi.undo())
    const back = await slideXml(page, pptx)
    expect(back).not.toContain('<p:graphicFrame>')
    expect(back).toContain('name="Steps"')
    expect(count(back, /<a:p>/g)).toBe(4)
  } finally {
    await finish(app, dir)
  }
})

const PARTS = ['colors', 'data', 'drawing', 'layout', 'quickStyle']
const partNames = (n: number) => PARTS.map((kind) => `ppt/diagrams/${kind}${n}.xml`)

async function convertTo(page: Page, layout: string): Promise<void> {
  const stage = page.locator('.stage-wrap').first()
  const area = (await stage.boundingBox())!
  await stage.click({ position: { x: area.width / 2, y: area.height * 0.93 } })
  await page.keyboard.press('ControlOrMeta+a')
  await openGallery(page)
  await page.locator('.ribbon-body button[aria-label="Convert to SmartArt"]').click(pick)
  await page
    .locator('.rb-menu-wide button[data-layout]', { hasText: new RegExp(`^${layout}$`) })
    .click(pick)
}
const convertToBasicProcess = (page: Page) => convertTo(page, 'Basic Process')

// the layouts written as real diagrams beside Basic Process, with what each one's cached drawing holds
const REAL_LAYOUTS = [
  {
    name: 'Vertical Bullet List',
    id: 'verticalBulletList',
    // three items, and the nested paragraph in a block of its own under its item
    shapes: { roundRect: 3, rect: 1 },
  },
  { name: 'Basic Cycle', id: 'basicCycle', shapes: { ellipse: 3, rightArrow: 3 } },
  // the fourth quarter is drawn empty
  { name: 'Basic Matrix', id: 'basicMatrix', shapes: { diamond: 1, roundRect: 4 } },
  { name: 'Basic Venn', id: 'basicVenn', shapes: { ellipse: 3 } },
  // the nested paragraph is listed in a box beside its item's block
  { name: 'Vertical Block List', id: 'verticalBlockList', shapes: { roundRect: 3, rect: 1 } },
  // a heading and a box under it for each item
  { name: 'Horizontal Bullet List', id: 'horizontalBulletList', shapes: { rect: 6 } },
  // a chevron that points down and a box beside it for each item
  { name: 'Vertical Chevron List', id: 'verticalChevronList', shapes: { chevron: 3, rect: 3 } },
  { name: 'Chevron List', id: 'chevronList', shapes: { chevron: 3 } },
  {
    name: 'Continuous Block Process',
    id: 'continuousBlockProcess',
    shapes: { rightArrow: 1, roundRect: 3 },
  },
  { name: 'Pyramid List', id: 'pyramidList', shapes: { triangle: 1, roundRect: 3 } },
  // a box for each paragraph, the nested one under its item
  { name: 'Organization Chart', id: 'organizationChart', shapes: { rect: 4, line: 0 }, bent: 1 },
  // a column for each item; the nested paragraph in a box of its own, on a line that bends to it
  { name: 'Hierarchy List', id: 'hierarchyList', shapes: { roundRect: 4, line: 0 }, bent: 1 },
  // a dot on the arrow and a name beside it for each item
  {
    name: 'Basic Timeline',
    id: 'basicTimeline',
    shapes: { notchedRightArrow: 1, ellipse: 3, rect: 3 },
  },
  // a half circle, a panel and the text over it for each item
  { name: 'Target List', id: 'targetList', shapes: { pie: 3, rect: 6 } },
  // a ring for each item, and its name at the end of a line in two parts, the second turned over
  { name: 'Basic Target', id: 'basicTarget', shapes: { ellipse: 3, rect: 3, line: 6 } },
  // a circle for the picture all share, and a circle on a spoke for each item
  { name: 'Radial List', id: 'radialList', shapes: { ellipse: 4, line: 3 } },
  // a bar and a round place for a picture for each item
  {
    name: 'Vertical Picture Accent List',
    id: 'verticalPictureAccentList',
    shapes: { homePlate: 3, ellipse: 3 },
  },
  {
    name: 'Continuous Picture List',
    id: 'continuousPictureList',
    shapes: { roundRect: 3, ellipse: 3, leftRightArrow: 1 },
  },
  // the nested paragraph is in the box over its item's bar
  {
    name: 'Bending Picture Accent List',
    id: 'bendingPictureAccentList',
    shapes: { round2SameRect: 3, rect: 3, ellipse: 3 },
    drawn: ['Scope', 'Plan', 'Build', 'Ship'],
  },
] as const

test('Convert to SmartArt > Organization Chart puts each indent level of the text on its own row and joins it to the one above', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    await convertTo(page, 'Organization Chart')
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const drawing = await (await saved(page, pptx)).read('ppt/diagrams/drawing1.xml')
    const top = (word: string) => {
      const sp = drawing.split('<dsp:sp ').find((part) => part.includes(`<a:t>${word}</a:t>`))!
      return Number(/<a:off x="-?\d+" y="(\d+)"\/>/.exec(sp)![1])
    }
    expect(top('Plan')).toBe(top('Build'))
    expect(top('Build')).toBe(top('Ship'))
    expect(top('Scope')).toBeGreaterThan(top('Plan'))
    // the one item under another hangs from it by a line; the items of the top row from nothing
    expect(count(drawing, /<a:custGeom>/g)).toBe(1)
    expect(drawing).not.toContain('<a:tailEnd')
  } finally {
    await finish(app, dir)
  }
})

for (const layout of REAL_LAYOUTS) {
  test(`Convert to SmartArt > ${layout.name} writes a real diagram under this app's own layout, and one Undo brings the text box back`, async () => {
    test.setTimeout(180_000)
    const { app, page, dir, pptx } = await openDeck(LIST)
    try {
      await convertTo(page, layout.name)
      await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
      const pkg = await saved(page, pptx)
      const xml = await pkg.read('ppt/slides/slide1.xml')
      expect(xml).not.toContain('name="Steps"')
      expect(xml).not.toContain('<p:grpSp>')
      expect(xml).toContain(`<p:xfrm>${FRAME}</p:xfrm><a:graphic>`)
      const data = await pkg.read('ppt/diagrams/data1.xml')
      expect(texts(data)).toEqual(['Plan', 'Scope', 'Build', 'Ship'])
      expect(data).toContain(`loTypeId="urn:genoffice/officeart/layout/${layout.id}"`)
      const definition = await pkg.read('ppt/diagrams/layout1.xml')
      expect(definition).toContain(`uniqueId="urn:genoffice/officeart/layout/${layout.id}"`)
      expect(definition).not.toContain('microsoft.com/office/officeart')
      const drawing = await pkg.read('ppt/diagrams/drawing1.xml')
      for (const [prst, n] of Object.entries(layout.shapes)) {
        expect(count(drawing, new RegExp(`prst="${prst}"`, 'g')), prst).toBe(n)
      }
      // a line of its own shape to each item under another
      if ('bent' in layout) expect(count(drawing, /<a:custGeom>/g)).toBe(layout.bent)
      expect(texts(drawing)).toEqual(
        'drawn' in layout ? layout.drawn : ['Plan', 'Scope', 'Build', 'Ship'],
      )
      await page.screenshot({
        path: `e2e/artifacts/screenshots/slides-convert-smartart-${layout.id}.png`,
      })

      await page.evaluate(() => window.slidesApi.undo())
      const back = await saved(page, pptx)
      expect(await back.read('ppt/slides/slide1.xml')).toContain('name="Steps"')
      expect(back.diagrams).toEqual([])
    } finally {
      await finish(app, dir)
    }
  })
}

test('a Vertical Bullet List is edited as a list with levels and takes a fill pick on its items alone', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(PLAIN_LIST)
  try {
    const stage = page.locator('.stage-wrap').first()
    await convertTo(page, 'Vertical Bullet List')
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const drawn = async () => (await saved(page, pptx)).read('ppt/diagrams/drawing1.xml')
    expect(count(await drawn(), /prst="rect"/g)).toBe(0)

    // three items fill the frame, so the middle of the slide is on one of them
    await openTextPane(page, stage)
    await expect.poll(() => outline(page), pick).toBe('Plan\nBuild\nShip')
    await typeOutline(page, 'Plan\n\tScope\n\t\tMust have\n\tBudget\nBuild\nShip')
    await expect
      .poll(async () => texts(await (await saved(page, pptx)).read('ppt/diagrams/data1.xml')))
      .toEqual(['Plan', 'Scope', 'Must have', 'Budget', 'Build', 'Ship'])
    // what is under Plan is one block below it, its levels as bullet levels
    let drawing = await drawn()
    expect(count(drawing, /prst="roundRect"/g)).toBe(3)
    expect(count(drawing, /prst="rect"/g)).toBe(1)
    const block = drawing.split('<dsp:sp ').find((sp) => sp.includes('prst="rect"'))!
    expect(texts(block)).toEqual(['Scope', 'Must have', 'Budget'])
    expect(count(block, / lvl="1" /g)).toBe(2)
    expect(count(block, / lvl="2" /g)).toBe(1)

    await openDrawingControl(page, 'Shape Fill')
    await page.locator('.gcp-standard-row .gcp-swatch').nth(3).click(pick)
    await expect
      .poll(async () =>
        count(
          await drawn(),
          /<a:solidFill><a:srgbClr val="[0-9A-F]{6}"\/><\/a:solidFill><a:ln w=/g,
        ),
      )
      .toBe(3)
    drawing = await drawn()
    expect(drawing.split('<dsp:sp ').find((sp) => sp.includes('prst="rect"'))).toContain(
      '<a:noFill/>',
    )
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-smartart-list-edited.png' })
  } finally {
    await finish(app, dir)
  }
})

test('a Target List is edited as a list with levels and takes a fill pick on its half circles alone', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(PLAIN_LIST)
  try {
    const stage = page.locator('.stage-wrap').first()
    await convertTo(page, 'Target List')
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const drawn = async () => (await saved(page, pptx)).read('ppt/diagrams/drawing1.xml')
    expect(count(await drawn(), /prst="pie"/g)).toBe(3)

    // the largest half circle and its panel meet in the middle of the frame
    await openTextPane(page, stage)
    await expect.poll(() => outline(page), pick).toBe('Plan\nBuild\nShip')
    await typeOutline(page, 'Plan\n\tScope\nBuild\nShip\nReview')
    await expect
      .poll(async () => texts(await (await saved(page, pptx)).read('ppt/diagrams/data1.xml')))
      .toEqual(['Plan', 'Scope', 'Build', 'Ship', 'Review'])
    let drawing = await drawn()
    expect(count(drawing, /prst="pie"/g)).toBe(4)
    expect(count(drawing, /prst="rect"/g)).toBe(8)
    // what is under Plan is a bullet in Plan's own text
    const first = drawing.split('<dsp:sp ').find((sp) => sp.includes('<a:t>Plan</a:t>'))!
    expect(texts(first)).toEqual(['Plan', 'Scope'])

    await openDrawingControl(page, 'Shape Fill')
    await page.locator('.gcp-standard-row .gcp-swatch').nth(3).click(pick)
    await expect
      .poll(async () =>
        count(
          await drawn(),
          /<a:solidFill><a:srgbClr val="[0-9A-F]{6}"\/><\/a:solidFill><a:ln w=/g,
        ),
      )
      .toBe(4)
    drawing = await drawn()
    const filled = drawing
      .split('<dsp:sp ')
      .filter((sp) =>
        /<a:solidFill><a:srgbClr val="[0-9A-F]{6}"\/><\/a:solidFill><a:ln w=/.test(sp),
      )
    expect(filled.every((sp) => sp.includes('prst="pie"'))).toBe(true)
    await page.screenshot({
      path: 'e2e/artifacts/screenshots/slides-smartart-target-list-edited.png',
    })
  } finally {
    await finish(app, dir)
  }
})

test("Convert to SmartArt > Basic Process writes a real diagram with its parts in the text box's frame, and one Undo brings the text box back", async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    await convertToBasicProcess(page)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const pkg = await saved(page, pptx)
    const xml = await pkg.read('ppt/slides/slide1.xml')
    expect(xml).not.toContain('name="Steps"')
    expect(xml).not.toContain('<p:grpSp>')
    expect(xml).toMatch(
      new RegExp(
        `<p:graphicFrame>.*<p:xfrm>${FRAME}</p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds [^>]*r:dm="rId\\d+" r:lo="rId\\d+" r:qs="rId\\d+" r:cs="rId\\d+"/>`,
      ),
    )
    // the items are in the data part, the nested paragraph under its item; the layout is our own
    const data = await pkg.read('ppt/diagrams/data1.xml')
    expect(texts(data)).toEqual(['Plan', 'Scope', 'Build', 'Ship'])
    expect(data).not.toContain('type="pres"')
    expect(await pkg.read('ppt/diagrams/layout1.xml')).toContain(
      'uniqueId="urn:genoffice/officeart/layout/basicProcess"',
    )
    // the cached drawing: three steps with two arrows between, the nested item a bullet in its step
    const drawing = await pkg.read('ppt/diagrams/drawing1.xml')
    expect(count(drawing, /prst="roundRect"/g)).toBe(3)
    expect(count(drawing, /prst="rightArrow"/g)).toBe(2)
    expect(texts(drawing)).toEqual(['Plan', 'Scope', 'Build', 'Ship'])
    const types = await pkg.read('[Content_Types].xml')
    for (const part of partNames(1)) expect(types).toContain(`PartName="/${part}"`)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-convert-smartart-process.png' })

    await page.evaluate(() => window.slidesApi.undo())
    const back = await saved(page, pptx)
    const undone = await back.read('ppt/slides/slide1.xml')
    expect(undone).toContain('name="Steps"')
    expect(undone).not.toContain('graphicFrame')
    expect(count(undone, /<a:p>/g)).toBe(4)
    expect(back.diagrams).toEqual([])
    expect(await back.read('ppt/slides/_rels/slide1.xml.rels')).not.toContain('diagram')
    expect(await back.read('[Content_Types].xml')).not.toContain('diagram')
  } finally {
    await finish(app, dir)
  }
})

test('a real diagram is one object: its text is edited as a list, it moves and resizes with its drawing, duplicates with parts of its own and takes them along when deleted', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    const stage = page.locator('.stage-wrap').first()
    const toCanvas = () =>
      page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur?.())
    await convertToBasicProcess(page)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))

    // right-click: Edit Text is there, and the diagram cannot be ungrouped
    await stage.click({ button: 'right' })
    await expect(page.locator('.ctx-menu')).toBeVisible(pick)
    await expect(page.locator('.ctx-menu .ctx-item', { hasText: /^Edit Text$/ })).toBeEnabled()
    await page.keyboard.press('Escape')

    // double-click: the items as text, one a line, the nested one under a tab
    await openTextPane(page, stage)
    await expect.poll(() => outline(page), pick).toBe('Plan\n\tScope\nBuild\nShip')
    await typeOutline(page, 'Plan\nBuild\nShip\nReview & learn')
    await expect
      .poll(async () => texts(await (await saved(page, pptx)).read('ppt/diagrams/data1.xml')))
      .toEqual(['Plan', 'Build', 'Ship', 'Review &amp; learn'])
    let pkg = await saved(page, pptx)
    let drawing = await pkg.read('ppt/diagrams/drawing1.xml')
    expect(texts(drawing)).toEqual(['Plan', 'Build', 'Ship', 'Review &amp; learn'])
    expect(count(drawing, /prst="roundRect"/g)).toBe(4)
    expect(pkg.diagrams).toEqual(partNames(1))
    // It is still selected, and reopens on what it now has. The diagram is the same object as
    // before the edit, so a click sooner than the canvas's double-click window after the last
    // one would itself count as a double click: wait that window out, as a hand does.
    await page.waitForTimeout(500)
    await openTextPane(page, stage)
    await expect.poll(() => outline(page), pick).toBe('Plan\nBuild\nShip\nReview & learn')
    await page.locator('.smartart-pane-close').click()
    await expect(page.locator('.smartart-pane')).toHaveCount(0)
    await page.keyboard.press('Escape')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-smartart-process-edited.png' })

    // each edit in the pane is a step of its own: one Undo takes back the last text typed
    await page.evaluate(() => window.slidesApi.undo())
    expect(texts(await (await saved(page, pptx)).read('ppt/diagrams/data1.xml'))).toEqual([
      'Plan',
      'Build',
      'Ship',
    ])
    await page.evaluate(() => window.slidesApi.redo())

    // wider by a tenth about its centre: the frame, and on save the cached drawing with it
    const stepWidth = (xml: string) => Number(/<a:ext cx="(\d+)"/.exec(xml)![1])
    const before = stepWidth(drawing)
    await toCanvas()
    await page.keyboard.press('Shift+ArrowRight')
    await expect
      .poll(async () => (await saved(page, pptx)).read('ppt/slides/slide1.xml'))
      .toContain('<a:ext cx="8046720" cy="2743200"/>')
    pkg = await saved(page, pptx)
    drawing = await pkg.read('ppt/diagrams/drawing1.xml')
    expect(stepWidth(drawing)).toBe(Math.round(8046720 / (4 + 3 * 0.4)))
    expect(stepWidth(drawing)).toBeGreaterThan(before)
    // Undo takes the frame and its drawing back together, Redo brings both again
    await page.evaluate(() => window.slidesApi.undo())
    pkg = await saved(page, pptx)
    expect(await pkg.read('ppt/slides/slide1.xml')).toContain('<a:ext cx="7315200" cy="2743200"/>')
    expect(stepWidth(await pkg.read('ppt/diagrams/drawing1.xml'))).toBe(before)
    await page.evaluate(() => window.slidesApi.redo())
    pkg = await saved(page, pptx)
    expect(await pkg.read('ppt/diagrams/drawing1.xml')).toBe(drawing)

    // a duplicate has parts of its own
    await page.keyboard.press('ControlOrMeta+d')
    await expect
      .poll(async () => (await saved(page, pptx)).diagrams)
      .toEqual([...partNames(1), ...partNames(2)].sort())
    pkg = await saved(page, pptx)
    expect(count(await pkg.read('ppt/slides/slide1.xml'), /<p:graphicFrame>/g)).toBe(2)
    expect(texts(await pkg.read('ppt/diagrams/data2.xml'))).toEqual([
      'Plan',
      'Build',
      'Ship',
      'Review &amp; learn',
    ])
    // the duplicate is the selection: deleting it takes its parts and leaves the original's
    await page.keyboard.press('Delete')
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    pkg = await saved(page, pptx)
    expect(count(await pkg.read('ppt/slides/slide1.xml'), /<p:graphicFrame>/g)).toBe(1)
    expect(await pkg.read('ppt/slides/_rels/slide1.xml.rels')).not.toContain('2.xml')

    // a duplicated slide has its own as well
    await page.evaluate(() =>
      window.slidesApi.duplicateSlides({ slideIndexes: [0], fitWidthPx: 1280 }),
    )
    pkg = await saved(page, pptx)
    expect(pkg.diagrams).toEqual([...partNames(1), ...partNames(2)].sort())
    const rels2 = await pkg.read('ppt/slides/_rels/slide2.xml.rels')
    for (const kind of PARTS) expect(rels2).toContain(`../diagrams/${kind}2.xml`)
  } finally {
    await finish(app, dir)
  }
})

/** A Drawing control on Home, whatever the window width: a narrow window folds Drawing into one button */
async function openDrawingControl(page: Page, label: string): Promise<void> {
  await showTab(page, 'Home')
  const control = page.locator(`.ribbon-body button[aria-label="${label}"]`).first()
  const folded = page
    .locator('.ribbon-body [data-rbgroup="drawing"] button.rb-big')
    .filter({ hasText: 'Drawing' })
  await expect(control.or(folded).first()).toBeVisible(pick)
  if (!(await control.isVisible())) await folded.click(pick)
  await control.click(pick)
}

test('format picks on a selected diagram reach all its steps, are stored in its own parts, and stay through an edit of its items', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    const stage = page.locator('.stage-wrap').first()
    const toCanvas = () =>
      page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur?.())
    await convertToBasicProcess(page)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const stepFills = async () =>
      /<dgm:styleLbl name="node1"><dgm:fillClrLst meth="repeat">(.*?)<\/dgm:fillClrLst>/.exec(
        await (await saved(page, pptx)).read('ppt/diagrams/colors1.xml'),
      )?.[1]
    expect(await stepFills()).toBe('<a:schemeClr val="accent1"/>')

    // An outline weight is not something the steps take: the pick is refused whole. Nothing is
    // written (the outline colour stays the theme's), nothing changes on the slide, and there
    // is no step to undo.
    const before = await saved(page, pptx)
    const partsBefore = await Promise.all(partNames(1).map((part) => before.read(part)))
    await openDrawingControl(page, 'Shape Outline')
    await page.locator('.rb-drop.rb-menu button', { hasText: /^3 pt$/ }).click(pick)
    await page.waitForTimeout(400)
    const after = await saved(page, pptx)
    expect(await Promise.all(partNames(1).map((part) => after.read(part)))).toEqual(partsBefore)
    expect(await after.read('ppt/diagrams/colors1.xml')).toContain(
      '<dgm:linClrLst meth="repeat"><a:schemeClr val="lt1"/></dgm:linClrLst>',
    )
    await page.evaluate(() => window.slidesApi.undo())
    // the step before it was the conversion: that is what an Undo takes back
    expect((await saved(page, pptx)).diagrams).toEqual([])
    await page.evaluate(() => window.slidesApi.redo())
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))

    // Shape Fill: the colour of every step, in the colours part and in the cached drawing
    await openDrawingControl(page, 'Shape Fill')
    await page.locator('.gcp-standard-row .gcp-swatch').nth(3).click(pick)
    await expect.poll(stepFills).toMatch(/^<a:srgbClr val="[0-9A-F]{6}"\/>$/)
    const fill = (await stepFills())!
    let pkg = await saved(page, pptx)
    const drawing = await pkg.read('ppt/diagrams/drawing1.xml')
    expect(count(drawing, new RegExp(`<a:solidFill>${fill}</a:solidFill><a:ln w=`, 'g'))).toBe(3)
    // still one object, still selected: Bold reaches the text of every node
    await toCanvas()
    await page.keyboard.press('ControlOrMeta+b')
    await expect
      .poll(async () =>
        count(await (await saved(page, pptx)).read('ppt/diagrams/data1.xml'), /<a:rPr b="1"\/>/g),
      )
      .toBe(4)
    pkg = await saved(page, pptx)
    expect(count(await pkg.read('ppt/diagrams/drawing1.xml'), /<a:rPr b="1" sz="\d+"\/>/g)).toBe(4)
    await page.screenshot({
      path: 'e2e/artifacts/screenshots/slides-smartart-process-formatted.png',
    })

    // new items: the ones that stay keep their look, the added one takes it
    await openTextPane(page, stage)
    await expect.poll(() => outline(page), pick).toBe('Plan\n\tScope\nBuild\nShip')
    const rows = page.locator('.smartart-pane-line')
    await rows.nth(3).locator('input').press('Enter')
    await expect(rows).toHaveCount(5, pick)
    await rows.nth(4).locator('input').fill('Learn')
    await page.locator('.smartart-pane-close').click()
    await page.keyboard.press('Escape')
    await expect
      .poll(async () => texts(await (await saved(page, pptx)).read('ppt/diagrams/data1.xml')))
      .toEqual(['Plan', 'Scope', 'Build', 'Ship', 'Learn'])
    pkg = await saved(page, pptx)
    expect(count(await pkg.read('ppt/diagrams/data1.xml'), /<a:rPr b="1"\/>/g)).toBe(5)
    expect(await stepFills()).toBe(fill)

    // Undo, one step each: the text typed, the item added, the bold, the fill
    await page.evaluate(() => window.slidesApi.undo())
    await page.evaluate(() => window.slidesApi.undo())
    await page.evaluate(() => window.slidesApi.undo())
    pkg = await saved(page, pptx)
    expect(await pkg.read('ppt/diagrams/data1.xml')).not.toContain('b="1"')
    expect(await stepFills()).toBe(fill)
    await page.evaluate(() => window.slidesApi.undo())
    expect(await stepFills()).toBe('<a:schemeClr val="accent1"/>')
    expect(await (await saved(page, pptx)).read('ppt/diagrams/drawing1.xml')).not.toContain(fill)
  } finally {
    await finish(app, dir)
  }
})

test('a show started from an item being edited where it stands plays the typed text and ends back in that item, the caret where it was', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    await convertToBasicProcess(page)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const items = async () => texts(await (await saved(page, pptx)).read('ppt/diagrams/data1.xml'))
    const editor = page.locator('.smartart-inline-edit')
    const show = page.locator('.slideshow')
    const picked = () =>
      editor.evaluate((el: HTMLTextAreaElement) => [el.selectionStart, el.selectionEnd])

    await page.waitForTimeout(500)
    await page.locator('.stage-wrap').first().dblclick()
    await expect(editor).toBeFocused(pick)
    const item = (await editor.getAttribute('data-smartart-inline'))!
    await page.keyboard.type('Make')
    await page.keyboard.press('ArrowLeft')
    await page.keyboard.press('F5')
    await expect(show).toBeVisible(pick)
    await expect(editor).toHaveCount(0)
    await page.keyboard.press('Escape')
    await expect(show).toHaveCount(0)
    await expect(editor).toBeFocused(pick)
    await expect(editor).toHaveAttribute('data-smartart-inline', item)
    await expect(editor).toHaveValue('Make')
    await expect.poll(picked, pick).toEqual([3, 3])
    // the show played what was typed: it is in the diagram's data
    expect(await items()).toContain('Make')
    await page.keyboard.type('X')
    await expect(editor).toHaveValue('MakXe')
    await editor.evaluate((el: HTMLElement) => el.blur())
    await expect(editor).toHaveCount(0)
    await expect.poll(items, pick).toContain('MakXe')
  } finally {
    await finish(app, dir)
  }
})

test('a double-click on an item of a diagram edits its text where it stands; Enter is a paragraph of the item, Tab a tab, Esc gives the text up', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    await convertToBasicProcess(page)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const items = async () => texts(await (await saved(page, pptx)).read('ppt/diagrams/data1.xml'))
    const before = await items()
    const stage = page.locator('.stage-wrap').first()
    const editor = page.locator('.smartart-inline-edit')

    // the middle of the frame is on the second of the three steps
    await page.waitForTimeout(500)
    await stage.dblclick()
    await expect(editor).toBeFocused(pick)
    const was = await editor.inputValue()
    expect(before).toContain(was)
    await expect(page.locator('.smartart-pane')).toHaveCount(0)
    await page.keyboard.type('Make')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-smartart-inline-edit.png' })
    // as in PowerPoint: Enter and Tab are typed into the item, which stays one item
    await page.keyboard.press('Enter')
    await page.keyboard.press('Tab')
    await page.keyboard.type('it')
    await expect(editor).toHaveValue('Make\n\tit')
    await editor.evaluate((el: HTMLElement) => el.blur())
    await expect(editor).toHaveCount(0)
    const typed = before.flatMap((t) => (t === was ? ['Make', '\tit'] : [t]))
    await expect.poll(items, pick).toEqual(typed)
    const data = await (await saved(page, pptx)).read('ppt/diagrams/data1.xml')
    expect(data).toContain('<a:t>Make</a:t></a:r></a:p><a:p><a:r>')
    expect(count(data, /type="sibTrans"/g)).toBe(before.length)

    // Esc leaves the text as it was
    await page.waitForTimeout(500)
    await stage.dblclick()
    await expect(editor).toHaveValue('Make\n\tit', pick)
    await page.keyboard.type('Dropped')
    await page.keyboard.press('Escape')
    await expect(editor).toHaveCount(0)
    expect(await items()).toEqual(typed)
  } finally {
    await finish(app, dir)
  }
})

test('a show started from an item edited where it stands keeps the typed text first: F5, and the chord of Play from Current Slide', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    await convertToBasicProcess(page)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const items = async () => texts(await (await saved(page, pptx)).read('ppt/diagrams/data1.xml'))
    const stage = page.locator('.stage-wrap').first()
    const editor = page.locator('.smartart-inline-edit')
    const show = page.locator('.slideshow')
    const typeInItem = async (text: string): Promise<void> => {
      // the middle of the frame is on the second of the three steps
      await page.waitForTimeout(500)
      await stage.dblclick()
      await expect(editor).toBeFocused(pick)
      await page.keyboard.type(text)
      await expect(editor).toHaveValue(text)
    }
    const shown = async (text: string): Promise<void> => {
      await expect(show).toHaveCount(1, pick)
      await expect(editor).toHaveCount(0)
      await page.keyboard.press('Escape')
      await expect(show).toHaveCount(0)
      await expect.poll(items, pick).toContain(text)
    }

    await typeInItem('Keyed')
    await page.keyboard.press('F5')
    await shown('Keyed')

    // as the menu bar sends its chord
    await typeInItem('Chord')
    await app.evaluate(({ BrowserWindow }) =>
      BrowserWindow.getAllWindows()[0]?.webContents.send(
        'slides:menu',
        'play-from-current',
        '',
        true,
      ),
    )
    await shown('Chord')
    expect(await items()).not.toContain('Keyed')
  } finally {
    await finish(app, dir)
  }
})

test('in an item edited where it stands, Tab before the text and Shift+Tab type a tab as in PowerPoint; the item keeps its level and the edit is one Undo', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    await convertToBasicProcess(page)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const arrows = async () =>
      count(await (await saved(page, pptx)).read('ppt/diagrams/drawing1.xml'), /prst="rightArrow"/g)
    const items = async () => texts(await (await saved(page, pptx)).read('ppt/diagrams/data1.xml'))
    const before = await items()
    expect(await arrows()).toBe(2)
    const stage = page.locator('.stage-wrap').first()
    const editor = page.locator('.smartart-inline-edit')

    // the middle of the frame is on the second of the three steps
    await page.waitForTimeout(500)
    await stage.dblclick()
    await expect(editor).toBeFocused(pick)
    await expect(editor).toHaveAttribute('data-smartart-inline', '1')
    const was = await editor.inputValue()
    await editor.evaluate((el: HTMLTextAreaElement) => el.setSelectionRange(0, 0))
    await page.keyboard.press('Tab')
    await expect(editor).toHaveValue(`\t${was}`)
    await page.keyboard.press('Shift+Tab')
    await expect(editor).toHaveValue(`\t\t${was}`)
    // still the second step, still being edited
    await expect(editor).toHaveAttribute('data-smartart-inline', '1')
    await expect(editor).toBeFocused()
    await expect(page.locator('.smartart-pane')).toHaveCount(0)
    await editor.evaluate((el: HTMLElement) => el.blur())
    await expect(editor).toHaveCount(0)
    const typed = before.map((t) => (t === was ? `\t\t${was}` : t))
    await expect.poll(items, pick).toEqual(typed)
    expect(await arrows()).toBe(2)

    await page.evaluate(() => window.slidesApi.undo())
    await expect.poll(items, pick).toEqual(before)
    expect(await arrows()).toBe(2)
  } finally {
    await finish(app, dir)
  }
})

test('Insert > SmartArt > Basic Process inserts a real diagram', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    await showTab(page, 'Insert')
    const smartArt = page.locator('.ribbon-body button.rb-big', { hasText: /^SmartArt$/ })
    await smartArt.first().click(pick)
    await page.locator('.rb-menu-wide button', { hasText: /^Basic Process$/ }).click(pick)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const pkg = await saved(page, pptx)
    expect(count(await pkg.read('ppt/slides/slide1.xml'), /<p:graphicFrame>/g)).toBe(1)
    expect(texts(await pkg.read('ppt/diagrams/data1.xml'))).toEqual(['Plan', 'Do', 'Check', 'Act'])
    expect(count(await pkg.read('ppt/diagrams/drawing1.xml'), /prst="rightArrow"/g)).toBe(3)
    // the text box it was inserted beside is untouched
    expect(await pkg.read('ppt/slides/slide1.xml')).toContain('name="Steps"')
  } finally {
    await finish(app, dir)
  }
})

test('Insert > SmartArt > Basic Pyramid inserts a real diagram of three levels', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    await showTab(page, 'Insert')
    const smartArt = page.locator('.ribbon-body button.rb-big', { hasText: /^SmartArt$/ })
    await smartArt.first().click(pick)
    await page.locator('.rb-menu-wide button', { hasText: /^Basic Pyramid$/ }).click(pick)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const pkg = await saved(page, pptx)
    expect(count(await pkg.read('ppt/slides/slide1.xml'), /<p:graphicFrame>/g)).toBe(1)
    expect(await pkg.read('ppt/diagrams/layout1.xml')).toContain(
      'uniqueId="urn:genoffice/officeart/layout/basicPyramid"',
    )
    const drawing = await pkg.read('ppt/diagrams/drawing1.xml')
    expect(count(drawing, /prst="trapezoid"/g)).toBe(3)
    expect(texts(drawing)).toEqual(texts(await pkg.read('ppt/diagrams/data1.xml')))
    expect(texts(drawing)).toHaveLength(3)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-insert-smartart-pyramid.png' })
  } finally {
    await finish(app, dir)
  }
})

test('Insert > SmartArt > Organization Chart inserts a real chart, its first box over the rest and joined to them', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    await showTab(page, 'Insert')
    const smartArt = page.locator('.ribbon-body button.rb-big', { hasText: /^SmartArt$/ })
    await smartArt.first().click(pick)
    await page.locator('.rb-menu-wide button', { hasText: /^Organization Chart$/ }).click(pick)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const pkg = await saved(page, pptx)
    expect(count(await pkg.read('ppt/slides/slide1.xml'), /<p:graphicFrame>/g)).toBe(1)
    expect(await pkg.read('ppt/diagrams/layout1.xml')).toContain(
      'uniqueId="urn:genoffice/officeart/layout/organizationChart"',
    )
    const drawing = await pkg.read('ppt/diagrams/drawing1.xml')
    const tops = drawing
      .split('<dsp:sp ')
      .filter((sp) => sp.includes('prst="rect"'))
      .map((sp) => Number(/<a:off x="-?\d+" y="(\d+)"\/>/.exec(sp)![1]))
    expect(tops).toHaveLength(4)
    expect(tops.slice(1).every((y) => y === tops[1] && y > tops[0]!)).toBe(true)
    expect(count(drawing, /<a:custGeom>/g)).toBe(3)
    await page.screenshot({
      path: 'e2e/artifacts/screenshots/slides-insert-smartart-org-chart.png',
    })
  } finally {
    await finish(app, dir)
  }
})

test('SmartArt Design: a step picked on the canvas moves, takes a shape after it, text from the pane, a fill of its own and Delete; the diagram changes layout and colours and converts to shapes', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck(PLAIN_LIST)
  try {
    await convertToBasicProcess(page)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const part = async (name: string) => (await saved(page, pptx)).read(`ppt/diagrams/${name}1.xml`)
    const ctl = (id: string) => page.locator(`.ribbon-body [data-smartart="${id}"]`)
    const toCanvas = () =>
      page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur?.())

    // PowerPoint's controls, in its order; with no step picked only a shape can be added
    await showTab(page, 'SmartArt Design')
    expect(
      await page
        .locator('.ribbon-body [data-smartart]')
        .evaluateAll((els) => els.map((el) => el.getAttribute('data-smartart'))),
    ).toEqual([
      'saAddShape',
      'smartart-add-bullet',
      'smartart-text-pane',
      'smartart-promote',
      'smartart-demote',
      'smartart-right-to-left',
      'smartart-move-before',
      'smartart-move-after',
      'saBranch',
      'saLayouts',
      'saColors',
      'saStyles',
      'smartart-reset',
      'saConvert',
    ])
    await expect(ctl('saAddShape')).toBeEnabled()
    await expect(ctl('saBranch')).toBeDisabled()
    await expect(ctl('smartart-move-after')).toBeDisabled()
    await expect(ctl('smartart-promote')).toBeDisabled()

    // a click on the first step of the selected diagram picks that step
    const rel = (await page.locator('.stage-rel').first().boundingBox())!
    await page.mouse.click(rel.x + rel.width * 0.205, rel.y + rel.height * 0.533)
    await expect(ctl('smartart-move-after')).toBeEnabled(pick)
    await expect(ctl('smartart-move-before')).toBeDisabled()
    await ctl('smartart-move-after').click()
    await expect
      .poll(async () => texts(await part('data')), pick)
      .toEqual(['Build', 'Plan', 'Ship'])

    // the pick went with the step: a shape after it is the third
    await ctl('saAddShape').click()
    await expect(page.locator('[data-smartart-add="above"]')).toBeDisabled()
    await page.locator('[data-smartart-add="after"]').click(pick)
    await expect.poll(async () => count(await part('drawing'), /prst="roundRect"/g)).toBe(4)

    // the Text Pane opens on the new, empty item; what is typed is drawn
    await ctl('smartart-text-pane').click()
    await expect(ctl('smartart-text-pane')).toHaveAttribute('aria-checked', 'true')
    await expect.poll(() => outline(page), pick).toBe('Build\nPlan\n\nShip')
    await page.keyboard.type('Review')
    await expect
      .poll(async () => texts(await part('drawing')), pick)
      .toEqual(['Build', 'Plan', 'Review', 'Ship'])
    await page.keyboard.press('Tab')
    await expect.poll(() => outline(page), pick).toBe('Build\nPlan\n\tReview\nShip')
    await page.keyboard.press('Shift+Tab')
    await expect.poll(() => outline(page), pick).toBe('Build\nPlan\nReview\nShip')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-smartart-design-pane.png' })
    await page.locator('.smartart-pane-close').click()
    await expect(page.locator('.smartart-pane')).toHaveCount(0)

    // Shape Fill colours the picked step alone, on its own point; the colours part is untouched
    await openDrawingControl(page, 'Shape Fill')
    await page.locator('.gcp-standard-row .gcp-swatch').nth(3).click(pick)
    const picked = /<a:solidFill><a:srgbClr val="[0-9A-F]{6}"\/><\/a:solidFill><a:ln w=/g
    await expect.poll(async () => count(await part('drawing'), picked), pick).toBe(1)
    expect(await part('colors')).not.toContain('srgbClr')
    expect(count(await part('data'), /<dgm:spPr><a:solidFill>/g)).toBe(1)

    // Delete takes the picked step, not the diagram
    await toCanvas()
    await page.keyboard.press('Delete')
    await expect
      .poll(async () => texts(await part('data')), pick)
      .toEqual(['Build', 'Plan', 'Ship'])
    expect((await saved(page, pptx)).diagrams).toEqual(partNames(1))

    // Change Layout: the same items under the other layout's definition
    await showTab(page, 'SmartArt Design')
    await ctl('saLayouts').click()
    await page.locator('.rb-menu-wide [data-smartart-layout="cycle"]').click(pick)
    await expect
      .poll(async () => part('layout'), pick)
      .toContain('uniqueId="urn:genoffice/officeart/layout/basicCycle"')
    expect(await part('data')).toContain('loTypeId="urn:genoffice/officeart/layout/basicCycle"')
    expect(texts(await part('drawing'))).toEqual(['Build', 'Plan', 'Ship'])
    expect(count(await part('drawing'), /prst="ellipse"/g)).toBe(3)

    // Change Colors: another accent of the theme
    await ctl('saColors').click()
    await page.locator('[data-smartart-colors="accent2"]').click(pick)
    await expect
      .poll(async () => part('colors'), pick)
      .toContain('uniqueId="urn:genoffice/officeart/colors/accent2"')
    expect(await part('drawing')).toContain('<a:schemeClr val="accent2"/>')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-smartart-design-cycle.png' })

    // Convert to Shapes: an ordinary group, no diagram part, and the tab is gone
    await ctl('saConvert').click()
    await page.locator('[data-smartart-convert="shapes"]').click(pick)
    await expect.poll(async () => (await saved(page, pptx)).diagrams, pick).toEqual([])
    const pkg = await saved(page, pptx)
    const slide = await pkg.read('ppt/slides/slide1.xml')
    expect(count(slide, /<p:grpSp>/g)).toBe(1)
    expect(slide).not.toContain('graphicFrame')
    expect(texts(slide)).toEqual(['Build', 'Plan', 'Ship'])
    expect(await pkg.read('ppt/slides/_rels/slide1.xml.rels')).not.toContain('diagram')
    await expect(page.locator('.ribbon-tab', { hasText: /^SmartArt Design$/ })).toHaveCount(0)

    // one Undo brings the diagram back
    await page.evaluate(() => window.slidesApi.undo())
    expect((await saved(page, pptx)).diagrams).toEqual(partNames(1))
  } finally {
    await finish(app, dir)
  }
})

test('SmartArt Design: Text Pane is a check box, Reset Graphic takes the formatting off, and Convert to Text leaves a bulleted text box', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    await convertToBasicProcess(page)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const ctl = (id: string) => page.locator(`.ribbon-body [data-smartart="${id}"]`)
    // whichever diagram is left on the slide
    const data = async () => {
      const pkg = await saved(page, pptx)
      return pkg.read(pkg.diagrams.find((name) => name.includes('/data'))!)
    }
    const toCanvas = () =>
      page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur?.())
    const paneHasFocus = () =>
      page.evaluate(() => !!document.activeElement?.closest('.smartart-pane'))

    await showTab(page, 'SmartArt Design')
    await ctl('smartart-text-pane').click()
    await expect.poll(() => outline(page), pick).toBe('Plan\n\tScope\nBuild\nShip')

    // The pane stays on for whichever diagram is selected next, and that is all it does: it
    // takes no keyboard focus and picks no item, so Delete is still the diagram's.
    await toCanvas()
    await page.keyboard.press('Escape')
    await page.keyboard.press('ControlOrMeta+d')
    await expect
      .poll(async () => (await saved(page, pptx)).diagrams, pick)
      .toEqual([...partNames(1), ...partNames(2)].sort())
    await expect(page.locator('.smartart-pane')).toHaveCount(1)
    expect(await paneHasFocus()).toBe(false)
    // the corner of the first diagram that its copy, set off down and right, leaves free
    const rel = (await page.locator('.stage-rel').first().boundingBox())!
    await page.mouse.click(rel.x + rel.width * 0.108, rel.y + rel.height * 0.28)
    await expect(page.locator('.smartart-pane')).toHaveCount(1)
    expect(await paneHasFocus()).toBe(false)
    await page.keyboard.press('Delete')
    await expect.poll(async () => (await saved(page, pptx)).diagrams, pick).toHaveLength(5)
    expect(
      count(await (await saved(page, pptx)).read('ppt/slides/slide1.xml'), /<p:graphicFrame>/g),
    ).toBe(1)

    // the one that is left: the check box turns the pane off
    await page.mouse.click(rel.x + rel.width * 0.5, rel.y + rel.height * 0.55)
    await showTab(page, 'SmartArt Design')
    await expect.poll(() => outline(page), pick).toBe('Plan\n\tScope\nBuild\nShip')
    await ctl('smartart-text-pane').click()
    await expect(page.locator('.smartart-pane')).toHaveCount(0)
    await expect(ctl('smartart-text-pane')).toHaveAttribute('aria-checked', 'false')

    await page.evaluate(() => (document.activeElement as HTMLElement | null)?.blur?.())
    await page.keyboard.press('ControlOrMeta+b')
    await expect.poll(async () => count(await data(), /<a:rPr b="1"\/>/g), pick).toBe(4)
    await ctl('smartart-reset').click()
    await expect.poll(async () => count(await data(), /b="1"/g), pick).toBe(0)
    expect(texts(await data())).toEqual(['Plan', 'Scope', 'Build', 'Ship'])

    await ctl('saConvert').click()
    await page.locator('[data-smartart-convert="text"]').click(pick)
    await expect.poll(async () => (await saved(page, pptx)).diagrams, pick).toEqual([])
    const slide = await (await saved(page, pptx)).read('ppt/slides/slide1.xml')
    expect(slide).not.toContain('graphicFrame')
    expect(texts(slide)).toEqual(['Plan', 'Scope', 'Build', 'Ship'])
    expect(count(slide, /<a:buChar /g)).toBe(4)
    expect(count(slide, / lvl="1" /g)).toBe(1)
  } finally {
    await finish(app, dir)
  }
})

test('SmartArt Design: Right to Left mirrors a Basic Process and is kept in the file, Change Colors marks the current choice, and Add Assistant adds an assistant to an Organization Chart', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck(PLAIN_LIST)
  try {
    await convertToBasicProcess(page)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const part = async (name: string) => (await saved(page, pptx)).read(`ppt/diagrams/${name}1.xml`)
    const ctl = (id: string) => page.locator(`.ribbon-body [data-smartart="${id}"]`)
    const firstStepX = async () => Number(/<a:off x="(\d+)"/.exec(await part('drawing'))![1])

    await showTab(page, 'SmartArt Design')
    const left = await firstStepX()
    await expect(ctl('smartart-right-to-left')).toHaveAttribute('aria-checked', 'false')
    await ctl('smartart-right-to-left').click()
    await expect.poll(async () => part('data'), pick).toContain('<dgm:dir val="rev"/>')
    await expect(ctl('smartart-right-to-left')).toHaveAttribute('aria-checked', 'true')
    // the first step is drawn at the right, and still reads Plan
    expect(await firstStepX()).toBeGreaterThan(left)
    expect(texts(await part('drawing'))).toEqual(['Plan', 'Build', 'Ship'])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-smartart-right-to-left.png' })
    await ctl('smartart-right-to-left').click()
    await expect.poll(firstStepX, pick).toBe(left)

    // Change Colors: PowerPoint's names under its headings, the current one marked
    await ctl('saColors').click()
    await expect(page.locator('.rb-drop .rb-menu-cat').first()).toHaveText('Primary Theme Colors')
    await expect(page.locator('.rb-drop .rb-menu-cat').nth(2)).toHaveText('Accent 1')
    await expect(page.locator('[data-smartart-colors="accent1"]')).toHaveText(
      'Colored Fill - Accent 1',
    )
    await expect(page.locator('[data-smartart-colors="accent1"]')).toHaveAttribute(
      'aria-checked',
      'true',
    )
    await page.locator('[data-smartart-colors="accent3"]').click(pick)
    await expect
      .poll(async () => part('colors'), pick)
      .toContain('uniqueId="urn:genoffice/officeart/colors/accent3"')
    await ctl('saColors').click()
    await expect(page.locator('[data-smartart-colors="accent3"]')).toHaveAttribute(
      'aria-checked',
      'true',
    )
    await expect(page.locator('[data-smartart-colors="accent1"]')).toHaveAttribute(
      'aria-checked',
      'false',
    )
    await ctl('saColors').click()

    // a layout that is the same both ways takes the tick and keeps its drawing, as in PowerPoint
    await ctl('saLayouts').click()
    await page.locator('.rb-menu-wide [data-smartart-layout="list"]').click(pick)
    await expect.poll(async () => part('layout'), pick).toContain('layout/verticalBulletList"')
    await expect(ctl('smartart-right-to-left')).toBeEnabled()
    await expect(ctl('smartart-right-to-left')).toHaveAttribute('aria-checked', 'false')
    const listDrawn = await part('drawing')
    await ctl('smartart-right-to-left').click()
    await expect.poll(async () => part('data'), pick).toContain('<dgm:dir val="rev"/>')
    await expect(ctl('smartart-right-to-left')).toHaveAttribute('aria-checked', 'true')
    expect(await part('drawing')).toBe(listDrawn)
    await ctl('smartart-right-to-left').click()
    await expect.poll(async () => part('data'), pick).not.toContain('<dgm:dir val="rev"/>')

    // Organization Chart: with a box picked, Add Shape > Add Assistant adds an assistant under it
    await ctl('saLayouts').click()
    await page.locator('.rb-menu-wide [data-smartart-layout="hierarchy"]').click(pick)
    await expect.poll(async () => part('layout'), pick).toContain('layout/organizationChart"')
    await ctl('saAddShape').click()
    await expect(page.locator('[data-smartart-add="assistant"]')).toBeDisabled()
    await ctl('saAddShape').click()
    // Layout needs a box: off with the frame alone selected
    await expect(ctl('saBranch')).toBeDisabled()
    await ctl('smartart-text-pane').click()
    await page.locator('.smartart-pane-line input').first().click()
    await ctl('saAddShape').click()
    await page.locator('[data-smartart-add="assistant"]').click(pick)
    await expect.poll(async () => count(await part('data'), /type="asst"/g), pick).toBe(1)
    // the new assistant is picked: as in PowerPoint, Add Assistant again puts one under it and
    // Add Shape After another assistant beside it
    await ctl('saAddShape').click()
    await page.locator('[data-smartart-add="assistant"]').click(pick)
    await expect.poll(async () => count(await part('data'), /type="asst"/g), pick).toBe(2)
    await expect.poll(() => outline(page), pick).toBe('Plan\n\t\n\t\t\nBuild\nShip')
    await ctl('saAddShape').click()
    await page.locator('[data-smartart-add="after"]').click(pick)
    await expect.poll(async () => count(await part('data'), /type="asst"/g), pick).toBe(3)
    await expect.poll(() => outline(page), pick).toBe('Plan\n\t\n\t\t\n\t\t\nBuild\nShip')
    await page.evaluate(() => window.slidesApi.undo())
    await expect.poll(async () => count(await part('data'), /type="asst"/g), pick).toBe(2)
    // the new, empty box says [Text] on the canvas only: nothing of it is in the file
    const pkg = await saved(page, pptx)
    for (const name of ['data', 'drawing'])
      expect(await pkg.read(`ppt/diagrams/${name}1.xml`)).not.toContain('[Text]')
    expect(texts(await pkg.read('ppt/diagrams/drawing1.xml'))).toEqual(['Plan', 'Build', 'Ship'])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-smartart-assistant.png' })
  } finally {
    await finish(app, dir)
  }
})

test('an Organization Chart and a Hierarchy List join each item to the one above by one connector, bent as PowerPoint bends it', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    await convertTo(page, 'Organization Chart')
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const part = async (name: string) => (await saved(page, pptx)).read(`ppt/diagrams/${name}1.xml`)
    const ctl = (id: string) => page.locator(`.ribbon-body [data-smartart="${id}"]`)
    // each connector: how many points its line has, and its box
    const connectors = async () =>
      (await part('drawing'))
        .split('<dsp:sp ')
        .filter((sp) => sp.includes('<a:custGeom>'))
        .map((sp) => ({
          points: count(sp, /<a:pt /g),
          cx: Number(/<a:ext cx="(\d+)"/.exec(sp)![1]),
          filled: !sp.includes('<a:noFill/><a:ln w="12700">'),
        }))
    // Scope is straight under Plan: a line of two points, in the box PowerPoint gives one
    expect(await connectors()).toEqual([{ points: 2, cx: 91440, filled: false }])
    expect(await part('drawing')).not.toContain('prst="line"')

    // three assistants: each joined at its side by a line that bends once; the item under
    // them keeps its own line
    await showTab(page, 'SmartArt Design')
    await ctl('smartart-text-pane').click()
    for (const n of [1, 2, 3]) {
      // the new assistant is picked, and Add Assistant there would go under it
      await page.locator('.smartart-pane-line input').first().click()
      await ctl('saAddShape').click()
      await page.locator('[data-smartart-add="assistant"]').click(pick)
      await expect.poll(async () => count(await part('data'), /type="asst"/g), pick).toBe(n)
    }
    const withAides = await connectors()
    expect(withAides.map((c) => c.points).sort()).toEqual([2, 3, 3, 3])
    expect(withAides.every((c) => !c.filled)).toBe(true)
    expect(await part('drawing')).not.toContain('prst="line"')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-smartart-org-connectors.png' })

    // as a Hierarchy List every item under Plan hangs from one line: down, then across
    await ctl('saLayouts').click()
    await page.locator('.rb-menu-wide [data-smartart-layout="hierarchyList"]').click(pick)
    await expect.poll(async () => part('layout'), pick).toContain('layout/hierarchyList"')
    const hung = await connectors()
    expect(hung.map((c) => c.points)).toEqual([3, 3, 3, 3])
    expect(await part('drawing')).not.toContain('prst="line"')
    await page.screenshot({
      path: 'e2e/artifacts/screenshots/slides-smartart-hierarchy-list-connectors.png',
    })
  } finally {
    await finish(app, dir)
  }
})

test('SmartArt Design: Layout of an Organization Chart has PowerPoint\u2019s four entries for the box picked, writes the choice on that box and hangs what is under it; one Undo each', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    await convertTo(page, 'Organization Chart')
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const part = async (name: string) => (await saved(page, pptx)).read(`ppt/diagrams/${name}1.xml`)
    const ctl = (id: string) => page.locator(`.ribbon-body [data-smartart="${id}"]`)
    // where the box that reads `text` is drawn
    const boxOf = async (text: string) => {
      const sp = (await part('drawing')).split('<dsp:sp ').find((s) => s.includes(`>${text}<`))!
      const at = /<a:off x="(-?\d+)" y="(-?\d+)"\/><a:ext cx="(\d+)"/.exec(sp)!
      return { x: Number(at[1]), y: Number(at[2]), cx: Number(at[3]) }
    }
    await showTab(page, 'SmartArt Design')
    // off with the frame alone selected
    await expect(ctl('saBranch')).toBeDisabled()
    const standard = await part('drawing')
    const plan = await boxOf('Plan')
    const scope = await boxOf('Scope')
    expect(scope.x + scope.cx / 2).toBe(plan.x + plan.cx / 2)

    await ctl('smartart-text-pane').click()
    await page.locator('.smartart-pane-line input').first().click()
    await expect(ctl('saBranch')).toBeEnabled()
    await ctl('saBranch').click()
    await expect(page.locator('[data-smartart-branch]')).toHaveText([
      'Standard',
      'Both',
      'Left Hanging',
      'Right Hanging',
    ])
    await expect(page.locator('[data-smartart-branch][aria-checked]')).toHaveCount(0)
    await expect(page.locator('[data-smartart-branch].active')).toHaveCount(0)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-smartart-org-layout-menu.png' })
    await page.locator('[data-smartart-branch="rightHanging"]').click(pick)
    await expect
      .poll(async () => part('data'), pick)
      .toContain('<dgm:presLayoutVars><dgm:hierBranch val="r"/></dgm:presLayoutVars>')
    // Scope hangs at the right of the line down from the middle of Plan, 0.65 of a box in
    const hung = await boxOf('Scope')
    const over = await boxOf('Plan')
    expect(Math.abs(hung.x - (over.x + over.cx * 0.65))).toBeLessThan(over.cx / 100)
    expect(hung.y).toBeGreaterThan(over.y)
    await page.screenshot({
      path: 'e2e/artifacts/screenshots/slides-smartart-org-right-hanging.png',
    })

    // the box stays picked: Left Hanging next, then Standard as the element without a value
    await expect(ctl('saBranch')).toBeEnabled()
    await ctl('saBranch').click()
    await page.locator('[data-smartart-branch="leftHanging"]').click(pick)
    await expect.poll(async () => part('data'), pick).toContain('<dgm:hierBranch val="l"/>')
    expect((await boxOf('Scope')).x).toBeLessThan((await boxOf('Plan')).x)
    await ctl('saBranch').click()
    await page.locator('[data-smartart-branch="standard"]').click(pick)
    await expect
      .poll(async () => part('data'), pick)
      .toContain('<dgm:presLayoutVars><dgm:hierBranch/></dgm:presLayoutVars>')
    expect(await part('drawing')).toBe(standard)

    await ctl('saBranch').click()
    await page.locator('[data-smartart-branch="both"]').click(pick)
    await expect.poll(async () => part('data'), pick).toContain('<dgm:hierBranch val="hang"/>')

    // Undo, one step each
    await page.evaluate(() => window.slidesApi.undo())
    await expect.poll(async () => part('data'), pick).toContain('<dgm:hierBranch/>')
    await page.evaluate(() => window.slidesApi.undo())
    await expect.poll(async () => part('data'), pick).toContain('<dgm:hierBranch val="l"/>')
    await page.evaluate(() => window.slidesApi.undo())
    await expect.poll(async () => part('data'), pick).toContain('<dgm:hierBranch val="r"/>')
    await page.evaluate(() => window.slidesApi.undo())
    await expect.poll(async () => part('data'), pick).not.toContain('dgm:hierBranch')
    expect(await part('drawing')).toBe(standard)
  } finally {
    await finish(app, dir)
  }
})

test('SmartArt Design: Right to Left mirrors a Pyramid List, and Change Colors and SmartArt Styles show the diagram itself in each choice', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck(PLAIN_LIST)
  try {
    await convertToBasicProcess(page)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const part = async (name: string) => (await saved(page, pptx)).read(`ppt/diagrams/${name}1.xml`)
    const ctl = (id: string) => page.locator(`.ribbon-body [data-smartart="${id}"]`)
    const triangleX = async () =>
      Number(
        /<a:off x="(\d+)" y="\d+"\/><a:ext[^>]*\/><\/a:xfrm><a:prstGeom prst="triangle"/.exec(
          await part('drawing'),
        )?.[1] ?? -1,
      )

    await showTab(page, 'SmartArt Design')
    await ctl('saLayouts').click()
    await page.locator('.rb-menu-wide [data-smartart-layout="pyramidList"]').click(pick)
    await expect.poll(async () => part('layout'), pick).toContain('layout/pyramidList"')
    expect(await triangleX()).toBe(0)
    await expect(ctl('smartart-right-to-left')).toBeEnabled()
    await ctl('smartart-right-to-left').click()
    await expect.poll(async () => part('data'), pick).toContain('<dgm:dir val="rev"/>')
    // the triangle stands at the right now, and the items read as they did
    await expect.poll(triangleX, pick).toBeGreaterThan(0)
    expect(texts(await part('drawing'))).toEqual(['Plan', 'Build', 'Ship'])
    await page.screenshot({
      path: 'e2e/artifacts/screenshots/slides-smartart-rtl-pyramid-list.png',
    })

    // every colour choice is a picture of this layout: a triangle and three boxes
    await ctl('saColors').click()
    const choices = page.locator('.rb-drop [data-smartart-colors]')
    await expect(choices).toHaveCount(38)
    await expect(page.locator('.rb-drop [data-smartart-colors] svg')).toHaveCount(38)
    await expect(page.locator('[data-smartart-colors="accent1"] svg path')).toHaveCount(4)
    await ctl('saColors').click()
    // and every style, the ones with a scene through their camera
    await ctl('saStyles').click()
    await expect(page.locator('.rb-menu-wide [data-smartart-style] svg')).toHaveCount(14)
    await expect(
      page.locator('.rb-menu-wide [data-smartart-style="brickScene"] svg g[data-scene]'),
    ).toHaveCount(1)
    await expect(
      page.locator('.rb-menu-wide [data-smartart-style="simple"] svg g[data-scene]'),
    ).toHaveCount(0)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-smartart-style-thumbs.png' })
  } finally {
    await finish(app, dir)
  }
})

test('a click on the icon of an empty picture place puts a picture from a file there; it stays with its item through an edit, is recoloured with the diagram, and one Undo takes it out', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(PLAIN_LIST)
  try {
    const picture = join(dir, 'photo.png')
    await writeFile(
      picture,
      Buffer.from(
        'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
        'base64',
      ),
    )
    await app.evaluate(({ dialog }, path) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] })
    }, picture)
    await convertTo(page, 'Vertical Picture Accent List')
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    expect(await (await saved(page, pptx)).read('ppt/diagrams/data1.xml')).not.toContain(
      'type="pres"',
    )

    // the first item's bar, then the icon in the middle of its round place
    const rel = (await page.locator('.stage-rel').first().boundingBox())!
    await page.mouse.click(rel.x + rel.width * 0.474, rel.y + rel.height * 0.341)
    await page.mouse.click(rel.x + rel.width * 0.2549, rel.y + rel.height * 0.341)
    const withPicture = [
      'ppt/diagrams/_rels/data1.xml.rels',
      'ppt/diagrams/_rels/drawing1.xml.rels',
      ...partNames(1),
    ].sort()
    await expect.poll(async () => (await saved(page, pptx)).diagrams, pick).toEqual(withPicture)
    let pkg = await saved(page, pptx)
    const data = await pkg.read('ppt/diagrams/data1.xml')
    // where PowerPoint keeps it: on the presentation point of the first item's picture shape
    const first =
      /<dgm:pt modelId="([^"]+)"><dgm:prSet[^>]*\/><dgm:spPr\/><dgm:t>[\s\S]*?<a:t>Plan<\/a:t>/.exec(
        data,
      )![1]!
    expect(data).toContain(
      `<dgm:prSet presAssocID="${first}" presName="photo" presStyleLbl="fgImgPlace1" presStyleIdx="0" presStyleCnt="3"/><dgm:spPr><a:blipFill>`,
    )
    expect(count(data, /<a:blip /g)).toBe(1)
    expect(count(await pkg.read('ppt/diagrams/drawing1.xml'), /<a:blipFill>/g)).toBe(1)
    expect(await pkg.read('ppt/diagrams/_rels/drawing1.xml.rels')).toContain('../media/image')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-smartart-picture-filled.png' })

    // the item stays picked: moved after the next one, it takes its picture along
    await showTab(page, 'SmartArt Design')
    await page.locator('.ribbon-body [data-smartart="smartart-move-after"]').click(pick)
    await expect
      .poll(async () => texts(await (await saved(page, pptx)).read('ppt/diagrams/data1.xml')))
      .toEqual(['Build', 'Plan', 'Ship'])
    pkg = await saved(page, pptx)
    expect(await pkg.read('ppt/diagrams/data1.xml')).toContain(
      `<dgm:prSet presAssocID="${first}" presName="photo" presStyleLbl="fgImgPlace1" presStyleIdx="1" presStyleCnt="3"/><dgm:spPr><a:blipFill>`,
    )
    const shapes = (await pkg.read('ppt/diagrams/drawing1.xml')).split('<dsp:sp ').slice(1)
    expect(shapes.map((sp) => sp.includes('<a:blipFill>'))).toEqual([
      false,
      false,
      false,
      true,
      false,
      false,
    ])

    // Recolor Pictures in SmartArt Graphic, under the galleries of Change Colors
    const dataNow = async () => (await saved(page, pptx)).read('ppt/diagrams/data1.xml')
    const recolor = page.locator('[data-smartart-recolor]')
    await page.locator('.ribbon-body [data-smartart="saColors"]').click(pick)
    await expect(recolor).toHaveAttribute('aria-checked', 'false', pick)
    await recolor.click(pick)
    await expect.poll(dataNow, pick).toContain('<a:duotone><a:schemeClr val="accent1">')
    expect(await dataNow()).toContain('recolorImg')
    expect(
      count(await (await saved(page, pptx)).read('ppt/diagrams/drawing1.xml'), /<a:duotone>/g),
    ).toBe(1)
    await page.locator('.ribbon-body [data-smartart="saColors"]').click(pick)
    await expect(recolor).toHaveAttribute('aria-checked', 'true', pick)
    await page.evaluate(() => window.slidesApi.undo())
    await expect.poll(dataNow, pick).not.toContain('duotone')

    await page.evaluate(() => window.slidesApi.undo())
    await page.evaluate(() => window.slidesApi.undo())
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    expect(await (await saved(page, pptx)).read('ppt/diagrams/data1.xml')).not.toContain(
      '<a:blipFill>',
    )
  } finally {
    await finish(app, dir)
  }
})

test('Insert > SmartArt > Radial List has one place for a picture, filled from the right-click menu', async () => {
  test.setTimeout(180_000)
  const { app, page, dir, pptx } = await openDeck(LIST)
  try {
    const picture = join(dir, 'photo.png')
    await writeFile(
      picture,
      Buffer.from(
        'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==',
        'base64',
      ),
    )
    await app.evaluate(({ dialog }, path) => {
      dialog.showOpenDialog = async () => ({ canceled: false, filePaths: [path] })
    }, picture)
    await showTab(page, 'Insert')
    await page
      .locator('.ribbon-body button.rb-big', { hasText: /^SmartArt$/ })
      .first()
      .click(pick)
    await page.locator('.rb-menu-wide button', { hasText: /^Radial List$/ }).click(pick)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    // the new diagram is selected and in the middle of the slide: its menu has the picture command
    await page.locator('.stage-wrap').first().click({ button: 'right' })
    const menu = page.locator('.ctx-menu')
    await menu.locator('text=Change Picture').first().hover()
    await page.locator('.ctx-menu, .ctx-submenu').locator('text=From a File…').first().click(pick)
    await expect
      .poll(async () => (await saved(page, pptx)).diagrams, pick)
      .toContain('ppt/diagrams/_rels/data1.xml.rels')
    const data = await (await saved(page, pptx)).read('ppt/diagrams/data1.xml')
    expect(data).toMatch(/presName="hub" presStyleLbl="node1"[^>]*\/><dgm:spPr><a:blipFill>/)
    expect(count(data, /<a:blip /g)).toBe(1)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-smartart-radial-picture.png' })
  } finally {
    await finish(app, dir)
  }
})

test('SmartArt Design: Change Colors is PowerPoint\u2019s grouped gallery and SmartArt Styles its fourteen styles; each choice is written as a part of our own and marked as current', async () => {
  test.setTimeout(240_000)
  const { app, page, dir, pptx } = await openDeck(PLAIN_LIST)
  try {
    await convertToBasicProcess(page)
    await expect.poll(async () => (await saved(page, pptx)).diagrams).toEqual(partNames(1))
    const part = async (name: string) => (await saved(page, pptx)).read(`ppt/diagrams/${name}1.xml`)
    const ctl = (id: string) => page.locator(`.ribbon-body [data-smartart="${id}"]`)
    const stepFills = async () =>
      (await part('drawing'))
        .split('<dsp:sp ')
        .filter((sp) => sp.includes('prst="roundRect"'))
        .map((sp) => /<a:solidFill>(.*?)<\/a:solidFill>/.exec(sp)?.[1] ?? '')

    await showTab(page, 'SmartArt Design')
    await ctl('saColors').click()
    await expect(page.locator('.rb-sa-colors .rb-menu-cat')).toHaveText([
      'Primary Theme Colors',
      'Colorful',
      'Accent 1',
      'Accent 2',
      'Accent 3',
      'Accent 4',
      'Accent 5',
      'Accent 6',
    ])
    await expect(page.locator('.rb-sa-colors [data-smartart-colors]')).toHaveCount(38)
    // nothing to recolour in a diagram with no picture
    await expect(page.locator('.rb-sa-colors [data-smartart-recolor]')).toBeDisabled()
    await expect(page.locator('[data-smartart-colors="accent2Range"]')).toHaveText(
      'Gradient Range - Accent 2',
    )
    await page.locator('[data-smartart-colors="colorful"]').click(pick)
    await expect
      .poll(async () => part('colors'), pick)
      .toContain('uniqueId="urn:genoffice/officeart/colors/colorful"')
    expect(await stepFills()).toEqual([2, 3, 4].map((n) => `<a:schemeClr val="accent${n}"/>`))
    await ctl('saColors').click()
    await expect(page.locator('[data-smartart-colors="colorful"]')).toHaveAttribute(
      'aria-checked',
      'true',
    )
    // an outline choice: light boxes, and text that follows the colours part to dark
    await page.locator('[data-smartart-colors="accent1Outline"]').click(pick)
    await expect.poll(stepFills, pick).toEqual(Array(3).fill('<a:schemeClr val="lt1"/>'))
    expect(await part('drawing')).toContain(
      '<a:fontRef idx="minor"><a:schemeClr val="dk1"/></a:fontRef>',
    )
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-smartart-colors-outline.png' })

    // SmartArt Styles: fourteen, PowerPoint's names in its order
    await ctl('saStyles').click()
    await expect(page.locator('.rb-menu-wide [data-smartart-style]')).toHaveText([
      'Simple Fill',
      'White Outline',
      'Subtle Effect',
      'Moderate Effect',
      'Intense Effect',
      'Polished',
      'Inset',
      'Cartoon',
      'Powder',
      'Brick Scene',
      'Flat Scene',
      'Metallic Scene',
      'Sunset Scene',
      'Bird\u2019s Eye Scene',
    ])
    await expect(page.locator('.rb-menu-wide [data-smartart-style="simple"]')).toHaveAttribute(
      'aria-checked',
      'true',
    )
    await page.locator('.rb-menu-wide [data-smartart-style="whiteOutline"]').click(pick)
    await expect
      .poll(async () => part('quickStyle'), pick)
      .toContain('uniqueId="urn:genoffice/officeart/quickstyle/whiteOutline"')
    expect(await part('data')).toContain(
      'qsTypeId="urn:genoffice/officeart/quickstyle/whiteOutline" qsCatId="simple"',
    )
    expect(await part('drawing')).toContain('<a:ln w="19050">')
    await ctl('saStyles').click()
    await page.locator('.rb-menu-wide [data-smartart-style="sunsetScene"]').click(pick)
    await expect
      .poll(async () => part('drawing'), pick)
      .toContain('<a:lightRig rig="sunset" dir="t"/>')
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-smartart-style-sunset.png' })
    // one Undo takes the style back, the next the colours
    await page.evaluate(() => window.slidesApi.undo())
    expect(await part('drawing')).not.toContain('scene3d')
  } finally {
    await finish(app, dir)
  }
})
