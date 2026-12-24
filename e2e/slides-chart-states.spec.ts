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
 * The new chart kinds against the states an insert or a type change can meet: undo and redo
 * take each of insert, change type and data edit back in one step; an insert while text is
 * being edited keeps the typed text; an insert over a multiple selection selects the chart.
 * The chart gallery scrolls to its last entry in a short window.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

async function buildPptx(path: string, withBox: boolean): Promise<void> {
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
    (withBox
      ? '<p:sp><p:nvSpPr><p:cNvPr id="4" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
        '<p:spPr><a:xfrm><a:off x="2514600" y="1143000"/><a:ext cx="4114800" cy="2857500"/></a:xfrm>' +
        '<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="4472C4"/></a:solidFill></p:spPr>' +
        '<p:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p>' +
        '<a:r><a:rPr lang="en-US"/><a:t>Old</a:t></a:r>' +
        '<a:r><a:rPr lang="en-US"><a:latin typeface="Verdana"/></a:rPr><a:t> kept</a:t></a:r>' +
        '</a:p></p:txBody>' +
        '</p:sp>'
      : '') +
    '</p:spTree></p:cSld></p:sld>'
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

interface Deck {
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}

async function openDeck(withBox = true): Promise<Deck> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-chartex-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx, withBox)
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

// an unsaved deck asks before closing, and nobody answers: end the process instead
async function killDeck({ app, dir }: Deck): Promise<void> {
  app.process().kill('SIGKILL')
  await rm(dir, { recursive: true, force: true }).catch(() => {})
}

const clickMenu = (app: ElectronApplication, path: string[]): Promise<boolean> =>
  app.evaluate(({ Menu }, labels) => {
    let items = Menu.getApplicationMenu()?.items ?? []
    let item: (typeof items)[number] | undefined
    for (const label of labels) {
      item = items.find((entry) => entry.label === label)
      items = item?.submenu?.items ?? []
    }
    if (!item?.enabled) return false
    item.click()
    return true
  }, path)

const presetKinds = (page: Page): Promise<Array<string | undefined>> =>
  page.evaluate(async () => {
    const nodes = (await window.slidesApi.getRenderSlides())?.[0]?.nodes ?? []
    return nodes.flatMap((node) => (node.type === 'chart' ? [node.styleInfo?.presetKind] : []))
  })

const mod = process.platform === 'darwin' ? 'Meta' : 'Control'
const undo = (page: Page) => page.keyboard.press(`${mod}+z`)
const redo = (page: Page) => page.keyboard.press(`${mod}+Shift+z`)

/** Clicks points of the stage until one selects the chart, and returns it */
async function clickChart(page: Page): Promise<{ x: number; y: number }> {
  const stage = (await page.locator('.stage-wrap').first().boundingBox())!
  await page.mouse.click(stage.x + 12, stage.y + 12)
  for (const fx of [0.5, 0.45, 0.4, 0.55, 0.6, 0.35])
    for (const fy of [0.5, 0.45, 0.4, 0.55, 0.35]) {
      const at = { x: stage.x + stage.width * fx, y: stage.y + stage.height * fy }
      await page.mouse.click(at.x, at.y)
      await page.waitForTimeout(250)
      if ((await page.locator('.ribbon-tab.active').textContent()) === 'Chart Design') return at
    }
  throw new Error('no point of the stage selects the chart')
}

const slideXml = async (deck: Deck): Promise<string> => {
  await deck.page.evaluate(() => window.slidesApi.save())
  const zip = await JSZip.loadAsync(await readFile(deck.pptx))
  return zip.file('ppt/slides/slide1.xml')!.async('string')
}
const chartXml = async (deck: Deck): Promise<string> => {
  await deck.page.evaluate(() => window.slidesApi.save())
  const zip = await JSZip.loadAsync(await readFile(deck.pptx))
  const name = Object.keys(zip.files).find((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n))!
  return zip.file(name)!.async('string')
}

const setSize = (app: ElectronApplication, bounds: { width: number; height: number }) =>
  app.evaluate(({ BrowserWindow }, b) => {
    for (const win of BrowserWindow.getAllWindows()) win.setBounds(b)
  }, bounds)

for (const size of [
  { width: 1100, height: 800 },
  { width: 1700, height: 1000 },
]) {
  test(`undo and redo take a Stock insert, its type change and its data edit back one step each (${size.width} wide)`, async () => {
    test.setTimeout(180_000)
    const deck = await openDeck(false)
    const { app, page } = deck
    try {
      await setSize(app, size)
      expect(await clickMenu(app, ['Insert', 'Chart', 'Stock'])).toBe(true)
      await expect.poll(() => presetKinds(page)).toEqual(['stockHLC'])
      await undo(page)
      await expect.poll(() => presetKinds(page)).toEqual([])
      await redo(page)
      await expect.poll(() => presetKinds(page)).toEqual(['stockHLC'])

      const at = await clickChart(page)
      await page.mouse.click(at.x, at.y, { button: 'right' })
      await page.getByText('Change Chart Type', { exact: true }).last().hover()
      await page.getByText('Stacked Line with Markers', { exact: true }).last().click()
      await expect.poll(() => presetKinds(page)).toEqual(['lineStackedMarkers'])
      await undo(page)
      await expect.poll(() => presetKinds(page)).toEqual(['stockHLC'])
      await redo(page)
      await expect.poll(() => presetKinds(page)).toEqual(['lineStackedMarkers'])
      await undo(page)
      await expect.poll(() => presetKinds(page)).toEqual(['stockHLC'])

      const sourceId = await page.evaluate(async () => {
        const nodes = (await window.slidesApi.getRenderSlides())![0]!.nodes
        return nodes.find((node) => node.type === 'chart')!.sourceId
      })
      await page.evaluate(
        (id) =>
          window.slidesApi.editChart({
            slideIndex: 0,
            sourceId: id,
            categories: ['d1', 'd2'],
            series: [
              { name: 'High', values: [91, 92] },
              { name: 'Low', values: [11, 12] },
              { name: 'Close', values: [51, 52] },
            ],
          }),
        sourceId,
      )
      expect(await chartXml(deck)).toContain('<c:v>91</c:v>')
      await undo(page)
      await expect.poll(() => chartXml(deck)).not.toContain('<c:v>91</c:v>')
      // the one step took the edit back and nothing else: still the stock chart, five days
      expect(await presetKinds(page)).toEqual(['stockHLC'])
      expect(await chartXml(deck)).toContain('<c:ptCount val="5"/>')
      await redo(page)
      await expect.poll(() => chartXml(deck)).toContain('<c:v>91</c:v>')
    } finally {
      await killDeck(deck)
    }
  })

  test(`a chart picked from the ribbon gallery with the mouse keeps text being typed (${size.width} wide)`, async () => {
    test.setTimeout(180_000)
    const deck = await openDeck()
    const { app, page } = deck
    try {
      await setSize(app, size)
      await page.locator('.ribbon-tab', { hasText: /^Insert$/ }).click()
      const stage = (await page.locator('.stage-wrap').first().boundingBox())!
      await page.mouse.dblclick(stage.x + stage.width / 2, stage.y + stage.height / 2)
      await page.keyboard.type('Typed')
      // on a narrow window the group is one button, and Chart sits in its dropdown
      const chart = page.locator('.ribbon-body button:visible', { hasText: /^Chart$/ }).first()
      const folded = page.locator(
        '.ribbon-body [data-ribbon-group="insertIllustrations"] > button.rb-group-fold',
      )
      if (!(await chart.isVisible())) await folded.click()
      await chart.click()
      await page.locator('.rb-menu-wide button', { hasText: /^High-Low-Close$/ }).click()
      await expect.poll(() => presetKinds(page)).toEqual(['stockHLC'])
      expect(await slideXml(deck)).toContain('Typed')
    } finally {
      await killDeck(deck)
    }
  })

  test(`a Stock insert keeps text being typed, and over a multiple selection selects the new chart (${size.width} wide)`, async () => {
    test.setTimeout(180_000)
    const deck = await openDeck()
    const { app, page } = deck
    try {
      await setSize(app, size)
      const stage = (await page.locator('.stage-wrap').first().boundingBox())!
      const centre = { x: stage.x + stage.width / 2, y: stage.y + stage.height / 2 }
      await page.mouse.dblclick(centre.x, centre.y)
      await page.keyboard.type('Typed')
      expect(await clickMenu(app, ['Insert', 'Chart', 'Stock'])).toBe(true)
      await expect.poll(() => presetKinds(page)).toEqual(['stockHLC'])
      expect(await slideXml(deck)).toContain('Typed')

      await page.mouse.click(stage.x + 12, stage.y + 12)
      await page.keyboard.press(`${mod}+a`)
      expect(await clickMenu(app, ['Insert', 'Chart', 'Stock'])).toBe(true)
      await expect.poll(() => presetKinds(page)).toEqual(['stockHLC', 'stockHLC'])
      await expect(page.locator('.ribbon-tab.active')).toHaveText('Chart Design')
    } finally {
      await killDeck(deck)
    }
  })

  test(`Chart Design > Quick Layout lists PowerPoint's layouts and applies one whole, in one undo step (${size.width} wide)`, async () => {
    test.setTimeout(180_000)
    const deck = await openDeck(false)
    const { app, page } = deck
    try {
      await setSize(app, size)
      expect(await clickMenu(app, ['Insert', 'Chart', 'Column'])).toBe(true)
      await expect.poll(() => presetKinds(page)).toEqual(['bar'])
      const layouts = page.locator('.rb-drop.rb-menu button', { hasText: /^✓?Layout \d+$/ })
      const openLayouts = async () => {
        const tab = page.locator('.ribbon-tab-context', { hasText: /^Chart Design$/ })
        await expect(tab).toBeVisible()
        if (!(await tab.getAttribute('class'))?.split(' ').includes('active')) await tab.click()
        await page.locator('.ribbon-body button:visible', { hasText: /^Quick Layout$/ }).click()
        await expect(layouts.first()).toBeVisible()
      }
      const apply = async (n: number) => {
        await openLayouts()
        await layouts.filter({ hasText: new RegExp(`Layout ${n}$`) }).click()
      }
      const marked = async () => {
        await openLayouts()
        // the current layout carries the menu tick (Docs' check glyph) before its name
        const names = await layouts
          .filter({ has: page.locator('.rb-menu-check') })
          .allTextContents()
        // the button closes its own list
        await page.locator('.ribbon-body button:visible', { hasText: /^Quick Layout$/ }).click()
        await expect(layouts).toHaveCount(0)
        return names.map((name) => `✓${name}`)
      }
      const saved = async () => {
        await page.evaluate(() => window.slidesApi.save())
        return chartXml(deck)
      }

      await openLayouts()
      expect((await layouts.allTextContents()).map((name) => name.replace('✓', ''))).toEqual(
        [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11].map((n) => `Layout ${n}`),
      )
      await layouts.filter({ hasText: /Layout 5$/ }).click()
      await expect.poll(saved).toContain('<c:dTable>')
      const five = await saved()
      expect(five).toContain('<c:autoTitleDeleted val="0"/>')
      expect(five).not.toContain('<c:legend>')
      expect(five).toMatch(/<c:valAx>.*<c:majorGridlines\/><c:title>/s)
      expect(await marked()).toEqual(['✓Layout 5'])

      await apply(10)
      await expect.poll(saved).toContain('<c:dLblPos val="inEnd"/>')
      const ten = await saved()
      expect(ten).not.toContain('<c:dTable>')
      expect(ten).toContain('<c:gapWidth val="75"/><c:overlap val="40"/>')
      expect(ten).toContain('<c:legendPos val="r"/>')
      expect(await marked()).toEqual(['✓Layout 10'])

      // the value on the third series alone
      expect(ten.match(/<c:showVal val="1"\/>/g)).toHaveLength(1)

      // one step back is Layout 5 again, whole
      expect(await clickMenu(app, ['Edit', 'Undo'])).toBe(true)
      await expect.poll(saved).toBe(five)
      // an undo leaves nothing selected
      await clickChart(page)
      expect(await marked()).toEqual(['✓Layout 5'])

      // the gallery follows the kind: a pie has seven layouts, and the one applied is marked
      await page.keyboard.press('Escape')
      expect(await clickMenu(app, ['Insert', 'Chart', 'Pie'])).toBe(true)
      await expect.poll(() => presetKinds(page)).toEqual(['bar', 'pie'])
      await openLayouts()
      expect(await layouts.count()).toBe(7)
      await layouts.filter({ hasText: /Layout 1$/ }).click()
      await expect
        .poll(async () => {
          await page.evaluate(() => window.slidesApi.save())
          const zip = await JSZip.loadAsync(await readFile(deck.pptx))
          return zip.file('ppt/charts/chart2.xml')!.async('string')
        })
        .toContain('<c:showCatName val="1"/><c:showSerName val="0"/><c:showPercent val="1"/>')
      expect(await marked()).toEqual(['✓Layout 1'])
    } finally {
      await killDeck(deck)
    }
  })
}

test('in a 720 px high window the chart gallery scrolls to its last entry, and that entry inserts', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck()
  const { app, page } = deck
  try {
    await setSize(app, { width: 1700, height: 720 })
    await page.locator('.ribbon-tab', { hasText: /^Insert$/ }).click()
    await page
      .locator('.ribbon-body button:visible', { hasText: /^Chart$/ })
      .first()
      .click()
    const gallery = page.locator('.rb-menu-wide')
    await expect(gallery).toBeVisible()
    const fits = await gallery.evaluate(
      (el) => el.getBoundingClientRect().bottom <= window.innerHeight,
    )
    expect(fits).toBe(true)
    const last = gallery.locator('button').last()
    // below the fold until the gallery is scrolled
    expect(
      await last.evaluate(
        (el) => el.getBoundingClientRect().top >= el.parentElement!.getBoundingClientRect().bottom,
      ),
    ).toBe(true)
    await last.scrollIntoViewIfNeeded()
    await last.click()
    await expect.poll(() => presetKinds(page)).toEqual(['comboAreaColumn'])
  } finally {
    await killDeck(deck)
  }
})
