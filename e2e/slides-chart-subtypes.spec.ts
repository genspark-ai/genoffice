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
 * Insert > Chart > Stock adds a High-Low-Close chart; the gallery's other new entries
 * (stacked bar, stacked line and area, bubble, Open-High-Low-Close) reach the file as the
 * standard chart parts. The application menu and the insert call are there at every
 * window width.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

async function buildPptx(path: string): Promise<void> {
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    '<p:nvGrpSpPr/><p:grpSpPr/>' +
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

async function openDeck(): Promise<Deck> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-chartex-'))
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

const SERIES = [
  { name: 'East', values: [4, 2, 3] },
  { name: 'West', values: [2, 4, 1] },
]
const ADDED = [
  { kind: 'barHStacked', categories: ['a', 'b', 'c'], series: SERIES },
  { kind: 'linePercentStacked', categories: ['a', 'b', 'c'], series: SERIES },
  { kind: 'areaStacked', categories: ['a', 'b', 'c'], series: SERIES },
  {
    kind: 'bubble',
    categories: ['0.7', '1.8', '2.6'],
    series: [
      { name: 'Y', values: [2.7, 3.2, 0.8] },
      { name: 'Size', values: [10, 4, 8] },
    ],
  },
  {
    kind: 'stockOHLC',
    categories: ['d1', 'd2', 'd3'],
    series: [
      { name: 'Open', values: [44, 25, 38] },
      { name: 'High', values: [55, 57, 57] },
      { name: 'Low', values: [11, 12, 13] },
      { name: 'Close', values: [32, 35, 34] },
    ],
  },
] as const

for (const size of [
  { width: 1100, height: 800 },
  { width: 1700, height: 1000 },
]) {
  test(`Insert > Chart > Stock and the new gallery kinds are drawn as themselves and saved as standard chart parts (${size.width} wide)`, async () => {
    test.setTimeout(180_000)
    const deck = await openDeck()
    const { app, page } = deck
    try {
      await app.evaluate(({ BrowserWindow }, bounds) => {
        for (const win of BrowserWindow.getAllWindows()) win.setBounds(bounds)
      }, size)
      expect(await clickMenu(app, ['Insert', 'Chart', 'Stock'])).toBe(true)
      await expect.poll(() => presetKinds(page)).toEqual(['stockHLC'])
      for (const chart of ADDED)
        await page.evaluate((op) => window.slidesApi.addChart(op), {
          ...chart,
          slideIndex: 0,
          xPx: 40,
          yPx: 40,
          wPx: 400,
          hPx: 240,
          fitWidthPx: 960,
        })
      await page.evaluate(() => window.slidesApi.save())
      const zip = await JSZip.loadAsync(await readFile(deck.pptx))
      const part = (n: number) => zip.file(`ppt/charts/chart${n}.xml`)!.async('string')
      const stock = await part(1)
      expect(stock).toContain('<c:hiLowLines><c:spPr>')
      expect(stock.match(/<c:ser>/g)).toHaveLength(3)
      expect(await part(2)).toContain('<c:barDir val="bar"/><c:grouping val="stacked"/>')
      expect(await part(3)).toContain('<c:lineChart><c:grouping val="percentStacked"/>')
      expect(await part(4)).toContain('<c:areaChart><c:grouping val="stacked"/>')
      expect(await part(5)).toContain('<c:bubbleSize>')
      expect(await part(6)).toContain('<c:upDownBars>')

      // read back from the saved parts, each chart is the entry it was inserted as
      expect(await presetKinds(page)).toEqual([
        'stockHLC',
        'barHStacked',
        // the older kind is listed under the entry it draws as
        'linePercentStackedMarkers',
        'areaStacked',
        'bubble',
        'stockOHLC',
      ])
    } finally {
      await killDeck(deck)
    }
  })
}

for (const size of [
  { width: 1100, height: 800 },
  { width: 1700, height: 1000 },
]) {
  test(`Insert > Chart > Line and X Y (Scatter) insert PowerPoint's default of the family (${size.width} wide)`, async () => {
    test.setTimeout(180_000)
    const deck = await openDeck()
    const { app, page } = deck
    try {
      await app.evaluate(({ BrowserWindow }, bounds) => {
        for (const win of BrowserWindow.getAllWindows()) win.setBounds(bounds)
      }, size)
      expect(await clickMenu(app, ['Insert', 'Chart', 'Line'])).toBe(true)
      await expect.poll(() => presetKinds(page)).toEqual(['lineNoMarkers'])
      expect(await clickMenu(app, ['Insert', 'Chart', 'X Y (Scatter)'])).toBe(true)
      await expect.poll(() => presetKinds(page)).toEqual(['lineNoMarkers', 'scatterMarkers'])
      await page.evaluate((op) => window.slidesApi.addChart(op), {
        kind: 'comboBarLinePrimary' as const,
        categories: ['a', 'b', 'c'],
        series: [...SERIES, { name: 'North', values: [3, 3, 5] }],
        slideIndex: 0,
        xPx: 40,
        yPx: 40,
        wPx: 400,
        hPx: 240,
        fitWidthPx: 960,
      })
      await expect
        .poll(() => presetKinds(page))
        .toEqual(['lineNoMarkers', 'scatterMarkers', 'comboBarLinePrimary'])

      await page.evaluate(() => window.slidesApi.save())
      const zip = await JSZip.loadAsync(await readFile(deck.pptx))
      const part = (n: number) => zip.file(`ppt/charts/chart${n}.xml`)!.async('string')
      const line = await part(1)
      expect(line).not.toContain('<c:marker val="1"/>')
      expect(line.match(/<c:marker><c:symbol val="none"\/><\/c:marker>/g)!.length).toBeGreaterThan(
        0,
      )
      // no line is drawn between the points of a plain scatter
      const scatter = await part(2)
      expect(scatter).toContain('<a:ln w="28575" cap="rnd"><a:noFill/><a:round/></a:ln>')
      // PowerPoint's sample: one series of three points, and no legend
      expect(scatter.match(/<c:ser>/g)).toHaveLength(1)
      expect(scatter).toContain('<c:ptCount val="3"/>')
      expect(scatter).not.toContain('<c:legend>')
      expect(await part(3)).not.toContain('<c:axId val="444444444"/>')

      // Stacked Area - Clustered Column: the areas first, stacked, the last series as columns over them
      await page.evaluate((op) => window.slidesApi.addChart(op), {
        kind: 'comboAreaColumn' as const,
        categories: ['a', 'b', 'c'],
        series: [...SERIES, { name: 'North', values: [3, 3, 5] }],
        slideIndex: 0,
        xPx: 480,
        yPx: 260,
        wPx: 400,
        hPx: 240,
        fitWidthPx: 960,
      })
      await expect
        .poll(() => presetKinds(page))
        .toEqual(['lineNoMarkers', 'scatterMarkers', 'comboBarLinePrimary', 'comboAreaColumn'])
      await page.evaluate(() => window.slidesApi.save())
      const areaColumn = await (
        await JSZip.loadAsync(await readFile(deck.pptx))
      )
        .file('ppt/charts/chart4.xml')!
        .async('string')
      expect(areaColumn).toContain('<c:areaChart><c:grouping val="stacked"/>')
      expect(areaColumn).toContain('<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/>')
      expect(areaColumn.indexOf('<c:areaChart>')).toBeLessThan(areaColumn.indexOf('<c:barChart>'))
      expect(areaColumn.match(/<c:ser>/g)).toHaveLength(SERIES.length + 1)
      await page.screenshot({
        path: `e2e/artifacts/screenshots/slides-combo-area-column-${size.width}.png`,
      })
    } finally {
      await killDeck(deck)
    }
  })
}
