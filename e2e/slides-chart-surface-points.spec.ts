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
 * Insert > Chart > Surface adds a 3-D Surface chart where PowerPoint lists it; it is drawn,
 * undone and redone, and its four kinds are saved as the standard surface parts. Inside a
 * selected column chart a click on a column picks its series and the next click the one
 * column, and Shape Fill then colours just that, the way PowerPoint does. A line is picked
 * by its line and its points, a bubble by its disc, and Escape steps back out. Everything is
 * reached through the application menu, the ribbon and Home, at a narrow and a wide window.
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
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-chart-points-'))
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

const charts = (page: Page) =>
  page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    return (slide?.nodes ?? []).flatMap((node) =>
      node.type === 'chart'
        ? [
            {
              sourceId: node.sourceId,
              kind: node.styleInfo?.presetKind,
              drawn: (node.paths?.length ?? 0) + node.bars.length,
              box: node.box,
              picks: node.picks ?? [],
              slideW: slide!.widthPx,
              slideH: slide!.heightPx,
            },
          ]
        : [],
    )
  })

const chartData = (page: Page) =>
  page.evaluate(async () => {
    const node = (await window.slidesApi.getRenderSlides())?.[0]?.nodes.find(
      (n) => n.type === 'chart',
    )
    return node ? window.slidesApi.getChartData(0, node.sourceId) : null
  })

type Mark = Awaited<ReturnType<typeof charts>>[number]['picks'][number]

/** a place inside a mark, in the chart box's own coordinates */
function markCentre(mark: Mark): [number, number] {
  if ('w' in mark) return [mark.x + mark.w / 2, mark.y + mark.h / 2]
  if ('px' in mark) return [mark.px, mark.py]
  if ('tol' in mark) return [(mark.x1 + mark.x2) / 2, (mark.y1 + mark.y2) / 2]
  throw new Error('no centre for this mark')
}

/** where a mark is on screen, from the slide's box and the mark's place on the slide */
async function markPoint(page: Page, find: (mark: Mark) => boolean): Promise<[number, number]> {
  const [chart] = await charts(page)
  const mark = chart!.picks.find(find)
  if (!mark) throw new Error('no such mark in the chart')
  const [mx, my] = markCentre(mark)
  const stage = (await page.locator('.stage-rel').first().boundingBox())!
  const x = (chart!.box.x + mx) / chart!.slideW
  const y = (chart!.box.y + my) / chart!.slideH
  return [stage.x + x * stage.width, stage.y + y * stage.height]
}

/** what is picked inside the selected chart: `row`, `row:point`, or nothing */
const picked = (page: Page) => page.locator('.stage-rel').first().getAttribute('data-chart-pick')
const chartTab = (page: Page) => page.locator('.ribbon-tab-context', { hasText: /^Chart Design$/ })

/**
 * Clicks a mark of an unselected chart `times` times: the chart, then the mark's series, then
 * the mark's point. Each click waits for what the one before it did.
 */
async function clickMark(
  page: Page,
  find: (mark: Mark) => boolean,
  row: number,
  pt: number,
  times: 1 | 2 | 3,
): Promise<void> {
  await expect(chartTab(page)).toHaveCount(0)
  await page.mouse.click(...(await markPoint(page, find)))
  await expect(chartTab(page)).toBeVisible()
  expect(await picked(page)).toBeNull()
  if (times === 1) return
  await page.mouse.click(...(await markPoint(page, find)))
  await expect.poll(() => picked(page)).toBe(`${row}`)
  if (times === 2) return
  await page.mouse.click(...(await markPoint(page, find)))
  await expect.poll(() => picked(page)).toBe(`${row}:${pt}`)
}

const clickColumn = (page: Page, row: number, pt: number, times: 2 | 3) =>
  clickMark(page, (m) => 'w' in m && m.row === row && m.pt === pt, row, pt, times)

async function deselect(page: Page): Promise<void> {
  const stage = (await page.locator('.stage-rel').first().boundingBox())!
  await page.mouse.click(stage.x + 4, stage.y + 4)
  await expect(chartTab(page)).toHaveCount(0)
}

/**
 * Shape Fill on Home, whatever the window width: on a narrow window Home folds its
 * Drawing group into one button, and the control sits in its dropdown.
 */
async function shapeFillControl(page: Page) {
  const home = page.locator('.ribbon-tab-scroller .ribbon-tab', { hasText: /^Home$/ })
  // pressing the tab that is already open hides the ribbon
  if (!(await home.getAttribute('class'))?.split(' ').includes('active')) await home.click()
  const control = page.locator('.ribbon-body button[aria-label="Shape Fill"]').first()
  const folded = page
    .locator('.ribbon-body [data-rbgroup="drawing"] button.rb-big')
    .filter({ hasText: 'Drawing' })
  await expect(control.or(folded).first()).toBeVisible({ timeout: 15_000 })
  if (!(await control.isVisible())) await folded.click({ timeout: 15_000 })
  await expect(control).toBeVisible()
  return control
}

async function pickShapeFill(page: Page, swatch: number): Promise<void> {
  const control = await shapeFillControl(page)
  await expect(control).toBeEnabled({ timeout: 15_000 })
  await control.click({ timeout: 15_000 })
  await page.locator('.gcp-standard-row .gcp-swatch').nth(swatch).click({ timeout: 15_000 })
}

const SERIES = [
  { name: 'East', values: [4, 2, 3] },
  { name: 'West', values: [2, 4, 1] },
  { name: 'North', values: [3, 3, 5] },
]

for (const size of [
  { width: 1100, height: 800 },
  { width: 1700, height: 1000 },
]) {
  test(`Insert > Chart > Surface is drawn, undone and redone, and the surface kinds are saved as surface parts (${size.width} wide)`, async () => {
    test.setTimeout(180_000)
    const deck = await openDeck()
    const { app, page } = deck
    try {
      await app.evaluate(({ BrowserWindow }, bounds) => {
        for (const win of BrowserWindow.getAllWindows()) win.setBounds(bounds)
      }, size)
      expect(await clickMenu(app, ['Insert', 'Chart', 'Surface'])).toBe(true)
      await expect.poll(async () => (await charts(page)).map((c) => c.kind)).toEqual(['surface3D'])
      expect((await charts(page))[0]!.drawn).toBeGreaterThan(20)

      expect(await clickMenu(app, ['Edit', 'Undo'])).toBe(true)
      await expect.poll(async () => (await charts(page)).length).toBe(0)
      expect(await clickMenu(app, ['Edit', 'Redo'])).toBe(true)
      await expect.poll(async () => (await charts(page)).map((c) => c.kind)).toEqual(['surface3D'])

      for (const kind of ['surfaceWireframe3D', 'contour', 'contourWireframe'] as const)
        await page.evaluate((op) => window.slidesApi.addChart(op), {
          kind,
          categories: ['a', 'b', 'c'],
          series: SERIES,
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
      expect(await part(1)).toContain('<c:surface3DChart><c:wireframe val="0"/>')
      expect(await part(2)).toContain('<c:surface3DChart><c:wireframe val="1"/>')
      expect(await part(3)).toContain('<c:surfaceChart><c:wireframe val="0"/>')
      expect(await part(4)).toContain('<c:surfaceChart><c:wireframe val="1"/>')
      expect((await charts(page)).map((c) => c.kind)).toEqual([
        'surface3D',
        'surfaceWireframe3D',
        'contour',
        'contourWireframe',
      ])
    } finally {
      await killDeck(deck)
    }
  })

  test(`a column picked inside a chart is filled on its own, and a picked series as a whole (${size.width} wide)`, async () => {
    test.setTimeout(180_000)
    const deck = await openDeck()
    const { app, page } = deck
    try {
      await app.evaluate(({ BrowserWindow }, bounds) => {
        for (const win of BrowserWindow.getAllWindows()) win.setBounds(bounds)
      }, size)
      expect(await clickMenu(app, ['Insert', 'Chart', 'Column'])).toBe(true)
      await expect.poll(async () => (await charts(page)).map((c) => c.kind)).toEqual(['bar'])
      expect((await charts(page))[0]!.picks.length).toBe(12)

      // the chart, then the series of the column, then the column itself
      await deselect(page)
      await clickColumn(page, 0, 1, 3)
      await pickShapeFill(page, 3)
      await expect
        .poll(async () =>
          (await chartData(page))?.pointColors.map((row) => row?.filter(Boolean).length ?? 0),
        )
        .toEqual([1, 0, 0])
      const filled = await chartData(page)
      expect(filled!.pointColors[0]![1]).toMatch(/^#[0-9A-Fa-f]{6}$/)
      expect(filled!.seriesColors).toEqual([undefined, undefined, undefined])

      // the pick stays on the column: another colour goes to the same one
      await pickShapeFill(page, 5)
      await expect
        .poll(async () => (await chartData(page))?.pointColors[0]?.[1])
        .not.toBe(filled!.pointColors[0]![1])
      expect((await chartData(page))!.pointColors[0]!.filter(Boolean)).toHaveLength(1)

      // a second series, picked as a whole: the chart, then the series
      await deselect(page)
      await clickColumn(page, 2, 0, 2)
      await pickShapeFill(page, 6)
      await expect.poll(async () => (await chartData(page))?.seriesColors[2]).toMatch(/^#/)
      const series = await chartData(page)
      expect(series!.seriesColors.slice(0, 2)).toEqual([undefined, undefined])
      expect(series!.pointColors[2]).toBeUndefined()

      expect(await clickMenu(app, ['Edit', 'Undo'])).toBe(true)
      await expect.poll(async () => (await chartData(page))?.seriesColors[2]).toBeUndefined()

      await page.evaluate(() => window.slidesApi.save())
      const zip = await JSZip.loadAsync(await readFile(deck.pptx))
      const xml = await zip.file('ppt/charts/chart1.xml')!.async('string')
      expect(xml.match(/<c:dPt>/g)).toHaveLength(1)
      expect(xml).toMatch(/<c:dPt><c:idx val="1"\/>/)
    } finally {
      await killDeck(deck)
    }
  })
  test(`a line is picked by its line and its points, Escape steps back out, and Shape Fill colours the series (${size.width} wide)`, async () => {
    test.setTimeout(180_000)
    const deck = await openDeck()
    const { app, page } = deck
    try {
      await app.evaluate(({ BrowserWindow }, bounds) => {
        for (const win of BrowserWindow.getAllWindows()) win.setBounds(bounds)
      }, size)
      expect(await clickMenu(app, ['Insert', 'Chart', 'Line'])).toBe(true)
      await expect.poll(async () => (await charts(page)).length).toBe(1)
      await deselect(page)

      // on the line between two points: the chart, the series, then the nearer point
      const onLine = (m: Mark) => 'tol' in m && m.row === 1 && m.pt === 2
      await clickMark(page, onLine, 1, 2, 3)
      // a point itself, of the series already picked
      await page.mouse.click(
        ...(await markPoint(page, (m) => 'px' in m && m.row === 1 && m.pt === 0)),
      )
      await expect.poll(() => picked(page)).toBe('1:0')
      // and a mark of another series picks that series
      await page.mouse.click(
        ...(await markPoint(page, (m) => 'px' in m && m.row === 0 && m.pt === 3)),
      )
      await expect.poll(() => picked(page)).toBe('0')
      await page.mouse.click(
        ...(await markPoint(page, (m) => 'px' in m && m.row === 0 && m.pt === 3)),
      )
      await expect.poll(() => picked(page)).toBe('0:3')

      // Escape: the point, the series, the chart, nothing
      await page.keyboard.press('Escape')
      await expect.poll(() => picked(page)).toBe('0')
      await page.keyboard.press('Escape')
      await expect.poll(() => picked(page)).toBeNull()
      await expect(chartTab(page)).toBeVisible()
      await page.keyboard.press('Escape')
      await expect(chartTab(page)).toHaveCount(0)

      // a fill goes to the whole line; one point of a line takes none
      await clickMark(page, onLine, 1, 2, 2)
      await pickShapeFill(page, 3)
      await expect.poll(async () => (await chartData(page))?.seriesColors[1]).toMatch(/^#/)
      const filled = await chartData(page)
      expect(filled!.seriesColors[0]).toBeUndefined()
      expect(filled!.pointColors.every((row) => !row?.some(Boolean))).toBe(true)
      // the pick follows the chart through the edit
      await expect.poll(() => picked(page)).toBe('1')
      await page.mouse.click(...(await markPoint(page, onLine)))
      await expect.poll(() => picked(page)).toBe('1:2')
      await expect(await shapeFillControl(page)).toBeDisabled()

      expect(await clickMenu(app, ['Edit', 'Undo'])).toBe(true)
      await expect.poll(async () => (await chartData(page))?.seriesColors[1]).toBeUndefined()
    } finally {
      await killDeck(deck)
    }
  })

  test(`a bubble is picked by its disc and filled on its own, in one undo step (${size.width} wide)`, async () => {
    test.setTimeout(180_000)
    const deck = await openDeck()
    const { app, page } = deck
    try {
      await app.evaluate(({ BrowserWindow }, bounds) => {
        for (const win of BrowserWindow.getAllWindows()) win.setBounds(bounds)
      }, size)
      await page.locator('.ribbon-tab-scroller .ribbon-tab', { hasText: /^Insert$/ }).click()
      await page
        .locator('.ribbon-body button:visible', { hasText: /^Chart$/ })
        .first()
        .click()
      const entry = page.locator('.rb-menu-wide button', { hasText: /^Bubble$/ }).first()
      await entry.scrollIntoViewIfNeeded()
      await entry.click()
      await expect.poll(async () => (await charts(page)).map((c) => c.kind)).toEqual(['bubble'])
      await deselect(page)

      const bubble = (m: Mark) => 'px' in m && m.row === 0 && m.pt === 1
      await clickMark(page, bubble, 0, 1, 3)
      await pickShapeFill(page, 3)
      await expect
        .poll(async () => (await chartData(page))?.pointColors[0]?.map((c) => !!c))
        .toEqual([false, true])
      const colour = (await chartData(page))!.pointColors[0]![1]!
      // drawn: the second bubble alone is in the new colour
      const drawn = await page.evaluate(async () => {
        const node = (await window.slidesApi.getRenderSlides())?.[0]?.nodes.find(
          (n) => n.type === 'chart',
        )
        return node?.type === 'chart' ? node.markers.map((m) => m.color) : []
      })
      expect(drawn[1]!.toLowerCase()).toBe(colour.toLowerCase())
      expect(drawn[0]).toBe(drawn[2])
      expect(drawn[0]!.toLowerCase()).not.toBe(colour.toLowerCase())
      await expect.poll(() => picked(page)).toBe('0:1')

      await page.evaluate(() => window.slidesApi.save())
      const xml = await (
        await JSZip.loadAsync(await readFile(deck.pptx))
      )
        .file('ppt/charts/chart1.xml')!
        .async('string')
      expect(xml.match(/<c:dPt>/g)).toHaveLength(1)
      expect(xml).toMatch(/<c:dPt><c:idx val="1"\/>/)

      expect(await clickMenu(app, ['Edit', 'Undo'])).toBe(true)
      await expect
        .poll(async () => (await chartData(page))?.pointColors.some((row) => row?.some(Boolean)))
        .toBe(false)
      expect(await clickMenu(app, ['Edit', 'Redo'])).toBe(true)
      await expect.poll(async () => (await chartData(page))?.pointColors[0]?.[1]).toBe(colour)
    } finally {
      await killDeck(deck)
    }
  })
}
