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
 * 3-D charts: the column shape of a series is chosen in the Format pane (Series Options >
 * Column shape) and saved on that series; a file whose plot area holds two 3-D chart types
 * is drawn on one stage; a gradient series, a data table and crowded category names are
 * drawn on the stage.
 */

const R = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const P = 'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
const C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const OFFICE_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const CHART_URI = 'http://schemas.openxmlformats.org/drawingml/2006/chart'

const num = (values: number[]) =>
  `<c:numRef><c:f>Sheet1!$B$2:$B$${values.length + 1}</c:f><c:numCache><c:formatCode>General</c:formatCode>` +
  `<c:ptCount val="${values.length}"/>` +
  values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('') +
  '</c:numCache></c:numRef>'
const ser = (idx: number, values: number[], spPr = '') =>
  `<c:ser><c:idx val="${idx}"/><c:order val="${idx}"/>${spPr}<c:val>${num(values)}</c:val></c:ser>`
const GRADIENT =
  '<c:spPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>' +
  '<a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></c:spPr>'
// 3-D columns, one of them filled with a gradient, and a 3-D line in the same plot area
const MIXED_CHART =
  `<?xml version="1.0"?><c:chartSpace ${C} ${A} ${R}><c:chart><c:autoTitleDeleted val="1"/>` +
  '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="1"/></c:view3D>' +
  '<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>' +
  ser(0, [4, 2, 3], GRADIENT) +
  ser(1, [2, 4, 1]) +
  '<c:gapWidth val="150"/><c:shape val="box"/>' +
  '<c:axId val="1"/><c:axId val="2"/><c:axId val="0"/></c:bar3DChart>' +
  '<c:line3DChart><c:grouping val="standard"/><c:varyColors val="0"/>' +
  ser(2, [3, 3, 5]) +
  '<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:line3DChart>' +
  '<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx>' +
  '<c:serAx><c:axId val="3"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:serAx>' +
  '</c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>'

async function buildPptx(path: string, chartXml?: string): Promise<void> {
  const frame = chartXml
    ? '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Chart 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
      '<p:xfrm><a:off x="914400" y="514350"/><a:ext cx="7315200" cy="4114800"/></p:xfrm>' +
      `<a:graphic><a:graphicData uri="${CHART_URI}"><c:chart ${C} r:id="rId1"/></a:graphicData></a:graphic></p:graphicFrame>`
    : ''
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
      (chartXml
        ? '<Override PartName="/ppt/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>'
        : '') +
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
      `<p:nvGrpSpPr/><p:grpSpPr/>${frame}</p:spTree></p:cSld></p:sld>`,
  )
  if (chartXml) {
    zip.file(
      'ppt/slides/_rels/slide1.xml.rels',
      `<?xml version="1.0"?><Relationships xmlns="${RELS}">` +
        `<Relationship Id="rId1" Type="${OFFICE_DOC}/chart" Target="../charts/chart1.xml"/>` +
        '</Relationships>',
    )
    zip.file('ppt/charts/chart1.xml', chartXml)
  }
  await writeFile(path, await zip.generateAsync({ type: 'nodebuffer' }))
}

interface Deck {
  app: ElectronApplication
  page: Page
  dir: string
  pptx: string
}

async function openDeck(chartXml?: string): Promise<Deck> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-chart3d-shapes-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx, chartXml)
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

const setSize = (app: ElectronApplication, size: { width: number; height: number }) =>
  app.evaluate(({ BrowserWindow }, bounds) => {
    for (const win of BrowserWindow.getAllWindows()) win.setBounds(bounds)
  }, size)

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

/** What the charts of the slide are drawn from */
const charts = (page: Page) =>
  page.evaluate(async () => {
    const slide = (await window.slidesApi.getRenderSlides())?.[0]
    return (slide?.nodes ?? []).flatMap((node) => {
      if (node.type !== 'chart') return []
      const paths = node.paths ?? []
      const ys = paths.flatMap((p) =>
        (p.d.match(/-?\d+(\.\d+)?/g) ?? []).map(Number).filter((_, i) => i % 2 === 1),
      )
      return [
        {
          sourceId: node.sourceId,
          presetKind: node.styleInfo?.presetKind as string | undefined,
          paths: paths.length,
          colours: new Set(paths.map((p) => p.fill)).size,
          // round sides and gradient bands close their seams with a hairline of their own colour
          seamed: paths.filter((p) => p.stroke && p.stroke === p.fill).length,
          bars: node.bars.length,
          polylines: node.polylines.length,
          rows: [...new Set((node.picks ?? []).map((m) => m.row))].sort(),
          picks: (node.picks ?? []).flatMap((m) =>
            'poly' in m ? [{ row: m.row, pt: m.pt, poly: m.poly }] : [],
          ),
          stageBottom: Math.max(0, ...ys),
          labels: node.labels.map((l) => ({ text: l.text, x: l.x, y: l.y })),
          box: node.box,
          slideW: slide!.widthPx,
          slideH: slide!.heightPx,
        },
      ]
    })
  })

const chartPart = async (pptx: string, n = 1): Promise<string> =>
  (await JSZip.loadAsync(await readFile(pptx))).file(`ppt/charts/chart${n}.xml`)!.async('string')

/** the screen position of the middle of a column of the first chart */
async function columnPoint(page: Page, row: number, pt: number): Promise<[number, number]> {
  const [chart] = await charts(page)
  const mark = chart!.picks.find((m) => m.row === row && m.pt === pt)
  if (!mark) throw new Error('no such column')
  const xs = mark.poly.filter((_, i) => i % 2 === 0)
  const ys = mark.poly.filter((_, i) => i % 2 === 1)
  const mx = (Math.min(...xs) + Math.max(...xs)) / 2
  const my = (Math.min(...ys) + Math.max(...ys)) / 2
  const stage = (await page.locator('.stage-rel').first().boundingBox())!
  return [
    stage.x + ((chart!.box.x + mx) / chart!.slideW) * stage.width,
    stage.y + ((chart!.box.y + my) / chart!.slideH) * stage.height,
  ]
}

const picked = (page: Page) => page.locator('.stage-rel').first().getAttribute('data-chart-pick')

const DATA = {
  categories: ['a', 'b', 'c'],
  series: [
    { name: 'East', values: [4, 2, 3] },
    { name: 'West', values: [2, 4, 1] },
  ],
}
const PLACE = { slideIndex: 0, xPx: 120, yPx: 60, wPx: 640, hPx: 400, fitWidthPx: 960 }

for (const size of [
  { width: 1100, height: 800 },
  { width: 1700, height: 1000 },
]) {
  test(`Series Options > Column shape turns one series of a 3-D column chart into cylinders and is saved on that series (${size.width} wide)`, async () => {
    test.setTimeout(180_000)
    const deck = await openDeck()
    const { app, page } = deck
    try {
      await setSize(app, size)
      // from the gallery, so the canvas shows the chart
      await page.locator('.ribbon-tab', { hasText: /^Insert$/ }).click()
      const chartButton = page
        .locator('.ribbon-body button:visible', { hasText: /^Chart$/ })
        .first()
      // on a narrow window the group is one button, and Chart sits in its dropdown
      if (!(await chartButton.isVisible()))
        await page
          .locator(
            '.ribbon-body [data-rbgroup="insertIllustrations"] > .ribbon-group-items > .rb-drop-wrap > button.rb-big',
          )
          .click()
      await chartButton.click()
      const entry = page.locator('.rb-menu-wide button', { hasText: /^3-D Clustered Column$/ })
      await entry.scrollIntoViewIfNeeded()
      await entry.click()
      await expect.poll(async () => (await charts(page))[0]?.presetKind).toBe('bar3D')
      expect((await charts(page))[0]!.seamed).toBe(0)

      // the chart, then the second series
      const stage = (await page.locator('.stage-rel').first().boundingBox())!
      await page.mouse.click(stage.x + 4, stage.y + 4)
      await expect(page.locator('.ribbon-tab-context', { hasText: /^Chart Design$/ })).toHaveCount(
        0,
      )
      await page.mouse.click(...(await columnPoint(page, 1, 1)))
      await expect(page.locator('.ribbon-tab-context', { hasText: /^Chart Design$/ })).toBeVisible()
      await page.mouse.click(...(await columnPoint(page, 1, 1)))
      await expect.poll(() => picked(page)).toBe('1')

      expect(await clickMenu(app, ['Format', 'Format Object…'])).toBe(true)
      const pane = page.locator('.format-pane')
      await expect(pane).toBeVisible()
      await pane.locator('.fp-subtabs button', { hasText: 'Size & Properties' }).click()
      await expect(pane.getByText('Series Options')).toBeVisible()
      // only the picked series is listed, with PowerPoint's six shapes in its order
      await expect(pane.locator('[data-testid^="fp-column-shape-"]')).toHaveCount(1)
      const shapes = pane.locator('[data-testid="fp-column-shape-1"]')
      expect(await shapes.locator('.fp-radio span').allTextContents()).toEqual([
        'Box',
        'Full Pyramid',
        'Partial Pyramid',
        'Cylinder',
        'Full Cone',
        'Partial Cone',
      ])
      await expect(shapes.getByRole('radio', { name: 'Box' })).toBeChecked()
      await shapes.getByRole('radio', { name: 'Cylinder' }).click()

      await expect.poll(async () => (await charts(page))[0]?.seamed ?? 0).toBeGreaterThan(20)
      // the round side runs through many tones, where two boxes and a cap show seven
      expect((await charts(page))[0]!.colours).toBeGreaterThan(20)
      // the series stays picked and the pane shows its new shape
      await expect.poll(() => picked(page)).toBe('1')
      await expect(
        pane.locator('[data-testid="fp-column-shape-1"]').getByRole('radio', { name: 'Cylinder' }),
      ).toBeChecked()
      await page.screenshot({
        path: `e2e/artifacts/screenshots/slides-chart-3d-column-shape-${size.width}.png`,
      })

      await page.evaluate(() => window.slidesApi.save())
      const xml = await chartPart(deck.pptx)
      expect(xml.match(/<c:shape val="cylinder"\/>/g)).toHaveLength(1)
      const second = xml.slice(xml.indexOf('<c:idx val="1"/>'))
      expect(second.indexOf('<c:shape val="cylinder"/>')).toBeLessThan(second.indexOf('</c:ser>'))
      expect(xml).toContain('<c:gapWidth val="150"/><c:shape val="box"/>')

      // one step back: boxes again
      expect(await clickMenu(app, ['Edit', 'Undo'])).toBe(true)
      await expect.poll(async () => (await charts(page))[0]?.seamed).toBe(0)
      await page.evaluate(() => window.slidesApi.save())
      expect(await chartPart(deck.pptx)).not.toContain('cylinder')
    } finally {
      await killDeck(deck)
    }
  })
}

test('a flat column chart has no Series Options in the pane', async () => {
  test.setTimeout(120_000)
  const deck = await openDeck()
  const { app, page } = deck
  try {
    expect(await clickMenu(app, ['Insert', 'Chart', 'Column'])).toBe(true)
    await expect.poll(async () => (await charts(page))[0]?.presetKind).toBe('bar')
    const [chart] = await charts(page)
    const stage = (await page.locator('.stage-rel').first().boundingBox())!
    await page.mouse.click(stage.x + 4, stage.y + 4)
    await expect(page.locator('.ribbon-tab-context', { hasText: /^Chart Design$/ })).toHaveCount(0)
    await page.mouse.click(
      stage.x + ((chart!.box.x + 6) / chart!.slideW) * stage.width,
      stage.y + ((chart!.box.y + 6) / chart!.slideH) * stage.height,
    )
    await expect(page.locator('.ribbon-tab-context', { hasText: /^Chart Design$/ })).toBeVisible()
    expect(await clickMenu(app, ['Format', 'Format Object…'])).toBe(true)
    const pane = page.locator('.format-pane')
    await expect(pane).toBeVisible()
    await pane.locator('.fp-subtabs button', { hasText: 'Size & Properties' }).click()
    await expect(pane.locator('.fp-body')).toBeVisible()
    await expect(pane.getByText('Series Options')).toHaveCount(0)
  } finally {
    await killDeck(deck)
  }
})

test("a file's 3-D columns and 3-D line stand on one stage, a gradient series is painted in bands, and the part is kept on save", async () => {
  test.setTimeout(180_000)
  const deck = await openDeck(MIXED_CHART)
  const { page } = deck
  try {
    await expect.poll(async () => (await charts(page)).length).toBe(1)
    const [mixed] = await charts(page)
    // both types are faces on the stage: nothing is left to the flat pipeline
    expect(mixed!.bars).toBe(0)
    expect(mixed!.polylines).toBe(0)
    expect(mixed!.rows).toEqual([0, 1, 2])
    // the gradient columns: many colours between the two stops, in seamed bands
    expect(mixed!.colours).toBeGreaterThan(20)
    expect(mixed!.seamed).toBeGreaterThan(40)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-chart-3d-mixed.png' })
    await page.evaluate(() => window.slidesApi.save())
    expect(await chartPart(deck.pptx)).toBe(MIXED_CHART)
  } finally {
    await killDeck(deck)
  }
})

test('a data table is written for a 3-D column chart and drawn under its stage; crowded category names are thinned', async () => {
  test.setTimeout(180_000)
  const deck = await openDeck()
  const { page } = deck
  try {
    await page.evaluate((op) => window.slidesApi.addChart(op), { ...DATA, ...PLACE, kind: 'bar3D' })
    await expect.poll(async () => (await charts(page)).length).toBe(1)
    const before = (await charts(page))[0]!
    await page.evaluate((op) => window.slidesApi.editChart(op), {
      slideIndex: 0,
      sourceId: before.sourceId,
      dataTable: true,
      legendPos: 'none' as const,
    })
    await expect
      .poll(async () => {
        const [c] = await charts(page)
        return c!.labels.filter((l) => l.y > c!.stageBottom && /^(East|West)$/.test(l.text)).length
      })
      .toBe(2)
    const tabled = (await charts(page))[0]!
    expect(tabled.presetKind).toBe('bar3D')
    expect(tabled.stageBottom).toBeLessThan(before.stageBottom)
    // every value has its cell under the stage
    const header = tabled.labels.find((l) => l.text === 'a')!
    const cells = tabled.labels.filter((l) => l.y > header.y && /^\d$/.test(l.text))
    expect(cells.map((l) => l.text).sort()).toEqual(['1', '2', '2', '3', '4', '4'])
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-chart-3d-data-table.png' })
    await page.evaluate(() => window.slidesApi.save())
    expect(await chartPart(deck.pptx)).toMatch(/<\/c:valAx><c:dTable>/)

    // twenty long names in a small frame: every n-th is drawn, evenly spaced
    const names = Array.from({ length: 20 }, (_, i) => `Region number ${i + 1} of twenty`)
    await page.evaluate((op) => window.slidesApi.addChart(op), {
      ...PLACE,
      xPx: 40,
      yPx: 300,
      wPx: 260,
      hPx: 200,
      kind: 'bar3D',
      categories: names,
      series: [{ name: 'East', values: names.map((_, i) => 1 + (i % 5)) }],
    })
    await expect.poll(async () => (await charts(page)).length).toBe(2)
    const crowded = (await charts(page))[1]!
    const drawn = crowded.labels.filter((l) => /^Region/.test(l.text))
    expect(drawn.length).toBeGreaterThan(1)
    expect(drawn.length).toBeLessThan(20)
    const steps = drawn.slice(1).map((l, i) => l.x - drawn[i]!.x)
    for (const step of steps) expect(Math.abs(step - steps[0]!)).toBeLessThan(0.5)
  } finally {
    await killDeck(deck)
  }
})
