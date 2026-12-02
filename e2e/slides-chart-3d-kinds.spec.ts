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
 * The 3-D kinds of Insert > Chart: listed under PowerPoint's sub-headings, inserted as
 * their own plots as PowerPoint writes them, drawn on the 3-D stage (faces, not flat bars
 * or lines), and a file's own cone bars under a turned view are drawn and kept on save.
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
const CONE_CHART =
  `<?xml version="1.0"?><c:chartSpace ${C} ${A} ${R}><c:chart><c:autoTitleDeleted val="1"/>` +
  '<c:view3D><c:rotX val="30"/><c:rotY val="40"/><c:rAngAx val="0"/><c:perspective val="60"/></c:view3D>' +
  '<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="col"/><c:grouping val="standard"/><c:varyColors val="0"/>' +
  `<c:ser><c:idx val="0"/><c:order val="0"/><c:val>${num([4, 2, 3])}</c:val><c:shape val="cylinder"/></c:ser>` +
  `<c:ser><c:idx val="1"/><c:order val="1"/><c:val>${num([2, 4, 1])}</c:val></c:ser>` +
  '<c:gapWidth val="150"/><c:shape val="cone"/>' +
  '<c:axId val="1"/><c:axId val="2"/><c:axId val="3"/></c:bar3DChart>' +
  '<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:majorGridlines/><c:crossAx val="1"/></c:valAx>' +
  '<c:serAx><c:axId val="3"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:serAx>' +
  '</c:plotArea><c:plotVisOnly val="1"/></c:chart></c:chartSpace>'

// the same chart with a painted back wall, a thick floor, axis titles and labels inside the end
const WALLED_CHART = CONE_CHART.replace(
  '</c:view3D>',
  '</c:view3D><c:floor><c:thickness val="10"/><c:spPr><a:solidFill><a:srgbClr val="C9C9C9"/></a:solidFill></c:spPr></c:floor>' +
    '<c:backWall><c:thickness val="0"/><c:spPr><a:solidFill><a:srgbClr val="F2F2F2"/></a:solidFill></c:spPr></c:backWall>',
)
  .replace(
    '<c:gapWidth val="150"/>',
    '<c:dLbls><c:dLblPos val="inEnd"/><c:showVal val="1"/></c:dLbls><c:gapWidth val="150"/>',
  )
  .replace(
    '<c:axPos val="l"/>',
    '<c:axPos val="l"/><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>Units sold</a:t></a:r></a:p></c:rich></c:tx></c:title>',
  )

async function buildPptx(
  path: string,
  withConeChart: boolean,
  chartXml = CONE_CHART,
): Promise<void> {
  const frame = withConeChart
    ? '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Chart 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>' +
      '<p:xfrm><a:off x="914400" y="514350"/><a:ext cx="7315200" cy="4114800"/></p:xfrm>' +
      `<a:graphic><a:graphicData uri="${CHART_URI}"><c:chart ${C} r:id="rId1"/></a:graphicData></a:graphic></p:graphicFrame>`
    : ''
  const slide =
    `<?xml version="1.0"?><p:sld ${P} ${R} ${A}><p:cSld><p:spTree>` +
    `<p:nvGrpSpPr/><p:grpSpPr/>${frame}` +
    '</p:spTree></p:cSld></p:sld>'
  const zip = new JSZip()
  zip.file(
    '[Content_Types].xml',
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>' +
      '<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>' +
      (withConeChart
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
  zip.file('ppt/slides/slide1.xml', slide)
  if (withConeChart) {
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

async function openDeck(withConeChart = false, chartXml = CONE_CHART): Promise<Deck> {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-chart3d-'))
  const pptx = join(dir, 'deck.pptx')
  await buildPptx(pptx, withConeChart, chartXml)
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

interface Drawn {
  presetKind: string | undefined
  paths: number
  round: number
  bars: number
  polylines: number
  wedges: number
  inFrame: boolean
  sourceId: string
}

/** What each chart of the slide is drawn from */
const charts = (page: Page): Promise<Drawn[]> =>
  page.evaluate(async () => {
    const nodes = (await window.slidesApi.getRenderSlides())?.[0]?.nodes ?? []
    return nodes.flatMap((node) => {
      if (node.type !== 'chart') return []
      const points = (node.paths ?? []).flatMap((p) => {
        const n = (p.d.match(/-?\d+(\.\d+)?/g) ?? []).map(Number)
        return n.map((v, i) => (i % 2 ? v + (p.dy ?? 0) - node.box.h : v - node.box.w))
      })
      return [
        {
          presetKind: node.styleInfo?.presetKind as string | undefined,
          paths: node.paths?.length ?? 0,
          round: (node.paths ?? []).filter((p) => p.stroke && p.stroke === p.fill).length,
          bars: node.bars.length,
          polylines: node.polylines.length,
          wedges: node.wedges?.length ?? 0,
          inFrame: points.every((v) => v <= 1),
          sourceId: node.sourceId,
        },
      ]
    })
  })

const DATA = {
  categories: ['a', 'b', 'c'],
  series: [
    { name: 'East', values: [4, 2, 3] },
    { name: 'West', values: [2, 4, 1] },
  ],
}
// gallery entry, the plot it is saved as, and the entry it reads back as
const KINDS = [
  ['bar3D', '<c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/>'],
  ['bar3DStacked', '<c:bar3DChart><c:barDir val="col"/><c:grouping val="stacked"/>'],
  ['bar3DPercentStacked', '<c:bar3DChart><c:barDir val="col"/><c:grouping val="percentStacked"/>'],
  ['bar3DStandard', '<c:bar3DChart><c:barDir val="col"/><c:grouping val="standard"/>'],
  ['barH3D', '<c:bar3DChart><c:barDir val="bar"/><c:grouping val="clustered"/>'],
  ['barH3DStacked', '<c:bar3DChart><c:barDir val="bar"/><c:grouping val="stacked"/>'],
  ['barH3DPercentStacked', '<c:bar3DChart><c:barDir val="bar"/><c:grouping val="percentStacked"/>'],
  ['line3D', '<c:line3DChart><c:grouping val="standard"/>'],
  ['area3D', '<c:area3DChart><c:grouping val="standard"/>'],
  ['area3DStacked', '<c:area3DChart><c:grouping val="stacked"/>'],
  ['area3DPercentStacked', '<c:area3DChart><c:grouping val="percentStacked"/>'],
] as const

for (const size of [
  { width: 1100, height: 800 },
  { width: 1700, height: 1000 },
]) {
  test(`the chart gallery lists PowerPoint's 3-D kinds under their sub-headings, and 3-D Line inserts a ribbon chart (${size.width} wide)`, async () => {
    test.setTimeout(180_000)
    const deck = await openDeck()
    const { app, page } = deck
    try {
      await setSize(app, size)
      await page.locator('.ribbon-tab', { hasText: /^Insert$/ }).click()
      // on a narrow window the group is one button, and Chart sits in its dropdown
      const chart = page.locator('.ribbon-body button:visible', { hasText: /^Chart$/ }).first()
      const folded = page.locator(
        '.ribbon-body [data-rbgroup="insertIllustrations"] > .ribbon-group-items > .rb-drop-wrap > button.rb-big',
      )
      if (!(await chart.isVisible())) await folded.click()
      await chart.click()
      const gallery = page.locator('.rb-menu-wide')
      await expect(gallery).toBeVisible()
      const listed = await gallery.evaluate((el) =>
        [...el.children].map((child) =>
          child.classList.contains('rb-menu-subhead')
            ? `# ${child.textContent}`
            : child.classList.contains('rb-menu-cat')
              ? `## ${child.textContent}`
              : (child.textContent ?? ''),
        ),
      )
      const under = (heading: string) => {
        const from = listed.indexOf(`# ${heading}`)
        expect(from, heading).toBeGreaterThanOrEqual(0)
        const rest = listed.slice(from + 1)
        const end = rest.findIndex((entry) => entry.startsWith('#'))
        return end < 0 ? rest : rest.slice(0, end)
      }
      expect(under('3-D Column')).toEqual([
        '3-D Clustered Column',
        '3-D Stacked Column',
        '3-D 100% Stacked Column',
        '3-D Column',
      ])
      expect(under('3-D Bar')).toEqual([
        '3-D Clustered Bar',
        '3-D Stacked Bar',
        '3-D 100% Stacked Bar',
      ])
      expect(under('3-D Line')).toEqual(['3-D Line'])
      expect(under('3-D Area')).toEqual(['3-D Area', '3-D Stacked Area', '3-D 100% Stacked Area'])
      expect(under('Bubble')).toEqual(['Bubble', '3-D Bubble'])
      // PowerPoint's order: each 3-D group follows its 2-D one
      const at = (heading: string) => listed.indexOf(`# ${heading}`)
      expect(at('2-D Column')).toBeLessThan(at('3-D Column'))
      expect(at('3-D Column')).toBeLessThan(at('2-D Bar'))
      expect(at('2-D Bar')).toBeLessThan(at('3-D Bar'))
      expect(at('2-D Line')).toBeLessThan(at('3-D Line'))
      expect(at('3-D Line')).toBeLessThan(at('2-D Area'))
      expect(at('2-D Area')).toBeLessThan(at('3-D Area'))

      const entry = gallery.locator('button', { hasText: /^3-D Line$/ })
      await entry.scrollIntoViewIfNeeded()
      await entry.click()
      await expect
        .poll(async () => (await charts(page)).map((c) => c.presetKind))
        .toEqual(['line3D'])
      const [line] = await charts(page)
      // ribbons are faces: nothing is left to the flat line pipeline
      expect(line!.polylines).toBe(0)
      expect(line!.paths).toBeGreaterThan(0)
      expect(line!.inFrame).toBe(true)
      await page.screenshot({
        path: `e2e/artifacts/screenshots/slides-chart-3d-line-${size.width}.png`,
      })
    } finally {
      await killDeck(deck)
    }
  })
}

test('every 3-D kind is saved as its own plot, read back as itself and drawn on the stage; Change Chart Type moves between them', async () => {
  test.setTimeout(240_000)
  const deck = await openDeck()
  const { page } = deck
  try {
    for (const [kind] of KINDS)
      await page.evaluate((op) => window.slidesApi.addChart(op), {
        ...DATA,
        kind,
        slideIndex: 0,
        xPx: 40,
        yPx: 40,
        wPx: 400,
        hPx: 240,
        fitWidthPx: 960,
      })
    await page.evaluate(() => window.slidesApi.save())
    const zip = await JSZip.loadAsync(await readFile(deck.pptx))
    for (const [index, [kind, plot]] of KINDS.entries()) {
      const xml = await zip.file(`ppt/charts/chart${index + 1}.xml`)!.async('string')
      expect(xml, kind).toContain(plot)
      expect(xml, kind).toContain('<c:view3D><c:rotX val="15"/><c:rotY val="20"/>')
      expect(xml, kind).toContain('<c:backWall><c:thickness val="0"/>')
      // PowerPoint writes no perspective for a new chart
      expect(xml, kind).not.toContain('<c:perspective')
    }
    const drawn = await charts(page)
    expect(drawn.map((c) => c.presetKind)).toEqual(KINDS.map(([kind]) => kind))
    for (const c of drawn) {
      expect(c.paths, c.presetKind).toBeGreaterThan(0)
      expect(c.bars, c.presetKind).toBe(0)
      expect(c.polylines, c.presetKind).toBe(0)
      expect(c.inFrame, c.presetKind).toBe(true)
    }

    // a stacked 3-D column becomes a 3-D bar and stays 3-D; a data edit keeps it one
    const stacked = drawn[1]!
    await page.evaluate((op) => window.slidesApi.editChart(op), {
      slideIndex: 0,
      sourceId: stacked.sourceId,
      kind: 'barH3DStacked' as const,
    })
    await expect.poll(async () => (await charts(page))[1]?.presetKind).toBe('barH3DStacked')
    const moved = (await charts(page))[1]!
    await page.evaluate((op) => window.slidesApi.editChart(op), {
      slideIndex: 0,
      sourceId: moved.sourceId,
      title: 'Stacked',
    })
    await expect.poll(async () => (await charts(page))[1]?.presetKind).toBe('barH3DStacked')
    // and back to a flat chart: the 3-D view goes with it
    const again = (await charts(page))[1]!
    await page.evaluate((op) => window.slidesApi.editChart(op), {
      slideIndex: 0,
      sourceId: again.sourceId,
      kind: 'barStacked' as const,
    })
    await expect.poll(async () => (await charts(page))[1]?.presetKind).toBe('barStacked')
    expect((await charts(page))[1]!.bars).toBeGreaterThan(0)
    await page.evaluate(() => window.slidesApi.save())
    const flat = await (
      await JSZip.loadAsync(await readFile(deck.pptx))
    )
      .file('ppt/charts/chart2.xml')!
      .async('string')
    expect(flat).not.toContain('view3D')
    expect(flat).toContain('<c:barChart>')
  } finally {
    await killDeck(deck)
  }
})

test("a file's cone and cylinder bars under a turned view are drawn as round solids, and its chart part is kept on save", async () => {
  test.setTimeout(180_000)
  const deck = await openDeck(true)
  const { page } = deck
  try {
    await expect.poll(async () => (await charts(page)).length).toBe(1)
    const [cone] = await charts(page)
    expect(cone!.presetKind).toBe('bar3DStandard')
    expect(cone!.bars).toBe(0)
    // the round sides of three cones and three cylinders
    expect(cone!.round).toBeGreaterThan(30)
    expect(cone!.inFrame).toBe(true)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-chart-3d-cones.png' })

    // a 3-D pie beside it is a solid seen through its view: faces, no flat wedges
    await page.evaluate((op) => window.slidesApi.addChart(op), {
      kind: 'pie3D' as const,
      categories: ['a', 'b', 'c'],
      series: [{ name: 'Sales', values: [5, 3, 2] }],
      slideIndex: 0,
      xPx: 520,
      yPx: 40,
      wPx: 400,
      hPx: 240,
      fitWidthPx: 960,
    })
    await expect.poll(async () => (await charts(page)).length).toBe(2)
    const pie = (await charts(page))[1]!
    expect(pie.wedges).toBe(0)
    expect(pie.paths).toBeGreaterThan(3)

    // a 3-D bubble chart is spheres: several discs to a bubble, and no 3-D view
    await page.evaluate((op) => window.slidesApi.addChart(op), {
      kind: 'bubble3D' as const,
      categories: ['0.7', '1.8', '2.6'],
      series: [
        { name: 'Y', values: [2.7, 3.2, 0.8] },
        { name: 'Size', values: [10, 4, 8] },
      ],
      slideIndex: 0,
      xPx: 520,
      yPx: 280,
      wPx: 400,
      hPx: 240,
      fitWidthPx: 960,
    })
    await expect
      .poll(async () => (await charts(page)).map((c) => c.presetKind))
      .toEqual(['bar3DStandard', 'pie3D', 'bubble3D'])
    const markers = await page.evaluate(async () => {
      const nodes = (await window.slidesApi.getRenderSlides())?.[0]?.nodes ?? []
      const chart = nodes.filter((node) => node.type === 'chart')[2]
      return chart?.type === 'chart' ? chart.markers.length : 0
    })
    expect(markers).toBeGreaterThan(3 * 8)

    await page.evaluate(() => window.slidesApi.save())
    const zip = await JSZip.loadAsync(await readFile(deck.pptx))
    expect(await zip.file('ppt/charts/chart1.xml')!.async('string')).toBe(CONE_CHART)
    const bubble = await zip.file('ppt/charts/chart3.xml')!.async('string')
    expect(bubble).toContain('<c:bubble3D val="1"/></c:ser>')
    expect(bubble).not.toContain('view3D')
  } finally {
    await killDeck(deck)
  }
})

test("a new 3-D Area takes PowerPoint's sample and stands on the stage; a file's painted walls, thick floor, axis title and label position are drawn", async () => {
  test.setTimeout(180_000)
  const deck = await openDeck(true, WALLED_CHART)
  const { page } = deck
  try {
    await expect.poll(async () => (await charts(page)).length).toBe(1)
    const walled = await page.evaluate(async () => {
      const nodes = (await window.slidesApi.getRenderSlides())?.[0]?.nodes ?? []
      const chart = nodes.find((node) => node.type === 'chart')
      if (chart?.type !== 'chart') return null
      return {
        fills: (chart.paths ?? []).slice(0, 2).map((p) => p.fill),
        gridLines: chart.gridLines.length,
        strokedLines: (chart.paths ?? []).filter((p) => p.fill === 'transparent').length,
        title: chart.labels.find((l) => l.text === 'Units sold')?.rotationDeg,
        values: chart.labels.filter((l) => /^[1-4]$/.test(l.text)).length,
      }
    })
    // the back wall and the floor are painted first, and the gridlines lie over them
    expect(walled!.fills).toEqual(['#F2F2F2', '#C9C9C9'])
    expect(walled!.gridLines).toBe(0)
    expect(walled!.strokedLines).toBeGreaterThan(0)
    expect(walled!.title).toBe(-90)
    expect(walled!.values).toBeGreaterThanOrEqual(6)

    // Insert > Chart > 3-D Area from the gallery
    await page.locator('.ribbon-tab', { hasText: /^Insert$/ }).click()
    const chart = page.locator('.ribbon-body button:visible', { hasText: /^Chart$/ }).first()
    const folded = page.locator(
      '.ribbon-body [data-rbgroup="insertIllustrations"] > .ribbon-group-items > .rb-drop-wrap > button.rb-big',
    )
    if (!(await chart.isVisible())) await folded.click()
    await chart.click()
    const entry = page.locator('.rb-menu-wide button', { hasText: /^3-D Area$/ })
    await entry.scrollIntoViewIfNeeded()
    await entry.click()
    await expect
      .poll(async () => (await charts(page)).map((c) => c.presetKind))
      .toEqual(['bar3DStandard', 'area3D'])
    const area = (await charts(page))[1]!
    // two slabs of faces, nothing left to the flat pipeline
    expect(area.paths).toBeGreaterThanOrEqual(8)
    expect(area.polylines).toBe(0)
    expect(area.inFrame).toBe(true)
    await page.screenshot({ path: 'e2e/artifacts/screenshots/slides-chart-3d-area-walls.png' })
    await page.evaluate(() => window.slidesApi.save())
    const xml = await (
      await JSZip.loadAsync(await readFile(deck.pptx))
    )
      .file('ppt/charts/chart2.xml')!
      .async('string')
    expect(xml).toContain('<c:area3DChart><c:grouping val="standard"/>')
    expect(xml).toContain('<c:v>1/5/2002</c:v>')
    expect(xml).toContain('<c:v>1/9/2002</c:v>')
    expect(xml.match(/<c:ser>/g)).toHaveLength(2)
    expect(xml).toContain('<c:v>32</c:v>')
  } finally {
    await killDeck(deck)
  }
})
