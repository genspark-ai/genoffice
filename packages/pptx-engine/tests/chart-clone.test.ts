import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { validatePptx, xmllintAvailable } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import {
  addChart,
  copyElementData,
  createBlankPptx,
  deleteElement,
  duplicateSlide,
  insertBlankSlide,
  openPptx,
  pasteElements,
  editChartElement,
  savePptx,
  type NewChartOptions,
  type OpenedPptx,
} from '../src/index'
import type { ChartElement } from '../src/types'
import { relsPathFor, resolveTarget } from '../src/zip'

const schemaGate = xmllintAvailable() || !!process.env.CI
const OFF = { x: 914400, y: 914400, cx: 4000000, cy: 3000000 }
const Q1_DATA: Pick<NewChartOptions, 'title' | 'categories' | 'series'> = {
  title: 'Q1 Sales',
  categories: ['Jan', 'Feb'],
  series: [{ name: 'North', values: [10, 20] }],
}

const slideChartTarget = (opened: OpenedPptx, slideIndex: number, elementIndex = 0): string => {
  const slide = opened.deck.slides[slideIndex]!
  const el = slide.elements.filter((e): e is ChartElement => e.type === 'chart')[elementIndex]!
  const rId = /r:id=["']([^"']+)["']/.exec(el.anchor.originalXml)![1]!
  const rel = opened.archive.readRels(slide.path).get(rId)!
  return resolveTarget(slide.path, rel.target)
}

const chartWorkbookTarget = (opened: OpenedPptx, chartPath: string): string => {
  const xml = opened.archive.readText(chartPath)!
  const rId = /<cx?:externalData\b[^>]*\br:id="([^"]+)"/.exec(xml)![1]!
  const rel = opened.archive.readRels(chartPath).get(rId)!
  return resolveTarget(chartPath, rel.target)
}

async function sheetCells(bytes: Uint8Array): Promise<Record<string, string | number>> {
  const zip = await JSZip.loadAsync(bytes)
  const sst =
    (await zip.file('xl/sharedStrings.xml')!.async('string')).match(
      /<si><t[^>]*>[^<]*<\/t><\/si>/g,
    ) ?? []
  const strings = sst.map((si) => /<t[^>]*>([^<]*)</.exec(si)![1]!.replace(/&amp;/g, '&'))
  const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
  const cells: Record<string, string | number> = {}
  for (const [, ref, type, v] of sheet.matchAll(
    /<c r="([A-Z]+\d+)"( t="s")?><v>([^<]*)<\/v><\/c>/g,
  )) {
    cells[ref!] = type ? strings[Number(v)]! : Number(v)
  }
  return cells
}

const chartsOn = (opened: OpenedPptx, slideIndex: number): ChartElement[] =>
  opened.deck.slides[slideIndex]!.elements.filter((e): e is ChartElement => e.type === 'chart')

const seriesData = (chart: ChartElement) =>
  chart.chart.series.map((s) => ({ name: s.name, values: s.values }))

describe('chart part isolation across duplicate, paste, and shared edits', () => {
  it('duplicateSlide clones classic chart XML and embedded workbook so editing the copy leaves the original intact', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'bar', ...Q1_DATA, offset: OFF })
    expect(duplicateSlide(opened, 0)).not.toBeNull()

    const path0 = slideChartTarget(opened, 0)
    const path1 = slideChartTarget(opened, 1)
    expect(path1).not.toBe(path0)

    const wb0 = chartWorkbookTarget(opened, path0)
    const wb1 = chartWorkbookTarget(opened, path1)
    expect(wb1).not.toBe(wb0)

    const ct = opened.archive.readText('[Content_Types].xml')!
    expect(ct).toContain(`PartName="/${path0}"`)
    expect(ct).toContain(`PartName="/${path1}"`)

    const copyChart = chartsOn(opened, 1)[0]!
    expect(
      editChartElement(opened, 1, copyChart.id, {
        title: 'Q2 Sales',
        series: [{ name: 'South', values: [99, 88] }],
      }),
    ).toBe(true)

    const saved = await savePptx(opened)
    const reopened = await openPptx(saved)
    const origAfter = chartsOn(reopened, 0)[0]!
    const copyAfter = chartsOn(reopened, 1)[0]!
    expect(origAfter.chart.title).toBe('Q1 Sales')
    expect(seriesData(origAfter)).toEqual([{ name: 'North', values: [10, 20] }])
    expect(copyAfter.chart.title).toBe('Q2 Sales')
    expect(seriesData(copyAfter)).toEqual([{ name: 'South', values: [99, 88] }])

    const origWbAfter = await sheetCells(
      reopened.archive.entries.get(chartWorkbookTarget(reopened, slideChartTarget(reopened, 0)))!,
    )
    const copyWbAfter = await sheetCells(
      reopened.archive.entries.get(chartWorkbookTarget(reopened, slideChartTarget(reopened, 1)))!,
    )
    expect(origWbAfter.B1).toBe('North')
    expect([origWbAfter.B2, origWbAfter.B3]).toEqual([10, 20])
    expect(copyWbAfter.B1).toBe('South')
    expect([copyWbAfter.B2, copyWbAfter.B3]).toEqual([99, 88])
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])
  })

  it('duplicateSlide clones ChartEx parts (chartEx, styleEx, colorsEx, workbook) independently', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, {
      kind: 'waterfall',
      title: 'Revenue Bridge',
      categories: ['Start', 'Delta'],
      series: [{ name: 'Amount', values: [100, 40] }],
      offset: OFF,
    })
    expect(duplicateSlide(opened, 0)).not.toBeNull()

    const path0 = slideChartTarget(opened, 0)
    const path1 = slideChartTarget(opened, 1)
    expect(path0).toMatch(/^ppt\/charts\/chartEx\d+\.xml$/)
    expect(path1).toMatch(/^ppt\/charts\/chartEx\d+\.xml$/)
    expect(path1).not.toBe(path0)

    const deps = (p: string) =>
      [...opened.archive.readRels(p).values()].map((r) => resolveTarget(p, r.target)).sort()
    const deps0 = deps(path0)
    const deps1 = deps(path1)
    expect(deps0).toHaveLength(3)
    expect(deps1).toHaveLength(3)
    for (const d of deps1) expect(deps0).not.toContain(d)

    const copyChart = chartsOn(opened, 1)[0]!
    expect(
      editChartElement(opened, 1, copyChart.id, {
        title: 'Cost Bridge',
        series: [{ name: 'Spend', values: [12, 34] }],
      }),
    ).toBe(true)

    const reopened = await openPptx(await savePptx(opened))
    expect(chartsOn(reopened, 0)[0]!.chart.title).toBe('Revenue Bridge')
    expect(chartsOn(reopened, 0)[0]!.chart.series[0]!.values).toEqual([100, 40])
    expect(chartsOn(reopened, 1)[0]!.chart.title).toBe('Cost Bridge')
    expect(chartsOn(reopened, 1)[0]!.chart.series[0]!.values).toEqual([12, 34])
  })

  it('same-deck copy/paste allocates independent chart parts and preserves the original after edits and deletes', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'bar', ...Q1_DATA, offset: OFF })
    insertBlankSlide(opened, 0)

    const copied = copyElementData(opened, opened.deck.slides[0]!, chartsOn(opened, 0)[0]!)
    const pastedSame = pasteElements(opened, 0, [copied], { dx: 100000, dy: 100000 })!
    const pastedOther = pasteElements(opened, 1, [copied], { dx: 100000, dy: 100000 })!

    const targetOrig = slideChartTarget(opened, 0, 0)
    const targetSame = slideChartTarget(opened, 0, 1)
    const targetOther = slideChartTarget(opened, 1, 0)
    expect(new Set([targetOrig, targetSame, targetOther]).size).toBe(3)
    expect(
      new Set([
        chartWorkbookTarget(opened, targetOrig),
        chartWorkbookTarget(opened, targetSame),
        chartWorkbookTarget(opened, targetOther),
      ]).size,
    ).toBe(3)

    expect(
      editChartElement(opened, 0, pastedSame.elementIds[0]!, {
        title: 'Pasted Edit',
        series: [{ name: 'West', values: [77, 66] }],
      }),
    ).toBe(true)
    expect(deleteElement(opened, opened.deck.slides[1]!, pastedOther.elementIds[0]!)).toBe(true)

    const saved = await savePptx(opened)
    const reopened = await openPptx(saved)
    const [origAfter, editedCopy] = chartsOn(reopened, 0)
    expect(origAfter!.chart.title).toBe('Q1 Sales')
    expect(seriesData(origAfter!)).toEqual([{ name: 'North', values: [10, 20] }])
    expect(editedCopy!.chart.title).toBe('Pasted Edit')
    expect(seriesData(editedCopy!)).toEqual([{ name: 'West', values: [77, 66] }])

    const origWb = await sheetCells(
      reopened.archive.entries.get(
        chartWorkbookTarget(reopened, slideChartTarget(reopened, 0, 0)),
      )!,
    )
    expect(origWb.B1).toBe('North')
    expect([origWb.B2, origWb.B3]).toEqual([10, 20])
    if (schemaGate) expect(await validatePptx(saved)).toEqual([])
  })

  it('cross-deck pasting the same chart item twice gives each copy its own chart part', async () => {
    const src = await openPptx(await createBlankPptx())
    addChart(src, 0, { kind: 'bar', ...Q1_DATA, offset: OFF })
    const item = copyElementData(src, src.deck.slides[0]!, chartsOn(src, 0)[0]!)

    const dst = await openPptx(await createBlankPptx())
    pasteElements(dst, 0, [item], { dx: 0, dy: 0 })
    const second = pasteElements(dst, 0, [item], { dx: 150000, dy: 150000 })!

    const p1 = slideChartTarget(dst, 0, 0)
    const p2 = slideChartTarget(dst, 0, 1)
    expect(p2).not.toBe(p1)
    expect(chartWorkbookTarget(dst, p2)).not.toBe(chartWorkbookTarget(dst, p1))

    expect(
      editChartElement(dst, 0, second.elementIds[0]!, {
        title: 'Second Copy',
        series: [{ name: 'Override', values: [500, 600] }],
      }),
    ).toBe(true)

    const reopened = await openPptx(await savePptx(dst))
    const [c1, c2] = chartsOn(reopened, 0)
    expect(c1!.chart.title).toBe('Q1 Sales')
    expect(seriesData(c1!)).toEqual([{ name: 'North', values: [10, 20] }])
    expect(c2!.chart.title).toBe('Second Copy')
    expect(seriesData(c2!)).toEqual([{ name: 'Override', values: [500, 600] }])
  })

  it('editChartElement performs copy-on-write when opening a legacy deck whose slides or frames share one chart part', async () => {
    const opened = await openPptx(await createBlankPptx())
    addChart(opened, 0, { kind: 'bar', ...Q1_DATA, offset: OFF })
    duplicateSlide(opened, 0)

    // Simulate a legacy deck saved before this fix where slide 2 still points to slide 1's chart1.xml
    const slide0Chart = slideChartTarget(opened, 0)
    const slide1RelsPath = relsPathFor(opened.deck.slides[1]!.path)
    const relsXml = opened.archive.readText(slide1RelsPath)!
    opened.archive.entries.set(
      slide1RelsPath,
      Buffer.from(
        relsXml.replace(/Target="\.\.\/charts\/chart\d+\.xml"/, 'Target="../charts/chart1.xml"'),
        'utf8',
      ),
    )
    const legacy = await openPptx(await savePptx(opened))
    expect(slideChartTarget(legacy, 0)).toBe(slide0Chart)
    expect(slideChartTarget(legacy, 1)).toBe(slide0Chart)

    expect(
      editChartElement(legacy, 1, chartsOn(legacy, 1)[0]!.id, {
        title: 'Detached Slide 2',
        series: [{ name: 'New', values: [42, 43] }],
      }),
    ).toBe(true)

    const savedLegacy = await savePptx(legacy)
    const reopenedLegacy = await openPptx(savedLegacy)
    expect(slideChartTarget(reopenedLegacy, 1)).not.toBe(slideChartTarget(reopenedLegacy, 0))
    expect(chartsOn(reopenedLegacy, 0)[0]!.chart.title).toBe('Q1 Sales')
    expect(seriesData(chartsOn(reopenedLegacy, 0)[0]!)).toEqual([
      { name: 'North', values: [10, 20] },
    ])
    expect(chartsOn(reopenedLegacy, 1)[0]!.chart.title).toBe('Detached Slide 2')
    expect(seriesData(chartsOn(reopenedLegacy, 1)[0]!)).toEqual([{ name: 'New', values: [42, 43] }])
    if (schemaGate) expect(await validatePptx(savedLegacy)).toEqual([])

    // Also handle two frames on the same slide sharing a single rId
    const single = await openPptx(await createBlankPptx())
    const base = addChart(single, 0, { kind: 'bar', ...Q1_DATA, offset: OFF })!
    const s0 = single.deck.slides[0]!
    const origEl = s0.elements.find((e) => e.id === base.elementId)!
    const dupFrameXml = origEl.anchor.originalXml.replace(
      /id="(\d+)"/,
      (_, id: string) => `id="${Number(id) + 10}"`,
    )
    origEl.anchor.originalXml += dupFrameXml
    s0.structureDirty = true
    const sharedSlide = await openPptx(await savePptx(single))
    expect(slideChartTarget(sharedSlide, 0, 0)).toBe(slideChartTarget(sharedSlide, 0, 1))

    const [, frameB] = chartsOn(sharedSlide, 0)
    expect(
      editChartElement(sharedSlide, 0, frameB!.id, {
        title: 'Frame B Only',
        series: [{ name: 'B', values: [111, 222] }],
      }),
    ).toBe(true)

    const reopenedShared = await openPptx(await savePptx(sharedSlide))
    const [afterA, afterB] = chartsOn(reopenedShared, 0)
    expect(slideChartTarget(reopenedShared, 0, 0)).not.toBe(slideChartTarget(reopenedShared, 0, 1))
    expect(afterA!.chart.title).toBe('Q1 Sales')
    expect(seriesData(afterA!)).toEqual([{ name: 'North', values: [10, 20] }])
    expect(afterB!.chart.title).toBe('Frame B Only')
    expect(seriesData(afterB!)).toEqual([{ name: 'B', values: [111, 222] }])
  })
})
