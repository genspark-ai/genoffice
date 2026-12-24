import type { ChartDisplay } from '@genoffice/docx-engine'
import { describe, expect, it } from 'vitest'
import { chartStageOf } from '../../../packages/docx-engine/src/chart'
import { drawChartSvg } from '../src/renderer/editor/protected-render'

const cache = (tag: string, kind: 'str' | 'num', values: (string | number)[]) =>
  `<c:${tag}><c:${kind}Ref><c:f>S!$A$1</c:f><c:${kind}Cache><c:ptCount val="${values.length}"/>` +
  values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('') +
  `</c:${kind}Cache></c:${kind}Ref></c:${tag}>`

const XML =
  '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>' +
  '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="1"/></c:view3D>' +
  '<c:plotArea><c:layout/><c:bar3DChart><c:barDir val="col"/><c:grouping val="clustered"/>' +
  '<c:ser><c:idx val="0"/><c:order val="0"/>' +
  `${cache('tx', 'str', ['Sales'])}${cache('cat', 'str', ['North', 'South'])}${cache('val', 'num', [3, 5])}` +
  '<c:dLbls><c:showVal val="1"/></c:dLbls></c:ser><c:axId val="1"/><c:axId val="2"/></c:bar3DChart>' +
  '<c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart>' +
  '<c:spPr><a:solidFill><a:srgbClr val="202020"/></a:solidFill>' +
  '<a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln></c:spPr>' +
  '<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>' +
  '</a:defRPr></a:pPr></a:p></c:txPr></c:chartSpace>'

const DATA = { categories: ['North', 'South'], series: [{ name: 'Sales', values: [3, 5] }] }

function draw(chart: ChartDisplay): SVGElement {
  const dom = document.createElement('div')
  const canvas = document.createElement('div')
  canvas.className = 'doc-chart-canvas'
  dom.appendChild(canvas)
  drawChartSvg(dom, chart)
  return dom.querySelector('svg')!
}

const display = (over: Partial<ChartDisplay> = {}): ChartDisplay => ({
  partPath: 'word/charts/chart1.xml',
  kind: 'bar',
  ...DATA,
  widthPx: 480,
  heightPx: 320,
  stage: chartStageOf(XML, undefined, false, DATA),
  stageCategories: DATA.categories,
  ...over,
})

const texts = (svg: SVGElement) => [...svg.querySelectorAll('text')].map((t) => t.textContent)

describe('a 3-D chart on its stage', () => {
  it('draws the solids as paths and labels them left to right', () => {
    const svg = draw(display())
    expect(svg.querySelectorAll('path').length).toBeGreaterThan(4)
    expect(svg.querySelector('rect.doc-chart-bar')).toBeNull()
    expect(texts(svg)).toEqual(expect.arrayContaining(['North', 'South']))
    expect(svg.querySelector('text')?.getAttribute('direction')).toBe('ltr')
  })

  it('shows the data as edited in the document, not the cache it was read from', () => {
    const svg = draw(
      display({ categories: ['East', 'West'], series: [{ name: 'Sales', values: [30, 50] }] }),
    )
    expect(texts(svg)).toEqual(expect.arrayContaining(['East', 'West', '50']))
    expect(texts(svg)).not.toContain('North')
  })

  it('falls back to the flat drawing once the series no longer line up with the stage', () => {
    const staged = draw(display()).querySelectorAll('path').length
    const flat = draw(
      display({
        series: [
          { name: 'Sales', values: [3, 5] },
          { name: 'Costs', values: [1, 2] },
        ],
      }),
    )
    const plain = draw(
      display({
        stage: undefined,
        series: [
          { name: 'Sales', values: [3, 5] },
          { name: 'Costs', values: [1, 2] },
        ],
      }),
    )
    expect(flat.outerHTML).toBe(plain.outerHTML)
    expect(staged).toBeGreaterThan(0)
  })

  it('draws the flat chart once a row is added or taken out of the data', () => {
    for (const edited of [
      { categories: ['North', 'South', 'East'], series: [{ name: 'Sales', values: [3, 5, 7] }] },
      { categories: ['North'], series: [{ name: 'Sales', values: [3] }] },
      { series: [{ name: 'Sales', values: [3, 5, 7] }] },
    ]) {
      const flat = draw(display(edited))
      const plain = draw(display({ ...edited, stage: undefined }))
      expect(flat.outerHTML).toBe(plain.outerHTML)
      expect(flat.classList.contains('doc-chart-stage')).toBe(false)
    }
  })

  it('keeps the chart area fill, so light labels still stand on their dark ground; the frame draws the border', () => {
    const svg = draw(display())
    const area = svg.querySelector('rect')!
    expect(area.getAttribute('fill')).toBe('#202020')
    expect(area.getAttribute('width')).toBe('478')
    expect(svg.querySelector('rect[stroke="#FF0000"]')).toBeNull()
    const label = [...svg.querySelectorAll('text')].find((t) => t.textContent === 'North')!
    expect(label.getAttribute('fill')?.toUpperCase()).toBe('#FFFFFF')
  })

  it('gives its ink and paper a dark-page twin and leaves the authored colour declared', () => {
    const svg = draw(display())
    expect(svg.classList.contains('doc-chart-stage')).toBe(true)
    expect(svg.querySelector('rect')!.getAttribute('style')).toMatch(/^fill:#202020;--dk-fill:#/)
    const label = svg.querySelector('text')!
    expect(label.getAttribute('style')).toMatch(/^fill:#[0-9a-f]{6};--dk-fill:#/i)
    expect(label.getAttribute('font-family')).toBeTruthy()
  })

  it('takes an edited category and leaves the others as the stage reads them', () => {
    const stage = chartStageOf(XML, undefined, false, DATA)!
    const svg = draw(
      display({
        stage: { ...stage, categories: ['Jan 2020', 'Feb 2020'] },
        stageCategories: ['1/1/2020', '2/1/2020'],
        categories: ['1/1/2020', 'Edited'],
      }),
    )
    expect(texts(svg)).toEqual(expect.arrayContaining(['Jan 2020', 'Edited']))
    expect(texts(svg)).not.toContain('1/1/2020')
  })

  it('draws the flat chart when the stage cannot be built', () => {
    const broken = draw(display({ stage: { pseudo3D: true } as never }))
    const plain = draw(display({ stage: undefined }))
    expect(broken.outerHTML).toBe(plain.outerHTML)
  })
})
