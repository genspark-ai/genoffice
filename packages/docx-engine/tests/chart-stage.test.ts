import { describe, expect, it } from 'vitest'
import { chartStageOf } from '../src/chart'

const cache = (tag: string, kind: 'str' | 'num', values: (string | number)[]) =>
  `<c:${tag}><c:${kind}Ref><c:f>S!$A$1</c:f><c:${kind}Cache><c:ptCount val="${values.length}"/>` +
  values.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('') +
  `</c:${kind}Cache></c:${kind}Ref></c:${tag}>`

const chart = (kind: string, view = '') =>
  '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
  `<c:chart>${view}<c:plotArea><c:layout/><c:${kind}><c:barDir val="col"/>` +
  '<c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/>' +
  `${cache('tx', 'str', ['Sales'])}${cache('cat', 'str', ['A', 'B'])}${cache('val', 'num', [3, 5])}` +
  `</c:ser><c:axId val="1"/><c:axId val="2"/></c:${kind}>` +
  '<c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx>' +
  '<c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>'

const VIEW = '<c:view3D><c:rotX val="15"/><c:rotY val="20"/><c:rAngAx val="1"/></c:view3D>'

const DATA = { categories: ['A', 'B'], series: [{ name: 'Sales', values: [3, 5] }] }

describe('chartStageOf', () => {
  it('gives a 3-D chart the stage it is drawn on, with its data', () => {
    const stage = chartStageOf(chart('bar3DChart', VIEW), undefined, true, DATA)
    expect(stage?.pseudo3D).toBeTruthy()
    expect(stage?.hasStylePart).toBe(true)
    expect(stage?.categories).toEqual(['A', 'B'])
    expect(stage?.series.map((s) => s.values)).toEqual([[3, 5]])
  })

  it('leaves a flat chart to the flat drawing', () => {
    expect(chartStageOf(chart('barChart'), undefined, false, DATA)).toBeUndefined()
  })

  it('leaves a chart whose data the stage reader holds in another order', () => {
    const swapped = { categories: ['B', 'A'], series: [{ name: 'Sales', values: [5, 3] }] }
    expect(chartStageOf(chart('bar3DChart', VIEW), undefined, false, swapped)).toBeUndefined()
    const fewer = { categories: ['A'], series: [{ name: 'Sales', values: [3] }] }
    expect(chartStageOf(chart('bar3DChart', VIEW), undefined, false, fewer)).toBeUndefined()
  })

  it('is no reason to fail the document when the part cannot be read', () => {
    expect(chartStageOf('<c:chartSpace><c:bar3DChart', undefined, false, DATA)).toBeUndefined()
    expect(
      chartStageOf(chart('bar3DChart', VIEW), '<a:theme><broken', false, DATA)?.pseudo3D,
    ).toBeTruthy()
  })
})
