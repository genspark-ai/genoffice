import { describe, expect, it } from 'vitest'
import type { DiagramDisplay, DiagramShape } from '@genoffice/docx-engine'
import { diagramSpecOf, type DomSpec } from '../src/renderer/editor/extensions'

function specOf(shapes: DiagramShape[]): DomSpec[] {
  const diagram: DiagramDisplay = { widthPx: 576, heightPx: 336, shapes }
  return diagramSpecOf(diagram).slice(2) as DomSpec[]
}

const WEDGE: DiagramShape = {
  xPx: 291,
  yPx: 19,
  wPx: 145,
  hPx: 145,
  prst: 'pieWedge',
  fillHex: '304060',
  rotDeg: 90,
  texts: ['Sector'],
  fontSizePt: 12,
  textColorHex: 'FFFFFF',
  textBox: { xPx: 291, yPx: 62, wPx: 103, hPx: 103 },
  paras: [{ text: 'Sector', align: 'center', rtl: true }],
  textBold: true,
  textAnchor: 'ctr',
  textInsetsPx: { l: 9, t: 9, r: 9, b: 9 },
}

describe('diagramSpecOf (genoffice#2994)', () => {
  it('draws a non-box preset as its outline, filled, and turns only the shape', () => {
    const [shape, text] = specOf([WEDGE])
    expect(shape[1].style).toContain('background-image:url("data:image/svg+xml,')
    expect(shape[1].style).toContain(encodeURIComponent('fill="#304060"'))
    expect(shape[1].style).toContain('transform:rotate(90deg)')
    expect(shape.length).toBe(2)

    expect(text[1].class).toBe('doc-diagram-shape doc-diagram-textbox')
    expect(text[1].style).toContain('left:291px;top:62px;width:103px;height:103px')
    expect(text[1].style).not.toContain('rotate')
    expect(text[1].style).toContain('color:#FFFFFF')
    expect(text[1].style).toContain('font-weight:bold')
    expect(text[1].style).toContain('align-items:center')
  })

  it('turns the text by its own net rotation', () => {
    const [, text] = specOf([{ ...WEDGE, textBox: { ...WEDGE.textBox!, rotDeg: 270 } }])
    expect(text[1].style).toContain('transform:rotate(270deg)')
  })

  it('lays a bulleted right-to-left paragraph out with a hanging bullet', () => {
    const [shape, text] = specOf([
      {
        xPx: 340,
        yPx: 0,
        wPx: 166,
        hPx: 108,
        prst: 'roundRect',
        fillHex: 'FFFFFF',
        texts: ['363 sites'],
        fontSizePt: 20,
        textBox: { xPx: 393, yPx: 2, wPx: 111, hPx: 76 },
        paras: [
          {
            text: '363 sites',
            align: 'right',
            rtl: true,
            bullet: '\u2022',
            marginPx: 24,
            indentPx: -24,
          },
        ],
        textAnchor: 't',
        textInsetsPx: { l: 10, t: 10, r: 10, b: 10 },
      },
    ])
    expect(shape[1].style).toContain('background:#FFFFFF')
    expect(shape[1].style).not.toContain('font-size')
    expect(text[1].style).toContain('align-items:flex-start')
    expect(text[1].style).toContain('padding:10px 10px 10px 10px')
    const para = (text[2] as DomSpec)[2] as DomSpec
    expect(para[1].style).toBe(
      'text-align:right;direction:rtl;padding-inline-start:24px;text-indent:-24px',
    )
    expect(para[2]).toEqual([
      'span',
      { class: 'doc-diagram-bullet', style: 'width:24px' },
      '\u2022',
    ])
    expect(para[3]).toBe('363 sites')
  })

  it('keeps the text inside a shape that has no text frame of its own', () => {
    const specs = specOf([
      {
        xPx: 0,
        yPx: 0,
        wPx: 100,
        hPx: 50,
        prst: 'rect',
        fillHex: '112233',
        texts: ['A', 'B'],
        fontSizePt: 10,
      },
    ])
    expect(specs.length).toBe(1)
    expect(specs[0][1].style).toContain('font-size:10pt')
    expect(specs[0][2]).toEqual(['span', { class: 'doc-diagram-text' }, 'A\nB'])
  })

  it('leaves connectors on the box path', () => {
    const [line] = specOf([
      { xPx: 0, yPx: 0, wPx: 40, hPx: 30, prst: 'straightConnector1', lnHex: '000000', lnWPx: 1 },
    ])
    expect(line[1].style).not.toContain('background-image')
  })

  it('draws a flowchart connector symbol as its outline', () => {
    const [symbol] = specOf([
      { xPx: 0, yPx: 0, wPx: 40, hPx: 40, prst: 'flowChartConnector', fillHex: '304060' },
    ])
    expect(symbol[1].style).toContain('background-image')
  })

  it('mirrors the outline of a flipped shape', () => {
    const arrow: DiagramShape = { xPx: 0, yPx: 0, wPx: 80, hPx: 40, prst: 'rightArrow' }
    const [plain] = specOf([{ ...arrow, fillHex: '304060' }])
    const [flipped] = specOf([{ ...arrow, fillHex: '304060', flipH: true }])
    expect(plain[1].style).not.toContain(encodeURIComponent('scale(-1 1)'))
    expect(flipped[1].style).toContain(encodeURIComponent('scale(-1 1)'))
  })

  it('starts a paragraph without its own alignment at the left', () => {
    const [, text] = specOf([{ ...WEDGE, paras: [{ text: 'Sector' }] }])
    expect(JSON.stringify(text)).toContain('text-align:left')
  })
})
