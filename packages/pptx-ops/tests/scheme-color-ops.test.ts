/**
 * setFill and setFont accept a theme-linked colour (a theme slot plus optional
 * shade modifiers) and refuse a bad slot or an out-of-range modifier at plan
 * time, leaving the document unchanged.
 */
import { describe, it, expect, beforeEach } from 'vitest'
import JSZip from 'jszip'
import {
  addElement,
  addTable,
  appendRawElements,
  editTableCellText,
  groupElements,
  createBlankPptx,
  type GroupElement,
  openPptx,
  savePptx,
  type OpenedPptx,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

let opened: OpenedPptx
let shapeId: string
let textId: string

const slideXml = async () =>
  (await JSZip.loadAsync(await savePptx(opened))).file('ppt/slides/slide1.xml')!.async('string')

beforeEach(async () => {
  opened = await openPptx(await createBlankPptx())
  const slide = opened.deck.slides[0]!
  shapeId = addElement(slide, {
    kind: 'rect',
    offset: { x: 100000, y: 100000, cx: 1000000, cy: 500000 },
    fillColor: '#111111',
  }).id
  textId = addElement(slide, {
    kind: 'textbox',
    offset: { x: 100000, y: 900000, cx: 1000000, cy: 500000 },
    paragraphs: [{ runs: [{ text: 'hello', fontSize: 20 }] }],
  }).id
})

const fillOp = (fill: unknown) => ({
  ops: [{ op: 'setFill', target: { slide: 0, el: shapeId }, fill }],
})
const fontOp = (font: unknown) => ({
  ops: [{ op: 'setFont', target: { slide: 0, el: textId }, font }],
})

describe('setFill with a theme-linked colour', () => {
  it.each([
    [{ scheme: 'foo', color: '#112233' }, 'fill.scheme'],
    [{ scheme: 'dk1', color: '#112233' }, 'fill.scheme'],
    [{ scheme: 'accent1"/><a:x', color: '#112233' }, 'fill.scheme'],
    [{ scheme: 'a<b', color: '#112233' }, 'fill.scheme'],
    [{ scheme: 'accent1', lumMod: 100001, color: '#112233' }, 'fill.lumMod'],
    [{ scheme: 'accent1', lumOff: -1, color: '#112233' }, 'fill.lumOff'],
    [{ scheme: 'accent1', lumMod: 1.5, color: '#112233' }, 'fill.lumMod'],
    [{ scheme: 'accent1', lumMod: 'x', color: '#112233' }, 'fill.lumMod'],
    [{ scheme: 'accent1', lumMod: null, color: '#112233' }, 'fill.lumMod'],
    [{ scheme: 'accent1', lumOff: null, color: '#112233' }, 'fill.lumOff'],
    [{ scheme: 'accent1', lumMod: 60000, lumOff: 40000, color: 'red' }, 'fill.color'],
    [{ scheme: 'accent1', lumMod: 60000, lumOff: 40000 }, 'fill.color'],
    [{ scheme: 'accent1', color: '#11223344' }, 'fill.color'],
  ])('rejects %j naming "%s" and leaves the slide unchanged', async (fill, field) => {
    const before = await slideXml()
    const r = runTxn(opened, fillOp(fill))
    expect(r.applied).toBe(false)
    expect(r.failures).toHaveLength(1)
    expect(r.failures![0]!.error).toContain(`"${field}"`)
    expect(await slideXml()).toBe(before)
  })

  it('applies a valid scheme fill and writes the schemeClr', async () => {
    const r = runTxn(
      opened,
      fillOp({ scheme: 'accent1', lumMod: 60000, lumOff: 40000, color: '#8FAADC' }),
    )
    expect(r.applied).toBe(true)
    expect(await slideXml()).toContain(
      '<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill>',
    )
  })

  it('applies a scheme fill to a child of a group', async () => {
    const XFRM =
      '<a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/>' +
      '<a:chOff x="0" y="0"/><a:chExt cx="914400" cy="914400"/></a:xfrm>'
    const child =
      '<p:sp><p:nvSpPr><p:cNvPr id="21" name="S21"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>' +
      '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="111111"/></a:solidFill></p:spPr></p:sp>'
    appendRawElements(opened, 0, [
      `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="20" name="G20"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${XFRM}</p:grpSpPr>${child}</p:grpSp>`,
    ])
    const group = opened.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setFill',
          target: { slide: 0, el: group.children[0]!.id },
          group: group.id,
          fill: { scheme: 'accent1', lumMod: 60000, lumOff: 40000, color: '#8FAADC' },
        },
      ],
    })
    expect(r.applied).toBe(true)
    expect(await slideXml()).toContain(
      '<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill>',
    )
  })

  it('says a theme color has no alpha with one message for a bad shade', async () => {
    const r = runTxn(opened, fillOp({ scheme: 'accent1', color: '#11223344' }))
    expect(r.failures![0]!.error).toContain(
      'op "setFill": "fill.color" must be the resolved shade "#RRGGBB" (a theme color has no alpha), got "#11223344".',
    )
  })

  it('names the modifier once, in the style of the other range errors', async () => {
    const r = runTxn(opened, fillOp({ scheme: 'accent1', lumMod: 100001, color: '#112233' }))
    expect(r.failures![0]!.error).toContain(
      'op "setFill": "fill.lumMod" must be a whole number 0..100000.',
    )
  })

  it('still applies a hex fill as srgbClr', async () => {
    const r = runTxn(opened, fillOp('#C43E1C'))
    expect(r.applied).toBe(true)
    expect(await slideXml()).toContain('<a:solidFill><a:srgbClr val="C43E1C"/></a:solidFill>')
  })
})

describe('setFont with a theme-linked colour', () => {
  it.each([
    [{ color: '#112233', colorScheme: { scheme: 'foo' } }, 'font.colorScheme.scheme'],
    [
      { color: '#112233', colorScheme: { scheme: 'accent1', lumMod: 100001 } },
      'font.colorScheme.lumMod',
    ],
    [
      { color: '#112233', colorScheme: { scheme: 'accent1', lumOff: 0.5 } },
      'font.colorScheme.lumOff',
    ],
    [{ color: '#112233', colorScheme: { scheme: 'a<b' } }, 'font.colorScheme.scheme'],
    [{ color: '#112233', colorScheme: 'accent1' }, 'font.colorScheme'],
    [{ colorScheme: { scheme: 'accent1' } }, 'font.colorScheme'],
    [{ color: 'red', colorScheme: { scheme: 'accent1' } }, 'font.color'],
    [{ color: '#11223344', colorScheme: { scheme: 'accent1' } }, 'font.color'],
  ])('rejects %j naming "%s" and leaves the slide unchanged', async (font, field) => {
    const before = await slideXml()
    const r = runTxn(opened, fontOp(font))
    expect(r.applied).toBe(false)
    expect(r.failures).toHaveLength(1)
    expect(r.failures![0]!.error).toContain(`"${field}"`)
    expect(await slideXml()).toBe(before)
  })

  it('applies a valid colorScheme and writes the schemeClr run colour', async () => {
    const r = runTxn(
      opened,
      fontOp({
        color: '#8FAADC',
        colorScheme: { scheme: 'accent1', lumMod: 60000, lumOff: 40000 },
      }),
    )
    expect(r.applied).toBe(true)
    expect(await slideXml()).toContain(
      '<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill>',
    )
  })

  it('applies a colorScheme to a table cell through the op', async () => {
    const t = addTable(opened, 0, {
      rows: 1,
      cols: 2,
      offset: { x: 0, y: 2000000, cx: 4000000, cy: 600000 },
    })!
    const slide = opened.deck.slides[0]!
    expect(editTableCellText(slide, t.elementId, 0, 0, [{ runs: [{ text: 'one' }] }])).toBe(true)
    expect(editTableCellText(slide, t.elementId, 0, 1, [{ runs: [{ text: 'two' }] }])).toBe(true)
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setFont',
          target: { slide: 0, el: t.elementId },
          cells: [{ row: 0, col: 0 }],
          font: { color: '#2F5597', colorScheme: { scheme: 'accent2', lumMod: 75000 } },
        },
      ],
    })
    expect(r.applied).toBe(true)
    const cells = (await slideXml()).match(/<a:tc>[\s\S]*?<\/a:tc>/g)!
    expect(cells[0]).toContain(
      '<a:solidFill><a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr></a:solidFill>',
    )
    expect(cells[1]).not.toContain('schemeClr')
  })

  it('applies a colorScheme to a text member of a group through the op', async () => {
    const slide = opened.deck.slides[0]!
    const mk = (x: number) =>
      addElement(slide, {
        kind: 'textbox',
        offset: { x, y: 2000000, cx: 100000, cy: 100000 },
        paragraphs: [{ runs: [{ text: 'hi', fontSize: 20 }] }],
      }).id
    expect(groupElements(opened, 0, [mk(0), mk(200000)])).not.toBeNull()
    opened = await openPptx(await savePptx(opened))
    const group = opened.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setFont',
          target: { slide: 0, el: group.children[0]!.id },
          group: group.id,
          font: {
            color: '#8FAADC',
            colorScheme: { scheme: 'accent1', lumMod: 60000, lumOff: 40000 },
          },
        },
      ],
    })
    expect(r.applied).toBe(true)
    expect(await slideXml()).toContain(
      '<a:solidFill><a:schemeClr val="accent1"><a:lumMod val="60000"/><a:lumOff val="40000"/></a:schemeClr></a:solidFill>',
    )
  })

  it('refuses a shade with a leading space at plan time, as the engine does', async () => {
    const before = await slideXml()
    const r = runTxn(opened, fontOp({ color: ' #8FAADC', colorScheme: { scheme: 'accent1' } }))
    expect(r.applied).toBe(false)
    expect(r.failures![0]!.error).toContain('"font.color"')
    expect(await slideXml()).toBe(before)
  })

  it('names the colorScheme problem first when color is also a bad value', async () => {
    const r = runTxn(opened, fontOp({ color: 'red', colorScheme: { scheme: 'foo' } }))
    expect(r.failures![0]!.error).toContain('"font.colorScheme.scheme"')
  })

  it('still applies a hex colour as srgbClr', async () => {
    const r = runTxn(opened, fontOp({ color: '#C43E1C' }))
    expect(r.applied).toBe(true)
    expect(await slideXml()).toContain('<a:srgbClr val="C43E1C"/>')
  })
})
