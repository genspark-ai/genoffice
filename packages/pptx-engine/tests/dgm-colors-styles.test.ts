import { describe, expect, it } from 'vitest'
import { validatePptx as validatePptxParts } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import { buildDgmChoiceColorsXml, dgmColorChoiceOf } from '../src/dgm-colors'
import { listPosition } from '../src/dgm-palette'
import { buildDgmChoiceQuickStyleXml, dgmQuickStyleOf } from '../src/dgm-quick-styles'
import {
  addDiagram,
  createBlankPptx,
  editDiagramNode,
  DGM_COLOR_CHOICES,
  DGM_QUICK_STYLES,
  openPptx,
  readDgmPictures,
  resetDiagram,
  savePptx,
  setDiagramAccent,
  setDiagramColors,
  setDiagramFormat,
  setDiagramNodeFormat,
  setDiagramPicture,
  setDiagramQuickStyle,
  solidPng,
  type DgmLayoutKey,
  type OpenedPptx,
  type PassthroughElement,
  type SmartArtItem,
  type TextElement,
} from '../src/index'
import { DRAWING, foreignDiagramDeck, LAYOUT, OFFICE_LAYOUT } from './dgm-foreign-fixture'

const BOX = { x: 914400, y: 1600200, cx: 10363200, cy: 3657600 }
const FIVE = ['One', 'Two', 'Three', 'Four', 'Five']
const COLORS = 'ppt/diagrams/colors1.xml'
const STYLE = 'ppt/diagrams/quickStyle1.xml'
const DATA = 'ppt/diagrams/data1.xml'

async function deck(layout: DgmLayoutKey = 'basicProcess', items: SmartArtItem[] = FIVE) {
  const opened = await openPptx(await createBlankPptx())
  addDiagram(opened, 0, { layout, items, offset: BOX })
  const frame = () =>
    opened.deck.slides[0]!.elements.find(
      (e) => e.type === 'passthrough' && e.kind === 'smartart',
    ) as PassthroughElement
  const shapes = () => frame().diagram!.drawn.match(/<dsp:sp modelId="[^"]*">.*?<\/dsp:sp>/g)!
  const steps = (prst = 'roundRect') => shapes().filter((sp) => sp.includes(`prst="${prst}"`))
  /** the fill of each step as the reader of the deck resolves it, #RRGGBB(AA) */
  const drawnFills = () =>
    (frame().previewShapes as TextElement[])
      .filter((s) => s.presetGeometry === 'roundRect')
      .map((s) => (s.fill?.type === 'solid' ? s.fill.color : ''))
  const text = (part: string) => opened.archive.readText(part)!
  return { opened, frame, shapes, steps, drawnFills, text }
}

const fillOf = (sp: string): string => {
  const spPr = /<dsp:spPr>(.*?)<\/dsp:spPr>/.exec(sp)![1]!.replace(/<a:ln\b.*?<\/a:ln>/, '')
  return /<a:solidFill>(.*?)<\/a:solidFill>/.exec(spPr)?.[1] ?? ''
}
const lineOf = (sp: string): string => /<a:ln\b[^>]*>.*?<\/a:ln>/.exec(sp)?.[0] ?? ''
const fontOf = (sp: string): string => /<a:fontRef idx="minor">(.*?)<\/a:fontRef>/.exec(sp)![1]!

function hsl(hex: string): { h: number; s: number; l: number; a: number } {
  const [r, g, b] = [1, 3, 5].map((at) => parseInt(hex.slice(at, at + 2), 16) / 255) as [
    number,
    number,
    number,
  ]
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  const l = (max + min) / 2
  const d = max - min
  const s = d === 0 ? 0 : d / (1 - Math.abs(2 * l - 1))
  const h =
    d === 0
      ? 0
      : max === r
        ? (((g - b) / d) % 6) * 60
        : max === g
          ? ((b - r) / d + 2) * 60
          : ((r - g) / d + 4) * 60
  return { h: (h + 360) % 360, s, l, a: hex.length > 7 ? parseInt(hex.slice(7, 9), 16) / 255 : 1 }
}

describe('the choices of Change Colors', () => {
  it('are PowerPoint’s 38, in its order, each under an id of this app’s own', () => {
    expect(DGM_COLOR_CHOICES.map((c) => c.title).slice(0, 13)).toEqual([
      'Dark 1 Outline',
      'Dark 2 Outline',
      'Dark 2 Fill',
      'Colorful - Accent Colors',
      'Colorful Range - Accent Colors 2 to 3',
      'Colorful Range - Accent Colors 3 to 4',
      'Colorful Range - Accent Colors 4 to 5',
      'Colorful Range - Accent Colors 5 to 6',
      'Colored Outline - Accent 1',
      'Colored Fill - Accent 1',
      'Gradient Range - Accent 1',
      'Gradient Loop - Accent 1',
      'Transparent Gradient Range - Accent 1',
    ])
    expect(DGM_COLOR_CHOICES).toHaveLength(38)
    expect(new Set(DGM_COLOR_CHOICES.map((c) => c.id)).size).toBe(38)
    for (const c of DGM_COLOR_CHOICES) {
      expect(c.id).toBe(`urn:genoffice/officeart/colors/${c.key}`)
      expect(buildDgmChoiceColorsXml(c)).not.toContain('microsoft')
    }
  })

  it.each(DGM_COLOR_CHOICES.map((c) => c.key))(
    '%s is written, named by the document point, read back and valid',
    async (key) => {
      const d = await deck()
      expect(setDiagramColors(d.opened, 0, d.frame().id, key), key).not.toBe(
        key === 'accent1' ? 'unchanged' : null,
      )
      const choice = DGM_COLOR_CHOICES.find((c) => c.key === key)!
      if (key !== 'accent1') {
        expect(d.text(COLORS)).toContain(`uniqueId="${choice.id}"`)
        expect(d.text(DATA)).toContain(`csTypeId="${choice.id}" csCatId="${choice.category}"`)
      }
      expect(d.frame().diagram!.colors).toBe(key)
      expect(d.opened.archive.readText('ppt/diagrams/drawing1.xml')).toBe(d.frame().diagram!.drawn)
      const bytes = Buffer.from(await savePptx(d.opened))
      expect(await validatePptxParts(bytes)).toEqual([])
      const again = (await openPptx(bytes)).deck.slides[0]!.elements[0] as PassthroughElement
      expect(again.diagram!.colors).toBe(key)
      expect(again.diagram!.drawn).toBe(d.frame().diagram!.drawn)
      expect(setDiagramColors(d.opened, 0, d.frame().id, key)).toBeNull()
    },
  )

  it('Colored Fill is the part this app has always written, so a deck in it is drawn as before', async () => {
    const d = await deck()
    const colors = d.text(COLORS)
    const drawn = d.frame().diagram!.drawn
    setDiagramColors(d.opened, 0, d.frame().id, 'accent3Outline')
    expect(setDiagramColors(d.opened, 0, d.frame().id, 'accent1')).not.toBeNull()
    expect(d.text(COLORS)).toBe(colors)
    expect(d.frame().diagram!.drawn).toBe(drawn)
    // and the choice of that kind says of every label what that part says
    const labels = (xml: string) => xml.match(/<dgm:styleLbl .*?<\/dgm:styleLbl>/g)!
    expect(
      labels(buildDgmChoiceColorsXml(DGM_COLOR_CHOICES.find((c) => c.key === 'accent1')!)),
    ).toEqual(labels(colors))
    setDiagramAccent(d.opened, 0, d.frame().id, 4)
    expect(d.frame().diagram!.colors).toBe('accent4')
  })

  it('the text takes the colour the colours part gives it: dark on a node that is only outlined', async () => {
    const d = await deck()
    expect(fontOf(d.steps()[0]!)).toBe('<a:schemeClr val="lt1"/>')
    setDiagramColors(d.opened, 0, d.frame().id, 'accent2Outline')
    for (const step of d.steps()) {
      expect(fillOf(step)).toBe('<a:schemeClr val="lt1"/>')
      expect(lineOf(step)).toContain(
        '<a:schemeClr val="accent2"><a:shade val="80000"/></a:schemeClr>',
      )
      expect(fontOf(step)).toBe('<a:schemeClr val="dk1"/>')
    }
    // the arrows keep light text on their tint
    expect(fontOf(d.shapes().find((sp) => sp.includes('prst="rightArrow"'))!)).toBe(
      '<a:schemeClr val="lt1"/>',
    )
    const texts = (d.frame().previewShapes as TextElement[])
      .flatMap((s) => s.text?.paragraphs ?? [])
      .flatMap((p) => p.runs)
      .filter((r) => r.text.trim())
    expect(texts.length).toBe(5)
    for (const run of texts) expect(hsl(run.color!).l).toBeLessThan(0.3)
  })

  it('a list goes over the nodes as PowerPoint places them', () => {
    // measured in its drawings of these parts: five and eight steps, two colours
    expect([0, 1, 2, 3, 4].map((i) => listPosition('span', i, 5, 2))).toEqual([
      0, 0.25, 0.5, 0.75, 1,
    ])
    expect([0, 1, 2, 3, 4].map((i) => listPosition('cycle', i, 5, 2))).toEqual([
      0, 0.4, 0.8, 0.8, 0.4,
    ])
    expect([0, 1, 2, 3, 4, 5, 6, 7].map((i) => listPosition('cycle', i, 8, 2))).toEqual([
      0, 0.25, 0.5, 0.75, 1, 0.75, 0.5, 0.25,
    ])
    expect([0, 1, 2, 3, 4, 5, 6, 7].map((i) => listPosition('repeat', i, 8, 5))).toEqual([
      0, 1, 2, 3, 4, 0, 1, 2,
    ])
    expect(listPosition('span', 0, 1, 2)).toBe(0)
  })

  it('Gradient Range: the colours between the first and the last are PowerPoint’s, hue, saturation and luminance each moved by the same part', async () => {
    const d = await deck()
    setDiagramColors(d.opened, 0, d.frame().id, 'accent1Range')
    const steps = d.steps()
    expect(fillOf(steps[0]!)).toBe(
      '<a:schemeClr val="accent1"><a:shade val="80000"/></a:schemeClr>',
    )
    expect(fillOf(steps[4]!)).toBe('<a:schemeClr val="accent1"><a:tint val="50000"/></a:schemeClr>')
    for (const i of [1, 2, 3])
      expect(fillOf(steps[i]!)).toMatch(/^<a:srgbClr val="[0-9A-F]{6}"\/>$/)
    const [first, , , , last] = d.drawnFills().map(hsl)
    const mid = d.drawnFills().map(hsl)
    for (const [i, part] of [0.25, 0.5, 0.75].entries()) {
      const at = mid[i + 1]!
      expect(Math.abs(at.h - (first!.h + (last!.h - first!.h) * part))).toBeLessThan(1)
      expect(Math.abs(at.s - (first!.s + (last!.s - first!.s) * part))).toBeLessThan(0.01)
      expect(Math.abs(at.l - (first!.l + (last!.l - first!.l) * part))).toBeLessThan(0.01)
    }
    // PowerPoint's own offsets for the last of five in this theme: hue -453953 (60000ths of
    // a degree), saturation -33636 and luminance +42135 (1000ths of a percent)
    expect(Math.abs(last!.h - first!.h - -453953 / 60000)).toBeLessThan(1.5)
    expect(Math.abs(last!.s - first!.s - -0.33636)).toBeLessThan(0.03)
    expect(Math.abs(last!.l - first!.l - 0.42135)).toBeLessThan(0.03)
  })

  // what PowerPoint painted for the same decks, read from its PDF export
  it.each([
    [
      'from a grey: red to orange, and not to the second colour',
      'colorful3to4',
      5,
      {},
      'A5A5A5 AD8330 AD6300 B04A00 B43500',
    ],
    [
      'from a grey over eight shapes',
      'colorful3to4',
      8,
      {},
      'A5A5A5 AE935E AD7E21 AB6A00 AE5B00 B04D00 B24100 B43500',
    ],
    ['to a grey: all the way', 'colorful2to3', 5, {}, 'ED7D31 D87A51 C48170 B4908B A5A5A5'],
    [
      'the hue straight from one to the other, through green',
      'colorful4to5',
      5,
      {},
      'FFC000 86F011 23E148 33D2C5 4472C4',
    ],
    [
      'from a dark grey',
      'colorful4to5',
      5,
      { accent4: '5B5B5B' },
      '5B5B5B 765B25 9C5B00 BC5200 DC4600',
    ],
    [
      'between two greys: the luminance alone',
      'colorful3to4',
      5,
      { accent4: '5B5B5B' },
      'A5A5A5 929292 808080 6E6E6E 5B5B5B',
    ],
  ] as const)(
    'a Colorful Range is painted as PowerPoint paints it: %s',
    async (_name, key, count, accents, painted) => {
      const blank = await openPptx(await createBlankPptx())
      const THEME = 'ppt/theme/theme1.xml'
      let theme = blank.archive.readText(THEME)!
      for (const [slot, hex] of Object.entries(accents))
        theme = theme.replace(new RegExp(`(<a:${slot}><a:srgbClr val=")[0-9A-F]{6}`), `$1${hex}`)
      blank.archive.entries.set(THEME, Buffer.from(theme))
      const opened = await openPptx(Buffer.from(await savePptx(blank)))
      const items = ['One', 'Two', 'Three', 'Four', 'Five', 'Six', 'Seven', 'Eight'].slice(0, count)
      const added = addDiagram(opened, 0, { layout: 'basicProcess', items, offset: BOX })!
      setDiagramColors(opened, 0, added.elementId, key)
      const fills = (smartArt(opened).previewShapes as TextElement[])
        .filter((sp) => sp.presetGeometry === 'roundRect')
        .map((sp) => (sp.fill?.type === 'solid' ? sp.fill.color : ''))
      const want = painted.split(' ')
      expect(fills).toHaveLength(want.length)
      fills.forEach((fill, i) => {
        for (const at of [1, 3, 5])
          expect(
            Math.abs(
              parseInt(fill.slice(at, at + 2), 16) - parseInt(want[i]!.slice(at - 1, at + 1), 16),
            ),
            `${i}: ${fill} against ${want[i]}`,
          ).toBeLessThanOrEqual(1)
      })
    },
  )

  it('Gradient Loop returns, Transparent Gradient Range fades, Colorful takes an accent each and starts again', async () => {
    const eight = await deck('basicProcess', ['1', '2', '3', '4', '5', '6', '7', '8'])
    setDiagramColors(eight.opened, 0, eight.frame().id, 'accent1Loop')
    const loop = eight.steps().map(fillOf)
    expect(loop[4]).toBe('<a:schemeClr val="accent1"><a:tint val="50000"/></a:schemeClr>')
    expect([loop[5], loop[6], loop[7]]).toEqual([loop[3], loop[2], loop[1]])
    setDiagramColors(eight.opened, 0, eight.frame().id, 'colorful')
    expect(eight.steps().map(fillOf)).toEqual(
      [2, 3, 4, 5, 6, 2, 3, 4].map((n) => `<a:schemeClr val="accent${n}"/>`),
    )
    const d = await deck()
    setDiagramColors(d.opened, 0, d.frame().id, 'accent1Clear')
    // PowerPoint: alpha 90% on the first, 12.5 points less on each of five
    const alphas = d.drawnFills().map((c) => hsl(c).a)
    ;[0.9, 0.775, 0.65, 0.525, 0.4].forEach((a, i) =>
      expect(Math.abs(alphas[i]! - a)).toBeLessThan(0.01),
    )
  })

  it('a choice carries to the other layouts: Venn stays see-through, a chart takes it on every box', async () => {
    const venn = await deck('basicVenn', ['One', 'Two', 'Three'])
    setDiagramColors(venn.opened, 0, venn.frame().id, 'colorful')
    expect(venn.steps('ellipse').map(fillOf)).toEqual(
      [2, 3, 4].map((n) => `<a:schemeClr val="accent${n}"><a:alpha val="50000"/></a:schemeClr>`),
    )
    // a choice that fades keeps its fade, one alpha a colour
    setDiagramColors(venn.opened, 0, venn.frame().id, 'accent1Clear')
    const fades = venn.steps('ellipse').map(fillOf)
    for (const fill of fades) expect(fill.match(/<a:alpha /g)).toHaveLength(1)
    expect(fades[0]).toContain('<a:alpha val="90000"/>')
    expect(fades[2]).toContain('<a:alpha val="40000"/>')
    const part = /<dgm:styleLbl name="vennNode1">.*?<\/dgm:fillClrLst>/.exec(venn.text(COLORS))![0]
    expect(part.match(/<a:schemeClr /g)).toHaveLength(2)
    expect(part.match(/<a:alpha /g)).toHaveLength(2)
    expect(part).toContain('<a:alpha val="90000"/>')
    expect(part).not.toContain('<a:alpha val="50000"/>')
    const chart = await deck('organizationChart', [
      { text: 'Lead', children: [{ text: 'A' }, { text: 'B' }] },
    ])
    setDiagramColors(chart.opened, 0, chart.frame().id, 'dark2Fill')
    expect(chart.steps('rect').map(fillOf)).toEqual(Array(3).fill('<a:schemeClr val="dk2"/>'))
  })

  it('a colour picked for one node stays through a change of colours, and Reset Graphic keeps the choice', async () => {
    const d = await deck()
    setDiagramNodeFormat(d.opened, 0, d.frame().id, [1], { fill: '#FF0000' })
    setDiagramColors(d.opened, 0, d.frame().id, 'colorful')
    expect(d.steps().map(fillOf)[1]).toBe('<a:srgbClr val="FF0000"/>')
    expect(d.steps().map(fillOf)[2]).toBe('<a:schemeClr val="accent4"/>')
    setDiagramFormat(d.opened, 0, d.frame().id, { fill: '#00AA00' })
    expect(resetDiagram(d.opened, 0, d.frame().id)).not.toBeNull()
    expect(d.frame().diagram!.colors).toBe('colorful')
    expect(d.steps().map(fillOf)).toEqual(
      [2, 3, 4, 5, 6].map((n) => `<a:schemeClr val="accent${n}"/>`),
    )
  })

  it('tells which choice a part of PowerPoint’s own is, by its id', () => {
    const part = (name: string) =>
      `<dgm:colorsDef uniqueId="urn:microsoft.com/office/officeart/2005/8/colors/${name}">`
    expect(dgmColorChoiceOf(part('accent1_2'))?.key).toBe('accent1')
    expect(dgmColorChoiceOf(part('accent3_1#2'))?.key).toBe('accent3Outline')
    expect(dgmColorChoiceOf(part('accent6_5'))?.key).toBe('accent6Clear')
    expect(dgmColorChoiceOf(part('accent2_3'))?.title).toBe('Gradient Range - Accent 2')
    expect(dgmColorChoiceOf(part('accent2_4'))?.title).toBe('Gradient Loop - Accent 2')
    expect(dgmColorChoiceOf(part('accent0_1'))?.key).toBe('dark1Outline')
    expect(dgmColorChoiceOf(part('accent0_3'))?.key).toBe('dark2Fill')
    expect(dgmColorChoiceOf(part('colorful1'))?.key).toBe('colorful')
    expect(dgmColorChoiceOf(part('colorful5'))?.title).toBe('Colorful Range - Accent Colors 5 to 6')
    expect(dgmColorChoiceOf(part('accent7_1'))).toBeUndefined()
    expect(dgmColorChoiceOf('<dgm:colorsDef uniqueId="urn:else/colors/accent1_2">')).toBeUndefined()
  })
})

describe('the choices of SmartArt Styles', () => {
  it('are PowerPoint’s 14, in its order, each under an id of this app’s own', () => {
    expect(DGM_QUICK_STYLES.map((s) => s.title)).toEqual([
      'Simple Fill',
      'White Outline',
      'Subtle Effect',
      'Moderate Effect',
      'Intense Effect',
      'Polished',
      'Inset',
      'Cartoon',
      'Powder',
      'Brick Scene',
      'Flat Scene',
      'Metallic Scene',
      'Sunset Scene',
      'Bird’s Eye Scene',
    ])
    for (const s of DGM_QUICK_STYLES) {
      expect(s.id).toBe(`urn:genoffice/officeart/quickstyle/${s.key}`)
      expect(buildDgmChoiceQuickStyleXml(s)).not.toContain('microsoft')
    }
  })

  it.each(DGM_QUICK_STYLES.map((s) => s.key))(
    '%s is written, named by the document point, read back and valid',
    async (key) => {
      const d = await deck('basicProcess', ['One', 'Two', 'Three'])
      const plain = d.text(STYLE)
      const drawn = d.frame().diagram!.drawn
      const style = DGM_QUICK_STYLES.find((s) => s.key === key)!
      const r = setDiagramQuickStyle(d.opened, 0, d.frame().id, key)
      if (key === 'simple') {
        expect(r).toBeNull()
        expect(d.frame().diagram!.drawn).toBe(drawn)
      } else {
        expect(r).not.toBeNull()
        expect(d.text(STYLE)).toContain(`uniqueId="${style.id}"`)
        expect(d.text(DATA)).toContain(`qsTypeId="${style.id}" qsCatId="${style.category}"`)
        expect(d.frame().diagram!.drawn).not.toBe(drawn)
      }
      expect(d.frame().diagram!.style).toBe(key)
      const bytes = Buffer.from(await savePptx(d.opened))
      expect(await validatePptxParts(bytes)).toEqual([])
      const again = (await openPptx(bytes)).deck.slides[0]!.elements[0] as PassthroughElement
      expect(again.diagram!.style).toBe(key)
      expect(again.diagram!.drawn).toBe(d.frame().diagram!.drawn)
      // back to the plain style: the part and the drawing this app has always written
      if (key !== 'simple') {
        expect(setDiagramQuickStyle(d.opened, 0, d.frame().id, 'simple')).not.toBeNull()
        expect(d.text(STYLE)).toBe(plain)
        expect(d.frame().diagram!.drawn).toBe(drawn)
      }
    },
  )

  it('the outline is the width of the style’s line, or none, as PowerPoint writes it', async () => {
    const d = await deck('basicProcess', ['One', 'Two', 'Three'])
    const id = () => d.frame().id
    const line = () => lineOf(d.steps()[0]!)
    expect(line()).toMatch(/^<a:ln w="12700">/)
    setDiagramQuickStyle(d.opened, 0, id(), 'whiteOutline')
    expect(line()).toMatch(/^<a:ln w="19050"><a:solidFill><a:schemeClr val="lt1"\/>/)
    expect(d.steps()[0]).toContain('<a:lnRef idx="3">')
    setDiagramQuickStyle(d.opened, 0, id(), 'cartoon')
    expect(line()).toMatch(/^<a:ln w="6350">/)
    setDiagramQuickStyle(d.opened, 0, id(), 'intense')
    expect(line()).toBe('<a:ln><a:noFill/></a:ln>')
    // an arrow had no outline and has none
    expect(lineOf(d.shapes().find((sp) => sp.includes('prst="rightArrow"'))!)).toBe(
      '<a:ln><a:noFill/></a:ln>',
    )
  })

  it('a style past the plain fill leaves the fill to the theme’s fill style, in the node’s own colour, with its effect', async () => {
    const d = await deck('basicProcess', ['One', 'Two', 'Three'])
    setDiagramColors(d.opened, 0, d.frame().id, 'colorful')
    setDiagramQuickStyle(d.opened, 0, d.frame().id, 'moderate')
    const steps = d.steps()
    steps.forEach((step, i) => {
      expect(fillOf(step)).toBe('')
      expect(step).toContain(`<a:fillRef idx="2"><a:schemeClr val="accent${i + 2}"/></a:fillRef>`)
      expect(step).toContain('<a:effectRef idx="2">')
    })
    // a colour picked for one node is still laid on it, under the style
    expect(setDiagramNodeFormat(d.opened, 0, d.frame().id, [1], { fill: '#FF0000' })).toBe(true)
    expect(d.steps()[1]).toContain('<a:fillRef idx="2"><a:srgbClr val="FF0000"/></a:fillRef>')
    expect(d.steps()[0]).toContain('<a:fillRef idx="2"><a:schemeClr val="accent2"/></a:fillRef>')
  })

  it('a style with depth gives every filled shape its bevel, depth and scene, where PowerPoint writes them', async () => {
    const d = await deck('basicProcess', ['One', 'Two', 'Three'])
    setDiagramQuickStyle(d.opened, 0, d.frame().id, 'polished')
    for (const sp of d.shapes())
      expect(sp).toContain('<a:sp3d><a:bevelT w="120900" h="88900"/></a:sp3d></dsp:spPr>')
    setDiagramQuickStyle(d.opened, 0, d.frame().id, 'brickScene')
    expect(d.steps()[0]).toContain(
      '<a:scene3d><a:camera prst="perspectiveRelaxedModerately"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
        '<a:sp3d z="190500" extrusionH="190500" prstMaterial="flat"/></dsp:spPr>',
    )
    // bare text on the slide has no depth
    const list = await deck('verticalBulletList', [
      { text: 'One', children: [{ text: 'a' }] },
      'Two',
    ])
    setDiagramQuickStyle(list.opened, 0, list.frame().id, 'polished')
    expect(list.shapes().find((sp) => sp.includes('>a<'))).not.toContain('sp3d')
  })

  it('tells which choice a part of PowerPoint’s own is, by its id', () => {
    const part = (name: string) =>
      `<dgm:styleDef uniqueId="urn:microsoft.com/office/officeart/2005/8/quickstyle/${name}">`
    expect(dgmQuickStyleOf(part('simple1'))?.key).toBe('simple')
    expect(dgmQuickStyleOf(part('simple1#12'))?.key).toBe('simple')
    expect(dgmQuickStyleOf(part('simple5'))?.key).toBe('intense')
    expect(dgmQuickStyleOf(part('3d1'))?.key).toBe('polished')
    expect(dgmQuickStyleOf(part('3D2'))?.key).toBe('inset')
    expect(dgmQuickStyleOf(part('3d9'))?.key).toBe('birdsEyeScene')
    expect(dgmQuickStyleOf(part('simple6'))).toBeUndefined()
    expect(dgmQuickStyleOf(part('3d10'))).toBeUndefined()
  })
})

const OFFICE_STYLE = 'urn:microsoft.com/office/officeart/2005/8/quickstyle/'
const smartArt = (opened: OpenedPptx): PassthroughElement =>
  opened.deck.slides[0]!.elements.find(
    (e) => e.type === 'passthrough' && e.kind === 'smartart',
  ) as PassthroughElement

/** A Basic Process as another application wrote it, its quick style part under each of the given ids */
async function officeProcesses(...styleIds: string[]) {
  const deck = await foreignDiagramDeck('basicProcess', ['One', 'Two', 'Three'], {
    officeName: 'process1',
  })
  return Promise.all(
    styleIds.map(async (styleId) => {
      const made = await openPptx(deck)
      made.archive.entries.set(
        STYLE,
        Buffer.from(
          made.archive.readText(STYLE)!.replace(/uniqueId="[^"]*"/, `uniqueId="${styleId}"`),
        ),
      )
      for (const slide of made.deck.slides)
        for (const el of slide.elements) if (el.type === 'passthrough') delete el.diagram
      return openPptx(Buffer.from(await savePptx(made)))
    }),
  )
}

describe('a quick style part of PowerPoint’s own on a diagram this app lays out', () => {
  it('is drawn as the style of the gallery it stands for once the diagram is laid out again, the part as it was', async () => {
    const [opened] = (await officeProcesses(`${OFFICE_STYLE}simple5`)) as [OpenedPptx]
    const part = opened.archive.readText(STYLE)
    expect(
      editDiagramNode(opened, 0, smartArt(opened).id, 'addAfter', [2], { text: 'Four' }),
    ).not.toBeNull()
    expect(smartArt(opened).diagram).toMatchObject({ style: 'intense' })
    const steps = opened.archive
      .readText(DRAWING)!
      .match(/<dsp:sp modelId="[^"]*">.*?<\/dsp:sp>/g)!
      .filter((sp) => sp.includes('prst="roundRect"'))
    expect(steps).toHaveLength(4)
    for (const sp of steps) {
      expect(sp).toContain('<a:effectRef idx="3">')
      expect(sp).toContain('<a:fillRef idx="3"><a:schemeClr val="accent1"/></a:fillRef>')
    }
    expect(opened.archive.readText(STYLE)).toBe(part)
  })

  it('an id the gallery has no place for is not marked and not drawn', async () => {
    const [plain, unknown] = (await officeProcesses(
      `${OFFICE_STYLE}simple1`,
      `${OFFICE_STYLE}other7`,
    )) as [OpenedPptx, OpenedPptx]
    for (const o of [plain, unknown])
      editDiagramNode(o, 0, smartArt(o).id, 'addAfter', [2], { text: 'Four' })
    expect(smartArt(unknown).diagram?.style).toBeUndefined()
    expect(smartArt(plain).diagram?.style).toBe('simple')
    const ids = (xml: string) => xml.replace(/modelId="[^"]*"/g, '')
    expect(ids(unknown.archive.readText(DRAWING)!)).toBe(ids(plain.archive.readText(DRAWING)!))
  })

  it('until an edit the diagram is shown from the drawing in the file, whatever its style part says', async () => {
    const [plain, intense] = (await officeProcesses(
      `${OFFICE_STYLE}simple1`,
      `${OFFICE_STYLE}simple5`,
    )) as [OpenedPptx, OpenedPptx]
    expect(smartArt(intense).diagram).toMatchObject({ cached: true, style: 'intense' })
    expect(smartArt(plain).diagram).toMatchObject({ cached: true, style: 'simple' })
    expect(intense.archive.readText(DRAWING)).toBe(plain.archive.readText(DRAWING))
    expect(smartArt(intense).diagram!.drawn).toBe(intense.archive.readText(DRAWING))
    // the same shapes, but for the ids a reading gives its elements
    const shown = (o: OpenedPptx) =>
      JSON.stringify(smartArt(o).previewShapes).replace(/"id":"[^"]*"/g, '')
    expect(shown(intense)).toBe(shown(plain))
    const saved = await openPptx(Buffer.from(await savePptx(intense)))
    expect(saved.archive.readText(DRAWING)).toBe(plain.archive.readText(DRAWING))
  })
})

describe('the choices the galleries mark', () => {
  const OFFICE_COLORS = 'urn:microsoft.com/office/officeart/2005/8/colors/'
  const own = 'urn:genoffice/officeart/layout/basicProcess'
  /** One diagram in Colorful and Intense Effect, its parts changed as a reading path needs */
  async function read(change: (part: string, xml: string) => string): Promise<OpenedPptx> {
    const made = await openPptx(await createBlankPptx())
    const added = addDiagram(made, 0, { layout: 'basicProcess', items: FIVE, offset: BOX })!
    setDiagramColors(made, 0, added.elementId, 'colorful')
    setDiagramQuickStyle(made, 0, added.elementId, 'intense')
    for (const part of [DATA, LAYOUT, COLORS, STYLE, DRAWING])
      made.archive.entries.set(part, Buffer.from(change(part, made.archive.readText(part)!)))
    for (const slide of made.deck.slides)
      for (const el of slide.elements) if (el.type === 'passthrough') delete el.diagram
    return openPptx(Buffer.from(await savePptx(made)))
  }
  const officeParts = (part: string, xml: string): string =>
    part === COLORS
      ? xml.replace(/uniqueId="[^"]*"/, `uniqueId="${OFFICE_COLORS}colorful1"`)
      : part === STYLE
        ? xml.replace(/uniqueId="[^"]*"/, `uniqueId="${OFFICE_STYLE}simple5"`)
        : xml
  const layoutAs = (name: string) => (part: string, xml: string) =>
    part === DATA || part === LAYOUT ? xml.split(own).join(OFFICE_LAYOUT + name) : xml
  const nudged = (part: string, xml: string): string =>
    part === DRAWING
      ? xml.replace(/<a:off x="(\d+)"/, (_m, x: string) => `<a:off x="${Number(x) + 1}"`)
      : xml
  const both =
    (...changes: Array<(part: string, xml: string) => string>) =>
    (part: string, xml: string) =>
      changes.reduce((now, change) => change(part, now), xml)
  const keys = (o: OpenedPptx) => {
    const { colors, style } = smartArt(o).diagram!
    return { colors, style }
  }
  const CHOICES = { colors: 'colorful', style: 'intense' }

  it.each([
    ['this app’s ids', (_part: string, xml: string) => xml],
    ['PowerPoint’s ids', officeParts],
  ] as const)('are the same on every reading of the same parts: %s', async (_name, ids) => {
    const mine = await read(ids)
    expect(smartArt(mine).diagram!.foreign).toBeUndefined()
    expect(keys(mine)).toEqual(CHOICES)

    const matching = await read(both(ids, layoutAs('process1')))
    expect(smartArt(matching).diagram).toMatchObject({ foreign: true })
    expect(smartArt(matching).diagram!.cached).toBeUndefined()
    expect(keys(matching)).toEqual(CHOICES)
    // the choice in use, asked for again, leaves the same choice
    setDiagramColors(matching, 0, smartArt(matching).id, 'colorful')
    expect(keys(matching)).toEqual(CHOICES)

    const fromFile = await read(both(ids, layoutAs('process1'), nudged))
    expect(smartArt(fromFile).diagram).toMatchObject({ foreign: true, cached: true })
    expect(keys(fromFile)).toEqual(CHOICES)

    const textOnly = await read(both(ids, layoutAs('radial9'), nudged))
    expect(smartArt(textOnly).diagram).toMatchObject({ foreign: true, textOnly: true })
    expect(keys(textOnly)).toEqual(CHOICES)

    // laid out again by an edit, and read again from what was saved
    for (const o of [mine, matching, fromFile]) {
      expect(editDiagramNode(o, 0, smartArt(o).id, 'addAfter', [4], { text: 'Six' })).not.toBeNull()
      expect(keys(o)).toEqual(CHOICES)
      expect(keys(await openPptx(Buffer.from(await savePptx(o))))).toEqual(CHOICES)
    }
    expect(
      editDiagramNode(textOnly, 0, smartArt(textOnly).id, 'setText', [0], { text: 'Uno' }),
    ).not.toBeNull()
    expect(keys(textOnly)).toEqual(CHOICES)

    // another choice, then the first again: the keys follow the parts
    expect(setDiagramQuickStyle(mine, 0, smartArt(mine).id, 'cartoon')).not.toBeNull()
    expect(keys(mine)).toEqual({ colors: 'colorful', style: 'cartoon' })
    expect(setDiagramColors(fromFile, 0, smartArt(fromFile).id, 'accent3Range')).not.toBeNull()
    expect(keys(fromFile)).toEqual({ colors: 'accent3Range', style: 'intense' })
  })
})

describe('colours and a style on a diagram that holds a picture', () => {
  const picture = { bytes: solidPng(90, 30, [9, 9, 9]), ext: 'png' as const }
  const filled = (opened: OpenedPptx): number[] =>
    (smartArt(opened).diagram!.slots ?? []).filter((s) => s.filled).map((s) => s.path![0]!)
  const embeds = (opened: OpenedPptx): number =>
    opened.archive.readText(DRAWING)!.match(/r:embed="/g)?.length ?? 0

  it('this app’s own: the picture stays in its place through both', async () => {
    const opened = await openPptx(await createBlankPptx())
    const added = addDiagram(opened, 0, {
      layout: 'bendingPictureAccentList',
      items: ['One', 'Two', 'Three'],
      offset: BOX,
    })!
    expect(setDiagramPicture(opened, 0, added.elementId, [1], picture)).not.toBeNull()
    const data = () => /<a:blipFill>.*?<\/a:blipFill>/.exec(opened.archive.readText(DATA)!)![0]
    const before = data()
    expect(setDiagramColors(opened, 0, added.elementId, 'accent2Range')).not.toBeNull()
    expect(setDiagramQuickStyle(opened, 0, added.elementId, 'intense')).not.toBeNull()
    expect(smartArt(opened).diagram).toMatchObject({ colors: 'accent2Range', style: 'intense' })
    expect(filled(opened)).toEqual([1])
    expect(embeds(opened)).toBe(1)
    expect(data()).toBe(before)
    const again = await openPptx(Buffer.from(await savePptx(opened)))
    expect(filled(again)).toEqual([1])
    expect(await validatePptxParts(Buffer.from(await savePptx(again)))).toEqual([])
  })

  it('PowerPoint-made, in a picture layout this app has: both are taken and the picture stays', async () => {
    const made = await openPptx(await createBlankPptx())
    const added = addDiagram(made, 0, {
      layout: 'verticalPictureAccentList',
      items: ['One', 'Two', 'Three'],
      offset: BOX,
    })!
    setDiagramPicture(made, 0, added.elementId, [1], picture)
    for (const part of [DATA, LAYOUT])
      made.archive.entries.set(
        part,
        Buffer.from(
          made.archive
            .readText(part)!
            .split('urn:genoffice/officeart/layout/verticalPictureAccentList')
            .join(`${OFFICE_LAYOUT}vList3`),
        ),
      )
    const opened = await openPptx(Buffer.from(await savePptx(made)))
    const id = smartArt(opened).id
    expect(smartArt(opened).diagram).toMatchObject({
      foreign: true,
      layout: 'verticalPictureAccentList',
    })
    expect(filled(opened)).toEqual([1])
    expect(setDiagramColors(opened, 0, id, 'colorful')).not.toBeNull()
    expect(setDiagramQuickStyle(opened, 0, id, 'polished')).not.toBeNull()
    expect(smartArt(opened).diagram).toMatchObject({ colors: 'colorful', style: 'polished' })
    expect(filled(opened)).toEqual([1])
    expect(embeds(opened)).toBe(1)
    const again = await openPptx(Buffer.from(await savePptx(opened)))
    expect(filled(again)).toEqual([1])
    expect(readDgmPictures(again.archive.readText(DATA)!)).toHaveLength(1)
    expect(await validatePptxParts(Buffer.from(await savePptx(again)))).toEqual([])
  })
})
