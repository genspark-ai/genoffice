/**
 * What each gallery pick writes, against the XML PowerPoint writes for the same pick.
 * The expected strings are typed out here; nothing is read from a PowerPoint file.
 */
import { describe, expect, it } from 'vitest'
import {
  addElement,
  addPicture,
  createBlankPptx,
  formatPicture,
  openPptx,
  parseSlide,
  patchedElementXml,
  setElementEffects,
  setElementFont,
  setElementTextBodyProps,
  type PictureElement,
  type TextElement,
} from '@genoffice/pptx-engine'
import {
  accentColors,
  PRESETS,
  REFLECTION_PRESETS,
  reflectionPresetKey,
  SHADOW_PRESETS,
  shadowPresetKey,
  shapeEffectSections,
  TEXT_REFLECTION_PRESETS,
  textEffectSections,
  type EffectItem,
  type EffectPick,
  type EffectSection,
} from '../src/renderer/effect-presets'
import { PICTURE_STYLES } from '../src/renderer/picture-presets'
import { algnPoint } from '../src/renderer/konva-adapter'
import type { SetEffectsPatch } from '../src/shared/ipc'

const accents = accentColors(null)
const items = (sections: EffectSection[], id: EffectSection['id']): Record<string, EffectItem> =>
  Object.fromEntries(
    sections
      .find((s) => s.id === id)!
      .groups.flatMap((g) => g.items)
      .map((i) => [i.key, i]),
  )
const SHAPE = shapeEffectSections(accents)
const TEXT = textEffectSections(accents)

const part = (xml: string, tag: string) =>
  new RegExp(`<a:${tag}\\b(?:[^>]*/>|[^>]*>[\\s\\S]*?</a:${tag}>)`).exec(xml)?.[0] ?? ''
/** effectLst, scene3d and sp3d of a rectangle after the picks, in the order given */
async function shapeAfter(...picks: EffectPick[]) {
  const opened = await openPptx(await createBlankPptx())
  const slide = opened.deck.slides[0]!
  const el = addElement(slide, { kind: 'rect', offset: { x: 0, y: 0, cx: 914400, cy: 914400 } })
  for (const pick of picks)
    expect(setElementEffects(slide, el.id, pick as SetEffectsPatch)).toBe(true)
  const xml = el.anchor.originalXml
  return { fx: part(xml, 'effectLst'), scene: part(xml, 'scene3d'), sp3d: part(xml, 'sp3d'), el }
}
const blackAlpha = (pct: number) => `<a:srgbClr val="000000"><a:alpha val="${pct}000"/></a:srgbClr>`
const named = (pct?: number) =>
  pct ? `<a:prstClr val="black"><a:alpha val="${pct}000"/></a:prstClr>` : '<a:prstClr val="black"/>'
const FLAT = '<a:camera prst="orthographicFront"><a:rot lat="0" lon="0" rev="0"/></a:camera>'
const light = (rig: string, rev: number) =>
  `<a:lightRig rig="${rig}" dir="t"><a:rot lat="0" lon="0" rev="${rev}"/></a:lightRig>`
const outer = (attrs: string, color: string) =>
  `<a:effectLst><a:outerShdw ${attrs}>${color}</a:outerShdw></a:effectLst>`

describe("Shape Effects > Preset writes PowerPoint's twelve", () => {
  // [effectLst, scene3d inner, sp3d]; a preset with no shadow states an empty effectLst
  const EXPECTED: Array<[string, string, string]> = [
    [
      outer('blurRad="107950" dist="12700" dir="5400000" algn="ctr"', '<a:srgbClr val="000000"/>'),
      FLAT + light('soft', 0),
      '<a:sp3d contourW="44450" prstMaterial="matte"><a:bevelT w="63500" h="63500" prst="artDeco"/><a:contourClr><a:srgbClr val="FFFFFF"/></a:contourClr></a:sp3d>',
    ],
    [
      outer('blurRad="44450" dist="27940" dir="5400000" algn="ctr"', blackAlpha(32)),
      FLAT + light('balanced', 8700000),
      '<a:sp3d><a:bevelT w="190500" h="38100"/></a:sp3d>',
    ],
    [
      '<a:effectLst/>',
      FLAT + light('contrasting', 7800000),
      '<a:sp3d><a:bevelT w="139700" h="139700"/></a:sp3d>',
    ],
    [
      outer('blurRad="190500" dist="228600" dir="2700000" algn="ctr"', blackAlpha(30)),
      FLAT + light('glow', 4800000),
      '<a:sp3d prstMaterial="matte"><a:bevelT w="127000" h="63500"/></a:sp3d>',
    ],
    [
      outer('blurRad="149987" dist="250190" dir="8460000" algn="ctr"', blackAlpha(28)),
      FLAT + light('contrasting', 1500000),
      '<a:sp3d prstMaterial="metal"><a:bevelT w="88900" h="88900"/></a:sp3d>',
    ],
    [
      outer('blurRad="57785" dist="33020" dir="3180000" algn="ctr"', blackAlpha(30)),
      FLAT + light('brightRoom', 600000),
      '<a:sp3d prstMaterial="metal"><a:bevelT w="38100" h="57150" prst="angle"/></a:sp3d>',
    ],
    [
      '<a:effectLst/>',
      FLAT + light('glow', 14100000),
      '<a:sp3d prstMaterial="softEdge"><a:bevelT w="127000" prst="artDeco"/></a:sp3d>',
    ],
    [
      '<a:effectLst/>',
      FLAT + light('chilly', 18480000),
      '<a:sp3d prstMaterial="clear"><a:bevelT h="63500"/></a:sp3d>',
    ],
    [
      outer('blurRad="225425" dist="50800" dir="5220000" algn="ctr"', blackAlpha(33)),
      '<a:camera prst="perspectiveFront" fov="3300000"><a:rot lat="486000" lon="19530000" rev="174000"/></a:camera>' +
        light('harsh', 3000000),
      '<a:sp3d extrusionH="254000" contourW="19050"><a:bevelT w="82550" h="44450" prst="angle"/><a:bevelB w="82550" h="44450" prst="angle"/><a:contourClr><a:srgbClr val="FFFFFF"/></a:contourClr></a:sp3d>',
    ],
    [
      outer('blurRad="317500" dir="2700000" algn="ctr"', blackAlpha(43)),
      '<a:camera prst="perspectiveFront" fov="2700000"><a:rot lat="19086000" lon="19067999" rev="3108000"/></a:camera>' +
        light('threePt', 0),
      '<a:sp3d extrusionH="38100" prstMaterial="clear"><a:bevelT w="260350" h="50800" prst="softRound"/><a:bevelB prst="softRound"/></a:sp3d>',
    ],
    [
      outer('blurRad="127000" dist="38100" dir="2700000" algn="ctr"', blackAlpha(45)),
      '<a:camera prst="perspectiveFront" fov="2700000"><a:rot lat="20376000" lon="1938000" rev="20112001"/></a:camera>' +
        light('soft', 0),
      '<a:sp3d prstMaterial="translucentPowder"><a:bevelT w="203200" h="50800" prst="softRound"/></a:sp3d>',
    ],
    [
      outer(
        'blurRad="184150" dist="241300" dir="11520000" sx="110000" sy="110000" algn="ctr"',
        blackAlpha(18),
      ),
      '<a:camera prst="perspectiveFront" fov="5100000"><a:rot lat="0" lon="2100000" rev="0"/></a:camera>' +
        light('flood', 13800000),
      '<a:sp3d extrusionH="107950" prstMaterial="plastic"><a:bevelT w="82550" h="63500" prst="divot"/><a:bevelB/></a:sp3d>',
    ],
  ]

  it.each(EXPECTED.map((e, i) => [i + 1, ...e] as const))(
    'Preset %i',
    async (n, fx, scene, sp3d) => {
      const got = await shapeAfter(PRESETS[n - 1]!)
      expect(got.fx).toBe(fx)
      expect(got.scene).toBe(`<a:scene3d>${scene}</a:scene3d>`)
      expect(got.sp3d).toBe(sp3d)
      // the three follow one another, the effect list first
      expect(got.el.anchor.originalXml).toContain(`${fx}<a:scene3d>${scene}</a:scene3d>${sp3d}`)
    },
  )

  it('one preset over another leaves nothing of the first: 9 then 2 is exactly 2', async () => {
    const got = await shapeAfter(PRESETS[8]!, PRESETS[1]!)
    expect([got.fx, got.scene, got.sp3d]).toEqual([
      EXPECTED[1]![0],
      `<a:scene3d>${EXPECTED[1]![1]}</a:scene3d>`,
      EXPECTED[1]![2],
    ])
  })

  it('None takes the 3-D part away and keeps the shadow', async () => {
    const none = items(SHAPE, 'preset')['preset-none']!.effects
    const got = await shapeAfter(PRESETS[11]!, none)
    expect(got.fx).toBe(EXPECTED[11]![0])
    expect(got.scene).toBe('')
    expect(got.sp3d).toBe('')
    expect(got.el.scene3d).toBeUndefined()
  })

  it('a preset replaces the outer shadow and the 3-D part, and keeps glow, reflection and soft edges', async () => {
    const glow = items(SHAPE, 'glow')['glow-5-1']!.effects
    const reflection = items(SHAPE, 'reflection')['refl-half-0']!.effects
    const before: EffectPick = {
      ...glow,
      ...reflection,
      softEdge: 63500,
      shadow: { color: '#00000059', blurRad: 40000, dist: 23000, dirDeg: 90 },
    }
    const GLOW =
      '<a:glow rad="63500"><a:schemeClr val="accent1"><a:satMod val="175000"/><a:alpha val="40000"/></a:schemeClr></a:glow>'
    const REST =
      '<a:reflection blurRad="6350" stA="50000" endA="300" endPos="55000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/><a:softEdge rad="63500"/>'
    expect((await shapeAfter(before, PRESETS[2]!)).fx).toBe(
      `<a:effectLst>${GLOW}${REST}</a:effectLst>`,
    )
    expect((await shapeAfter(before, PRESETS[0]!)).fx).toBe(
      `<a:effectLst>${GLOW}<a:outerShdw blurRad="107950" dist="12700" dir="5400000" algn="ctr"><a:srgbClr val="000000"/></a:outerShdw>${REST}</a:effectLst>`,
    )
    expect((await shapeAfter(before, PRESETS[8]!)).fx).toBe(
      `<a:effectLst>${GLOW}<a:outerShdw blurRad="225425" dist="50800" dir="5220000" algn="ctr">${blackAlpha(33)}</a:outerShdw>${REST}</a:effectLst>`,
    )
  })

  it("Bevel > No Bevel after a preset keeps the preset's scene over an empty sp3d, and the shadow", async () => {
    const none = items(SHAPE, 'bevel')['bevel-none']!.effects
    const got = await shapeAfter(PRESETS[1]!, none)
    expect(got.el.anchor.originalXml).toContain(
      `${EXPECTED[1]![0]}<a:scene3d>${EXPECTED[1]![1]}</a:scene3d><a:sp3d/></p:spPr>`,
    )
    // the model keeps the same scene, with no bevel in it
    expect(got.el.scene3d).toMatchObject({ lightRig: 'balanced', cameraRot: { rev: 0 } })
    expect(got.el.scene3d?.bevelTop).toBeUndefined()
  })

  it('the gallery lists them in this order', () => {
    const list = Object.values(items(SHAPE, 'preset'))
    expect(list.slice(1).map((i) => i.effects)).toEqual([...PRESETS])
  })
})

describe('Shadow', () => {
  const shadow = items(SHAPE, 'shadow')
  const o = (attrs: string, pct = 40) =>
    `<a:effectLst><a:outerShdw ${attrs} rotWithShape="0">${named(pct)}</a:outerShdw></a:effectLst>`
  const inner = (attrs: string, pct?: number) =>
    `<a:effectLst><a:innerShdw ${attrs}>${named(pct)}</a:innerShdw></a:effectLst>`
  const EXPECTED: Record<string, string> = {
    r: o('blurRad="50800" dist="38100" algn="l"'),
    br: o('blurRad="50800" dist="38100" dir="2700000" algn="tl"'),
    b: o('blurRad="50800" dist="38100" dir="5400000" algn="t"'),
    bl: o('blurRad="50800" dist="38100" dir="8100000" algn="tr"'),
    l: o('blurRad="50800" dist="38100" dir="10800000" algn="r"'),
    tl: o('blurRad="50800" dist="38100" dir="13500000" algn="br"'),
    // Top states no anchor
    t: o('blurRad="50800" dist="38100" dir="16200000"'),
    tr: o('blurRad="50800" dist="38100" dir="18900000" algn="bl"'),
    center: o('blurRad="63500" sx="102000" sy="102000" algn="ctr"'),
    'in-tl': inner('blurRad="63500" dist="50800" dir="13500000"', 50),
    'in-t': inner('blurRad="63500" dist="50800" dir="16200000"', 50),
    'in-tr': inner('blurRad="63500" dist="50800" dir="18900000"', 50),
    'in-l': inner('blurRad="63500" dist="50800" dir="10800000"', 50),
    'in-center': inner('blurRad="114300"'),
    'in-r': inner('blurRad="63500" dist="50800"', 50),
    'in-bl': inner('blurRad="63500" dist="50800" dir="8100000"', 50),
    'in-b': inner('blurRad="63500" dist="50800" dir="5400000"', 50),
    'in-br': inner('blurRad="63500" dist="50800" dir="2700000"', 50),
    'p-ul': o('blurRad="76200" dir="13500000" sy="23000" kx="1200000" algn="br"', 20),
    'p-ur': o('blurRad="76200" dir="18900000" sy="23000" kx="-1200000" algn="bl"', 20),
    'p-b': o('blurRad="152400" dist="317500" dir="5400000" sx="90000" sy="-19000"', 15),
    'p-ll': o('blurRad="76200" dist="12700" dir="8100000" sy="-23000" kx="800400" algn="br"', 20),
    'p-lr': o('blurRad="76200" dist="12700" dir="2700000" sy="-23000" kx="-800400" algn="bl"', 20),
  }

  it.each(Object.entries(EXPECTED))('%s', async (key, xml) => {
    expect((await shapeAfter(shadow[`shadow-${key}`]!.effects)).fx).toBe(xml)
  })

  it('every preset of the table is covered', () => {
    expect(Object.keys(EXPECTED).sort()).toEqual(Object.keys(SHADOW_PRESETS).sort())
  })

  it('a shadow read back from the file is marked as the preset it is', async () => {
    for (const key of Object.keys(SHADOW_PRESETS)) {
      const { el } = await shapeAfter(shadow[`shadow-${key}`]!.effects)
      expect(shadowPresetKey(el.shadow), key).toBe(key)
    }
    expect(shadowPresetKey(null)).toBe('none')
  })

  it('the numbers an older build wrote, and a custom shadow, are no preset', () => {
    // Inside: Top Left as it used to be written, and the old Perspective: Below
    expect(shadowPresetKey({ inner: true, dirDeg: 45, dist: 50800, blurRad: 63500 })).toBe('in-br')
    expect(shadowPresetKey({ dirDeg: 90, dist: 76200, blurRad: 76200, sx: 1, sy: -0.23 })).toBe('')
    expect(shadowPresetKey({ dirDeg: 90, dist: 114300, blurRad: 76200, sy: -0.3, kxDeg: 20 })).toBe(
      '',
    )
    expect(shadowPresetKey({ dirDeg: 30, dist: 38100, blurRad: 50800 })).toBe('')
    // the old Offset: Center had no scale
    expect(shadowPresetKey({ dirDeg: 0, dist: 0, blurRad: 63500 })).toBe('')
  })
})

describe('Glow', () => {
  const glow = items(SHAPE, 'glow')
  const g = (rad: number, n: number) =>
    `<a:effectLst><a:glow rad="${rad}"><a:schemeClr val="accent${n}"><a:satMod val="175000"/><a:alpha val="40000"/></a:schemeClr></a:glow></a:effectLst>`

  it('writes the theme colour with its saturation, at the gallery sizes', async () => {
    expect((await shapeAfter(glow['glow-5-1']!.effects)).fx).toBe(g(63500, 1))
    expect((await shapeAfter(glow['glow-18-2']!.effects)).fx).toBe(g(228600, 2))
    expect((await shapeAfter(glow['glow-8-1']!.effects)).fx).toBe(g(101600, 1))
    expect((await shapeAfter(glow['glow-11-1']!.effects)).fx).toBe(g(139700, 1))
    expect((await shapeAfter(glow['glow-8-3']!.effects)).fx).toBe(g(101600, 3))
    expect((await shapeAfter(glow['glow-11-6']!.effects)).fx).toBe(g(139700, 6))
  })

  it('is drawn in the colour a reopen reads: the accent, more saturated', async () => {
    const { el } = await shapeAfter(glow['glow-5-1']!.effects)
    expect(el.glow?.radius).toBe(63500)
    expect(el.glow?.color).toMatch(/^#[0-9A-F]{6}66$/i)
    expect(el.glow?.color.slice(0, 7).toUpperCase()).not.toBe('#4472C4')
  })
})

describe('Reflection', () => {
  const r = (attrs: string) =>
    `<a:effectLst><a:reflection blurRad="6350" ${attrs} dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/></a:effectLst>`
  const EXPECTED: Record<string, string> = {
    'tight-0': r('stA="52000" endA="300" endPos="35000"'),
    'half-0': r('stA="50000" endA="300" endPos="55000"'),
    'full-0': r('stA="50000" endA="300" endPos="90000"'),
    'tight-4': r('stA="50000" endA="300" endPos="38500" dist="50800"'),
    'half-4': r('stA="50000" endA="300" endPos="55500" dist="50800"'),
    'full-4': r('stA="50000" endA="300" endPos="90000" dist="50800"'),
    'tight-8': r('stA="50000" endA="275" endPos="40000" dist="101600"'),
    'half-8': r('stA="50000" endA="300" endPos="55500" dist="101600"'),
    'full-8': r('stA="50000" endA="295" endPos="92000" dist="101600"'),
  }
  const refl = items(SHAPE, 'reflection')

  it.each(Object.entries(EXPECTED))('%s', async (key, xml) => {
    const { fx, el } = await shapeAfter(refl[`refl-${key}`]!.effects)
    expect(fx).toBe(xml)
    expect(reflectionPresetKey(el.reflection)).toBe(key)
  })

  it("has the nine, and an old build's values that differ are no preset", () => {
    expect(REFLECTION_PRESETS.map((p) => p.key)).toEqual(Object.keys(EXPECTED))
    expect(reflectionPresetKey(null)).toBe('none')
    // stA 52% with the offsets, as it used to be written
    expect(reflectionPresetKey({ startA: 0.52, endPos: 0.35, dist: 50800 })).toBe('')
    expect(reflectionPresetKey({ startA: 0.52, endPos: 0.9, dist: 101600 })).toBe('')
  })
})

describe('Bevel on a shape', () => {
  const SCENE =
    '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>'
  const EXPECTED: Record<string, string> = {
    circle: '<a:bevelT/>',
    relaxedInset: '<a:bevelT prst="relaxedInset"/>',
    cross: '<a:bevelT w="139700" prst="cross"/>',
    coolSlant: '<a:bevelT w="165100" prst="coolSlant"/>',
    angle: '<a:bevelT prst="angle"/>',
    softRound: '<a:bevelT w="152400" h="50800" prst="softRound"/>',
    convex: '<a:bevelT prst="convex"/>',
    slope: '<a:bevelT prst="slope"/>',
    divot: '<a:bevelT w="139700" h="139700" prst="divot"/>',
    riblet: '<a:bevelT w="101600" prst="riblet"/>',
    hardEdge: '<a:bevelT w="114300" prst="hardEdge"/>',
    artDeco: '<a:bevelT w="114300" prst="artDeco"/>',
  }
  const bevel = items(SHAPE, 'bevel')

  it.each(Object.entries(EXPECTED))('%s', async (prst, xml) => {
    const got = await shapeAfter(bevel[`bevel-${prst}`]!.effects)
    expect(got.scene).toBe(SCENE)
    expect(got.sp3d).toBe(`<a:sp3d>${xml}</a:sp3d>`)
  })

  it('None takes the scene with it', async () => {
    const got = await shapeAfter(bevel['bevel-convex']!.effects, bevel['bevel-none']!.effects)
    expect(got.scene + got.sp3d).toBe('')
  })
})

describe('Text Effects', () => {
  const NS = 'xmlns:a="a" xmlns:p="p"'
  const textSlide = () => {
    const slide = parseSlide({
      path: 'ppt/slides/slide1.xml',
      slideXml:
        `<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
        '<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>' +
        '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm></p:spPr>' +
        '<p:txBody><a:bodyPr wrap="none"><a:spAutoFit/></a:bodyPr><a:lstStyle/>' +
        '<a:p><a:r><a:rPr lang="en-US"/><a:t>word</a:t></a:r></a:p></p:txBody></p:sp>' +
        '</p:spTree></p:cSld></p:sld>',
      ctx: {},
    })
    return { slide, el: slide.elements[0] as TextElement }
  }
  const SCENE =
    '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>'
  // text bevels are half the shape ones, on a body 4.5 pt deep
  const BEVELS: Record<string, string> = {
    circle: '<a:bevelT w="38100" h="38100"/>',
    relaxedInset: '<a:bevelT w="38100" h="38100" prst="relaxedInset"/>',
    cross: '<a:bevelT w="69850" h="38100" prst="cross"/>',
    coolSlant: '<a:bevelT w="82550" h="38100" prst="coolSlant"/>',
    angle: '<a:bevelT w="38100" h="38100" prst="angle"/>',
    softRound: '<a:bevelT h="25400" prst="softRound"/>',
    convex: '<a:bevelT w="38100" h="38100" prst="convex"/>',
    slope: '<a:bevelT w="38100" h="38100" prst="slope"/>',
    divot: '<a:bevelT w="69850" h="69850" prst="divot"/>',
    riblet: '<a:bevelT w="50800" h="38100" prst="riblet"/>',
    hardEdge: '<a:bevelT w="57150" h="38100" prst="hardEdge"/>',
    artDeco: '<a:bevelT w="57150" h="38100" prst="artDeco"/>',
  }
  const bevel = items(TEXT, 'bevel')
  const body3d = ({ bevel: b, extrusion }: EffectPick) => ({
    text3d: {
      ...(b !== undefined ? { bevel: b } : {}),
      ...(extrusion !== undefined ? { extrusion } : {}),
    },
  })

  it.each(Object.entries(BEVELS))('Bevel %s on text', (prst, xml) => {
    const { slide, el } = textSlide()
    expect(setElementTextBodyProps(slide, el.id, body3d(bevel[`bevel-${prst}`]!.effects))).toBe(
      true,
    )
    expect(part(el.anchor.originalXml, 'bodyPr')).toBe(
      `<a:bodyPr wrap="none"><a:spAutoFit/>${SCENE}<a:sp3d extrusionH="57150">${xml}</a:sp3d></a:bodyPr>`,
    )
  })

  it('Bevel None takes the depth with the bevel', () => {
    const { slide, el } = textSlide()
    setElementTextBodyProps(slide, el.id, body3d(bevel['bevel-circle']!.effects))
    setElementTextBodyProps(slide, el.id, body3d(bevel['bevel-none']!.effects))
    expect(part(el.anchor.originalXml, 'bodyPr')).toBe(
      '<a:bodyPr wrap="none"><a:spAutoFit/></a:bodyPr>',
    )
  })

  it("shadow, glow and reflection go on the run, the reflection with text's own numbers", () => {
    const { slide, el } = textSlide()
    const { glow } = items(TEXT, 'glow')['glow-5-1']!.effects
    const { shadow } = items(TEXT, 'shadow')['shadow-br']!.effects
    const { reflection } = items(TEXT, 'reflection')['refl-tight-0']!.effects
    expect(setElementFont(slide, el.id, { glow, shadow, reflection })).toBe(true)
    expect(part(patchedElementXml(el), 'effectLst')).toBe(
      '<a:effectLst>' +
        '<a:glow rad="63500"><a:schemeClr val="accent1"><a:satMod val="175000"/><a:alpha val="40000"/></a:schemeClr></a:glow>' +
        '<a:outerShdw blurRad="50800" dist="38100" dir="2700000" algn="tl" rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw>' +
        '<a:reflection blurRad="6350" stA="55000" endA="300" endPos="45500" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>' +
        '</a:effectLst>',
    )
  })

  const tr = (attrs: string) =>
    `<a:effectLst><a:reflection blurRad="6350" ${attrs} dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/></a:effectLst>`
  const TEXT_REFLECTIONS: Record<string, string> = {
    'tight-0': tr('stA="55000" endA="300" endPos="45500"'),
    'half-0': tr('stA="60000" endA="900" endPos="58000"'),
    'full-0': tr('stA="55000" endA="50" endPos="85000"'),
    'tight-4': tr('stA="50000" endA="300" endPos="50000" dist="29997"'),
    'half-4': tr('stA="60000" endA="900" endPos="60000" dist="29997"'),
    'full-4': tr('stA="55000" endA="50" endPos="85000" dist="29997"'),
    'tight-8': tr('stA="50000" endA="300" endPos="50000" dist="60007"'),
    'half-8': tr('stA="60000" endA="900" endPos="60000" dist="60007"'),
    'full-8': tr('stA="55000" endA="50" endPos="85000" dist="60007"'),
  }

  it.each(Object.entries(TEXT_REFLECTIONS))('Reflection %s on text', (key, xml) => {
    const { slide, el } = textSlide()
    const { reflection } = items(TEXT, 'reflection')[`refl-${key}`]!.effects
    expect(setElementFont(slide, el.id, { reflection })).toBe(true)
    expect(part(patchedElementXml(el), 'effectLst')).toBe(xml)
  })

  it('text has all nine, under the same names and in the same order as a shape', () => {
    expect(TEXT_REFLECTION_PRESETS.map((p) => p.key)).toEqual(Object.keys(TEXT_REFLECTIONS))
    expect(TEXT_REFLECTION_PRESETS.map((p) => [p.kind, p.offsetPt])).toEqual(
      REFLECTION_PRESETS.map((p) => [p.kind, p.offsetPt]),
    )
  })
})

describe('Picture styles', () => {
  const PNG = Uint8Array.from(
    Buffer.from(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
      'base64',
    ),
  )
  /** what follows the geometry in the picture's spPr */
  async function styled(key: string) {
    const opened = await openPptx(await createBlankPptx())
    const added = addPicture(opened, opened.deck.slides[0]!, {
      bytes: PNG,
      ext: 'png',
      offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
    })!
    const r = formatPicture(opened, 0, added.id, {
      style: PICTURE_STYLES.find((p) => p.key === key)!.style,
    })!
    const pic = r.slide.elements.find((e) => e.id === r.elementId) as PictureElement
    return /<\/a:prstGeom>(.*)<\/p:spPr>/s.exec(pic.anchor.originalXml)![1]
  }
  const ln = (attrs: string, color: string, rest = '<a:miter lim="800000"/>') =>
    `<a:ln ${attrs}><a:solidFill><a:srgbClr val="${color}"/></a:solidFill>${rest}</a:ln>`
  const NO_LINE = '<a:ln><a:noFill/></a:ln>'
  const mat = (color: string, shade: number) =>
    `<a:solidFill><a:srgbClr val="${color}"><a:shade val="${shade}"/></a:srgbClr></a:solidFill>`
  const WHITE_MAT = mat('FFFFFF', 85000)
  const sh = (attrs: string, pct: number, color = '000000') =>
    `<a:effectLst><a:outerShdw ${attrs} rotWithShape="0"><a:srgbClr val="${color}"><a:alpha val="${pct}000"/></a:srgbClr></a:outerShdw></a:effectLst>`
  const twoPt = (rev: number) =>
    `<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="twoPt" dir="t"><a:rot lat="0" lon="0" rev="${rev}"/></a:lightRig></a:scene3d>`
  const RAISED =
    twoPt(7200000) +
    '<a:sp3d><a:bevelT w="25400" h="19050"/><a:contourClr><a:srgbClr val="FFFFFF"/></a:contourClr></a:sp3d>'
  const DASH = '<a:prstDash val="solid"/><a:miter lim="800000"/>'
  const INNER =
    '<a:effectLst><a:innerShdw blurRad="76200"><a:srgbClr val="000000"/></a:innerShdw></a:effectLst>'
  const SOFT = '<a:effectLst><a:softEdge rad="112500"/></a:effectLst>'
  const threePt = (camera: string, rev: number) =>
    `<a:scene3d>${camera}<a:lightRig rig="threePt" dir="t"><a:rot lat="0" lon="0" rev="${rev}"/></a:lightRig></a:scene3d>`
  const metal = (rev: number, walls: string) =>
    threePt('<a:camera prst="perspectiveFront" fov="5400000"/>', rev) +
    `<a:sp3d extrusionH="25400"><a:bevelT w="304800" h="152400" prst="hardEdge"/><a:extrusionClr><a:srgbClr val="${walls}"/></a:extrusionClr></a:sp3d>`
  const reflected = (stA: number) =>
    `<a:effectLst><a:reflection blurRad="12700" stA="${stA}" endPos="28000" dist="5000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/></a:effectLst>` +
    threePt('<a:camera prst="orthographicFront"/>', 2700000)
  // in the file's order: the mat, the outline, the effects, the scene, the 3-D shape
  const EXPECTED: Record<string, string> = {
    simpleWhite:
      WHITE_MAT +
      ln('w="88900" cap="sq"', 'FFFFFF') +
      sh('blurRad="55000" dist="18000" dir="5400000" algn="tl"', 40) +
      RAISED,
    beveledMatteWhite:
      WHITE_MAT +
      ln('w="190500" cap="rnd"', 'FFFFFF', '') +
      sh('blurRad="50000" algn="tl"', 41) +
      twoPt(7800000) +
      '<a:sp3d contourW="6350"><a:bevelT w="50800" h="16510"/><a:contourClr><a:srgbClr val="C0C0C0"/></a:contourClr></a:sp3d>',
    metalFrame:
      ln('w="190500" cap="sq"', 'C8C6BD', DASH) +
      sh('blurRad="254000" algn="bl"', 43) +
      metal(2100000, '000000'),
    dropShadow:
      NO_LINE + sh('blurRad="292100" dist="139700" dir="2700000" algn="tl"', 65, '333333'),
    reflectedRounded:
      WHITE_MAT +
      NO_LINE +
      '<a:effectLst><a:reflection blurRad="12700" stA="38000" endPos="28000" dist="5000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/></a:effectLst>',
    softEdge: NO_LINE + SOFT,
    doubleBlack: ln('w="228600" cap="sq" cmpd="thickThin"', '000000', DASH) + INNER,
    thickMatteBlack:
      mat('000000', 95000) +
      ln('w="444500" cap="sq"', '000000') +
      sh('blurRad="254000" dist="190500" dir="2700000" sy="90000" algn="bl"', 40),
    simpleBlack:
      ln('w="38100" cap="sq"', '000000', DASH) +
      sh('blurRad="50800" dist="38100" dir="2700000" algn="tl"', 43),
    beveledOvalBlack:
      ln('w="63500" cap="rnd"', '333333', '') +
      sh('blurRad="381000" dist="292100" dir="5400000" sx="-80000" sy="-18000"', 22) +
      '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="contrasting" dir="t"><a:rot lat="0" lon="0" rev="3000000"/></a:lightRig></a:scene3d>' +
      '<a:sp3d contourW="7620"><a:bevelT w="95250" h="31750"/><a:contourClr><a:srgbClr val="333333"/></a:contourClr></a:sp3d>',
    compoundBlack: ln('w="88900" cap="sq" cmpd="thickThin"', '000000', DASH) + INNER,
    moderateBlack:
      ln('w="127000" cap="sq"', '000000') +
      sh('blurRad="57150" dist="50800" dir="2700000" algn="tl"', 40),
    centerShadow: NO_LINE + sh('blurRad="190500" algn="tl"', 70),
    roundedDiagonalWhite: ln('w="88900" cap="sq"', 'FFFFFF') + sh('blurRad="254000" algn="tl"', 43),
    snipDiagonalWhite:
      WHITE_MAT + ln('w="88900" cap="sq"', 'FFFFFF') + sh('blurRad="88900" algn="tl"', 45) + RAISED,
    moderateWhite:
      WHITE_MAT +
      ln('w="190500" cap="sq"', 'FFFFFF') +
      sh('blurRad="55000" dist="18000" dir="5400000" algn="tl"', 40) +
      RAISED,
    rotatedWhite:
      WHITE_MAT +
      ln('w="190500" cap="sq"', 'FFFFFF') +
      sh('blurRad="65000" dist="50800" dir="12900000" kx="195000" ky="145000" algn="tl"', 30) +
      '<a:scene3d><a:camera prst="orthographicFront"><a:rot lat="0" lon="0" rev="360000"/></a:camera><a:lightRig rig="twoPt" dir="t"><a:rot lat="0" lon="0" rev="7200000"/></a:lightRig></a:scene3d>' +
      '<a:sp3d contourW="12700"><a:bevelT w="25400" h="19050"/><a:contourClr><a:srgbClr val="969696"/></a:contourClr></a:sp3d>',
    perspectiveShadowWhite:
      ln('w="127000" cap="rnd"', 'FFFFFF', '') +
      sh(
        'blurRad="76200" dist="95250" dir="10500000" sx="97000" sy="23000" kx="900000" algn="br"',
        20,
      ) +
      twoPt(7800000) +
      '<a:sp3d contourW="6350"><a:bevelT w="50800" h="16510"/><a:contourClr><a:srgbClr val="C0C0C0"/></a:contourClr></a:sp3d>',
    relaxedPerspectiveWhite:
      WHITE_MAT +
      ln('w="101600" cap="sq"', 'FDFDFD') +
      sh(
        'blurRad="57150" dist="37500" dir="7560000" sy="98000" kx="110000" ky="200000" algn="tl"',
        20,
      ) +
      '<a:scene3d><a:camera prst="perspectiveRelaxed"><a:rot lat="18960000" lon="0" rev="0"/></a:camera><a:lightRig rig="twoPt" dir="t"><a:rot lat="0" lon="0" rev="7200000"/></a:lightRig></a:scene3d>' +
      '<a:sp3d prstMaterial="matte"><a:bevelT w="22860" h="12700"/><a:contourClr><a:srgbClr val="FFFFFF"/></a:contourClr></a:sp3d>',
    softEdgeOval: NO_LINE + SOFT,
    bevelRectangle:
      NO_LINE +
      sh('blurRad="76200" dist="38100" dir="7800000" algn="tl"', 40) +
      '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="contrasting" dir="t"><a:rot lat="0" lon="0" rev="4200000"/></a:lightRig></a:scene3d>' +
      '<a:sp3d prstMaterial="plastic"><a:bevelT w="381000" h="114300" prst="relaxedInset"/><a:contourClr><a:srgbClr val="969696"/></a:contourClr></a:sp3d>',
    bevelPerspective:
      NO_LINE +
      sh(
        'blurRad="152400" dist="12000" dir="900000" sy="98000" kx="110000" ky="200000" algn="tl"',
        30,
      ) +
      '<a:scene3d><a:camera prst="perspectiveRelaxed"><a:rot lat="19800000" lon="1200000" rev="20820000"/></a:camera><a:lightRig rig="threePt" dir="t"/></a:scene3d>' +
      '<a:sp3d contourW="6350" prstMaterial="matte"><a:bevelT w="101600" h="101600"/><a:contourClr><a:srgbClr val="969696"/></a:contourClr></a:sp3d>',
    reflectedPerspectiveRight:
      NO_LINE +
      '<a:effectLst><a:reflection blurRad="12700" stA="30000" endPos="30000" dist="5000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/></a:effectLst>' +
      '<a:scene3d><a:camera prst="perspectiveContrastingLeftFacing"><a:rot lat="300000" lon="19800000" rev="0"/></a:camera><a:lightRig rig="threePt" dir="t"><a:rot lat="0" lon="0" rev="2700000"/></a:lightRig></a:scene3d>' +
      '<a:sp3d><a:bevelT w="63500" h="50800"/></a:sp3d>',
    bevelPerspectiveLeftWhite:
      WHITE_MAT +
      ln('w="190500" cap="rnd"', 'FFFFFF', '') +
      sh('blurRad="36195" dist="12700" dir="11400000" algn="tl"', 33) +
      '<a:scene3d><a:camera prst="perspectiveContrastingLeftFacing"><a:rot lat="540000" lon="2100000" rev="0"/></a:camera><a:lightRig rig="soft" dir="t"/></a:scene3d>' +
      '<a:sp3d contourW="12700" prstMaterial="matte"><a:bevelT w="63500" h="50800"/><a:contourClr><a:srgbClr val="C0C0C0"/></a:contourClr></a:sp3d>',
    reflectedBevelBlack:
      '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>' +
      ln('w="76200" cap="sq"', '292929') +
      reflected(28000) +
      '<a:sp3d><a:bevelT h="38100"/><a:contourClr><a:srgbClr val="C0C0C0"/></a:contourClr></a:sp3d>',
    reflectedBevelWhite:
      '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>' +
      ln('w="76200" cap="sq"', 'EAEAEA') +
      reflected(33000) +
      '<a:sp3d contourW="6350"><a:bevelT h="38100"/><a:contourClr><a:srgbClr val="C0C0C0"/></a:contourClr></a:sp3d>',
    metalRounded:
      ln('w="190500" cap="rnd"', 'C8C6BD', '<a:prstDash val="solid"/>') +
      sh('blurRad="101600" dist="50800" dir="7200000" algn="tl"', 45) +
      metal(19200000, 'FFFFFF'),
    metalOval:
      ln('w="190500" cap="rnd"', 'C8C6BD', '<a:prstDash val="solid"/>') +
      '<a:effectLst><a:outerShdw blurRad="127000" algn="bl" rotWithShape="0"><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>' +
      metal(19200000, '000000'),
  }

  it.each(Object.entries(EXPECTED))('%s', async (key, tail) => {
    expect(await styled(key)).toBe(tail)
  })

  it('every style of the gallery is covered', () => {
    expect(Object.keys(EXPECTED)).toEqual(PICTURE_STYLES.map((p) => p.key))
  })

  it('a style over another leaves no mat, frame or raised edge of the first', async () => {
    const opened = await openPptx(await createBlankPptx())
    const added = addPicture(opened, opened.deck.slides[0]!, {
      bytes: PNG,
      ext: 'png',
      offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
    })!
    const style = (key: string) => PICTURE_STYLES.find((p) => p.key === key)!.style
    const first = formatPicture(opened, 0, added.id, { style: style('simpleWhite') })!
    const second = formatPicture(opened, 0, first.elementId, { style: style('softEdge') })!
    const pic = second.slide.elements.find((e) => e.id === second.elementId) as PictureElement
    expect(/<\/a:prstGeom>(.*)<\/p:spPr>/s.exec(pic.anchor.originalXml)![1]).toBe(NO_LINE + SOFT)
    const reset = formatPicture(opened, 0, second.elementId, { reset: true })!
    const bare = reset.slide.elements.find((e) => e.id === reset.elementId) as PictureElement
    expect(/<\/a:prstGeom>(.*)<\/p:spPr>/s.exec(bare.anchor.originalXml)![1]).toBe('')
  })
})

describe('a 3-D picture style under another style', () => {
  it('leaves no camera, depth, wall colour or bevel behind, and reads back what it wrote', async () => {
    const opened = await openPptx(await createBlankPptx())
    const added = addPicture(opened, opened.deck.slides[0]!, {
      bytes: Uint8Array.from(
        Buffer.from(
          'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
          'base64',
        ),
      ),
      ext: 'png',
      offset: { x: 0, y: 0, cx: 914400, cy: 914400 },
    })!
    const style = (key: string) => PICTURE_STYLES.find((p) => p.key === key)!.style
    const metal = formatPicture(opened, 0, added.id, { style: style('metalFrame') })!
    const framed = metal.slide.elements.find((e) => e.id === metal.elementId) as PictureElement
    expect(framed.scene3d).toMatchObject({
      cameraPreset: 'perspectiveFront',
      cameraFov: 5400000,
      extrusionEmu: 25400,
      extrusionColor: '#000000',
      bevelTop: { wEmu: 304800, hEmu: 152400, preset: 'hardEdge' },
    })
    const plain = formatPicture(opened, 0, metal.elementId, { style: style('dropShadow') })!
    const pic = plain.slide.elements.find((e) => e.id === plain.elementId) as PictureElement
    expect(pic.anchor.originalXml).not.toMatch(/scene3d|sp3d|extrusionClr/)
    expect(pic.scene3d).toBeUndefined()
  })
})

describe('where a scaled shadow is anchored', () => {
  it("'ctr' is the middle of the box, not its top right", () => {
    expect(algnPoint('ctr', 200, 100)).toEqual([100, 50])
    expect(algnPoint('tl', 200, 100)).toEqual([0, 0])
    expect(algnPoint('br', 200, 100)).toEqual([200, 100])
    expect(algnPoint('t', 200, 100)).toEqual([100, 0])
    expect(algnPoint(undefined, 200, 100)).toEqual([100, 100])
  })
})
