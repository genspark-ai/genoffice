/** setElementEffects: <a:effectLst> shadow/glow/softEdge byte surgery. */
import { describe, it, expect } from 'vitest'
import {
  addElement,
  appendRawElements,
  createBlankPptx,
  findGroupMember,
  groupElements,
  openPptx,
  parseSlide,
  savePptx,
  setElementEffects,
  setGroupChildEffects,
  setGroupChildFont,
} from '../src/index'
import type {
  GroupElement,
  PictureElement,
  ShadowEffect,
  GlowEffect,
  TextElement,
} from '../src/types'

type EffectsElement = TextElement & { shadow?: ShadowEffect; glow?: GlowEffect; softEdge?: number }

async function shapeSlide() {
  const opened = await openPptx(await createBlankPptx())
  const slide = opened.deck.slides[0]!
  const el = addElement(slide, {
    kind: 'rect',
    offset: { x: 0, y: 0, cx: 1000, cy: 1000 },
  })
  return { slide, el: el as EffectsElement }
}

describe('setElementEffects', () => {
  it('writes an outer shadow with alpha color and mirrors the model', async () => {
    const { slide, el } = await shapeSlide()
    expect(
      setElementEffects(slide, el.id, {
        shadow: { color: '#00000066', blurRad: 50800, dist: 38100, dirDeg: 45 },
      }),
    ).toBe(true)
    const xml = el.anchor.originalXml
    expect(xml).toMatch(
      /<a:effectLst><a:outerShdw blurRad="50800" dist="38100" dir="2700000" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"\/><\/a:srgbClr><\/a:outerShdw><\/a:effectLst>/,
    )
    expect(el.shadow).toEqual({ color: '#00000066', blurRad: 50800, dist: 38100, dirDeg: 45 })
  })

  it('glow and softEdge coexist with the shadow in schema order', async () => {
    const { slide, el } = await shapeSlide()
    setElementEffects(slide, el.id, {
      shadow: { color: '#000000', blurRad: 0, dist: 0, dirDeg: 0 },
    })
    setElementEffects(slide, el.id, { glow: { color: '#FF0000', radius: 63500 } })
    setElementEffects(slide, el.id, { softEdge: 127000 })
    const xml = el.anchor.originalXml
    const lst = /<a:effectLst>([\s\S]*?)<\/a:effectLst>/.exec(xml)?.[1] ?? ''
    // schema order: glow < outerShdw < softEdge
    expect(lst.indexOf('<a:glow')).toBeGreaterThanOrEqual(0)
    expect(lst.indexOf('<a:glow')).toBeLessThan(lst.indexOf('<a:outerShdw'))
    expect(lst.indexOf('<a:outerShdw')).toBeLessThan(lst.indexOf('<a:softEdge'))
    expect(el.glow).toEqual({ color: '#FF0000', radius: 63500 })
    expect((el as { softEdge?: number }).softEdge).toBe(127000)
  })

  it('null clears one effect and removes an emptied effectLst entirely', async () => {
    const { slide, el } = await shapeSlide()
    setElementEffects(slide, el.id, {
      shadow: { color: '#000000', blurRad: 1000, dist: 1000, dirDeg: 90 },
      glow: { color: '#00FF00', radius: 1000 },
    })
    expect(setElementEffects(slide, el.id, { glow: null })).toBe(true)
    expect(el.anchor.originalXml).not.toMatch(/<a:glow/)
    expect(el.anchor.originalXml).toMatch(/<a:outerShdw/)
    expect(el.glow).toBeUndefined()
    expect(setElementEffects(slide, el.id, { shadow: null })).toBe(true)
    expect(el.anchor.originalXml).not.toMatch(/<a:effectLst/)
    expect(el.shadow).toBeUndefined()
  })

  it('inner: true writes <a:innerShdw> and switching kinds replaces the other', async () => {
    const { slide, el } = await shapeSlide()
    setElementEffects(slide, el.id, {
      shadow: { color: '#00000080', blurRad: 63500, dist: 50800, dirDeg: 45, inner: true },
    })
    expect(el.anchor.originalXml).toMatch(
      /<a:innerShdw blurRad="63500" dist="50800" dir="2700000">/,
    )
    expect(el.anchor.originalXml).not.toMatch(/outerShdw|rotWithShape/)
    expect(el.shadow).toMatchObject({ inner: true, dirDeg: 45 })
    setElementEffects(slide, el.id, {
      shadow: { color: '#000000', blurRad: 0, dist: 0, dirDeg: 0 },
    })
    expect(el.anchor.originalXml).toMatch(/<a:outerShdw/)
    expect(el.anchor.originalXml).not.toMatch(/innerShdw/)
    expect(el.shadow?.inner).toBeUndefined()
  })

  it('perspective attributes serialize in schema order with scale/skew units', async () => {
    const { slide, el } = await shapeSlide()
    setElementEffects(slide, el.id, {
      shadow: {
        color: '#0000003b',
        blurRad: 152400,
        dist: 317500,
        dirDeg: 90,
        sx: 0.9,
        sy: -0.19,
        kxDeg: -20,
        algn: 'bl',
      },
    })
    expect(el.anchor.originalXml).toMatch(
      /<a:outerShdw blurRad="152400" dist="317500" dir="5400000" sx="90000" sy="-19000" kx="-1200000" algn="bl" rotWithShape="0">/,
    )
    expect(el.shadow).toMatchObject({ sx: 0.9, sy: -0.19, kxDeg: -20, algn: 'bl' })
  })

  it('a full-opacity color writes no alpha child; dir normalizes into 0..360°', async () => {
    const { slide, el } = await shapeSlide()
    setElementEffects(slide, el.id, {
      shadow: { color: '#123456', blurRad: 0, dist: 0, dirDeg: -90 },
    })
    const xml = el.anchor.originalXml
    expect(xml).toMatch(/<a:srgbClr val="123456"\/>/)
    expect(xml).not.toMatch(/<a:alpha/)
    expect(xml).toMatch(/dir="16200000"/) // -90° → 270°
  })
})

describe('setElementEffects reflection', () => {
  it('writes <a:reflection> with flip/fade attrs, mirrors the model, and clears', async () => {
    const { slide, el } = await shapeSlide()
    setElementEffects(slide, el.id, {
      reflection: { blurRad: 6350, startA: 0.52, endPos: 0.35, dist: 50800 },
    })
    expect(el.anchor.originalXml).toMatch(
      /<a:reflection blurRad="6350" stA="52000" endA="300" endPos="35000" dist="50800" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"\/>/,
    )
    expect((el as { reflection?: object }).reflection).toEqual({
      blurRad: 6350,
      startA: 0.52,
      endPos: 0.35,
      dist: 50800,
      endA: 0.003,
    })
    // Coexists with a shadow in schema order (glow < innerShdw/outerShdw < reflection < softEdge)
    setElementEffects(slide, el.id, {
      shadow: { color: '#000000', blurRad: 0, dist: 0, dirDeg: 0 },
    })
    const lst = /<a:effectLst>([\s\S]*?)<\/a:effectLst>/.exec(el.anchor.originalXml)?.[1] ?? ''
    expect(lst.indexOf('<a:outerShdw')).toBeLessThan(lst.indexOf('<a:reflection'))
    setElementEffects(slide, el.id, { reflection: null })
    expect(el.anchor.originalXml).not.toMatch(/<a:reflection/)
    expect((el as { reflection?: object }).reflection).toBeUndefined()
  })
})

describe('setGroupChildEffects', () => {
  it('patches the child inside the group bytes, mirrors the model, and leaves its sibling', async () => {
    const opened = await openPptx(await createBlankPptx())
    const add = (x: number) =>
      addElement(opened.deck.slides[0]!, {
        kind: 'rect',
        offset: { x, y: 0, cx: 1000, cy: 1000 },
      }).id
    const { groupId, slide } = groupElements(opened, 0, [add(0), add(2000)])!
    const grp = slide.elements.find((e) => e.id === groupId) as GroupElement
    const child = grp.children[1]!
    expect(
      setGroupChildEffects(slide, groupId, child.id, {
        reflection: { blurRad: 6350, startA: 0.52, endPos: 0.9, dist: 101600 },
        glow: { color: '#FFC000', radius: 63500 },
      }),
    ).toBe(true)
    expect(grp.anchor.originalXml.match(/<a:effectLst>/g)).toHaveLength(1)
    expect(grp.anchor.originalXml).toMatch(
      /<a:effectLst><a:glow rad="63500">.*<\/a:glow><a:reflection blurRad="6350" stA="52000" endA="300" endPos="90000" dist="101600"/,
    )
    expect((child as TextElement).reflection).toMatchObject({ endPos: 0.9, dist: 101600 })
    expect((grp.children[0] as TextElement).reflection).toBeUndefined()

    expect(setGroupChildEffects(slide, groupId, child.id, { reflection: null, glow: null })).toBe(
      true,
    )
    expect(grp.anchor.originalXml).not.toContain('a:effectLst')
    expect(setGroupChildEffects(slide, groupId, 'e_nope', { glow: null })).toBe(false)
  })
})

const XFRM =
  '<a:xfrm><a:off x="0" y="0"/><a:ext cx="1000" cy="1000"/>' +
  '<a:chOff x="0" y="0"/><a:chExt cx="1000" cy="1000"/></a:xfrm>'
const member = (id: number) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
  '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="500" cy="500"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
  '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>word</a:t></a:r></a:p></p:txBody></p:sp>'
const grp = (id: number, inner: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr>${XFRM}</p:grpSpPr>${inner}</p:grpSp>`
// a shape, then a group of two, inside one group
const NESTED_GROUP = grp(20, member(21) + grp(22, member(23) + member(24)))

describe('a member of a group inside a group', () => {
  it('takes effects and a font colour inside the outer group bytes, and both survive a save', async () => {
    const opened = await openPptx(await createBlankPptx())
    const { slide, elementIds } = appendRawElements(opened, 0, [NESTED_GROUP])!
    const groupId = elementIds[0]!
    const outer = slide.elements.find((e) => e.id === groupId) as GroupElement
    const sub = outer.children.find((c) => c.type === 'group') as GroupElement
    const deep = sub.children[1] as TextElement

    expect(findGroupMember(slide, groupId, deep.id)?.chain.map((e) => e.id)).toEqual([
      sub.id,
      deep.id,
    ])
    expect(
      setGroupChildEffects(slide, groupId, deep.id, { glow: { color: '#FFC000', radius: 63500 } }),
    ).toBe(true)
    expect(setGroupChildFont(slide, groupId, deep.id, { color: '#C00000' })).toBe(true)
    expect(outer.anchor.originalXml.match(/<a:glow rad="63500">/g)).toHaveLength(1)
    expect(outer.anchor.originalXml.match(/<a:srgbClr val="C00000"\/>/g)).toHaveLength(1)
    expect(deep.glow).toBeTruthy()
    expect((sub.children[0] as TextElement).glow).toBeUndefined()
    expect(setGroupChildEffects(slide, groupId, 'e_nope', { glow: null })).toBe(false)

    const again = await openPptx(await savePptx(opened))
    const reGroup = again.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
    const reSub = reGroup.children.find((c) => c.type === 'group') as GroupElement
    const reDeep = reSub.children[1] as TextElement
    expect(reDeep.glow).toEqual({ color: '#FFC000', radius: 63500 })
    expect(reDeep.text!.paragraphs[0]!.runs[0]!.color).toBe('#C00000')
    expect((reSub.children[0] as TextElement).glow).toBeUndefined()
  })
})

describe('a reflection as PowerPoint writes it on a picture', () => {
  it('is read with its fade, size and offset', () => {
    const NS =
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"'
    const slideXml =
      `<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>` +
      '<p:pic><p:nvPicPr><p:cNvPr id="4" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
      '<p:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      '<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:effectLst>' +
      '<a:reflection blurRad="6350" stA="50000" endA="300" endPos="55500" dist="50800" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>' +
      '</a:effectLst></p:spPr></p:pic></p:spTree></p:cSld></p:sld>'
    const pic = parseSlide({ path: 'ppt/slides/slide1.xml', slideXml, ctx: {} })
      .elements[0] as PictureElement
    expect(pic.reflection).toEqual({
      blurRad: 6350,
      startA: 0.5,
      endPos: 0.555,
      dist: 50800,
      endA: 0.003,
    })
  })
})

describe('the forms PowerPoint writes', () => {
  const lst = (xml: string) => /<a:effectLst>([\s\S]*?)<\/a:effectLst>/.exec(xml)?.[1] ?? ''

  it('a whole-percent alpha is written as that percent, any other byte as it is', async () => {
    const { slide, el } = await shapeSlide()
    const shadow = (color: string) => {
      setElementEffects(slide, el.id, { shadow: { color, blurRad: 0, dist: 0, dirDeg: 0 } })
      return /<a:alpha val="(\d+)"/.exec(el.anchor.originalXml)?.[1]
    }
    expect(shadow('#0000004D')).toBe('30000')
    expect(shadow('#00000080')).toBe('50000')
    expect(shadow('#00000026')).toBe('15000')
    expect(shadow('#00000066')).toBe('40000')
    // 0x01 is no whole percent
    expect(shadow('#00000001')).toBe('392')
  })

  it('leaves a direction of 0 out, names black on request, and can turn with the shape', async () => {
    const { slide, el } = await shapeSlide()
    setElementEffects(slide, el.id, {
      shadow: { color: '#00000066', blurRad: 63500, dist: 0, dirDeg: 0, blackAsPreset: true },
    })
    expect(lst(el.anchor.originalXml)).toBe(
      '<a:outerShdw blurRad="63500" rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw>',
    )
    // a colour that is not black keeps its value
    setElementEffects(slide, el.id, {
      shadow: {
        color: '#FF0000',
        blurRad: 0,
        dist: 12700,
        dirDeg: 90,
        blackAsPreset: true,
        rotWithShape: true,
      },
    })
    expect(lst(el.anchor.originalXml)).toBe(
      '<a:outerShdw dist="12700" dir="5400000"><a:srgbClr val="FF0000"/></a:outerShdw>',
    )
  })

  it('a glow in a theme colour keeps the theme link, and the model draws it saturated', async () => {
    const { slide, el } = await shapeSlide()
    setElementEffects(slide, el.id, {
      glow: { color: '#4472C466', radius: 63500, scheme: 'accent1' },
    })
    expect(lst(el.anchor.originalXml)).toBe(
      '<a:glow rad="63500"><a:schemeClr val="accent1"><a:satMod val="175000"/><a:alpha val="40000"/></a:schemeClr></a:glow>',
    )
    expect(el.glow!.color).toMatch(/^#[0-9A-Fa-f]{6}66$/)
    expect(el.glow!.color.slice(0, 7).toUpperCase()).not.toBe('#4472C4')
    setElementEffects(slide, el.id, { glow: { color: '#FF0000', radius: 12700 } })
    expect(lst(el.anchor.originalXml)).toBe(
      '<a:glow rad="12700"><a:srgbClr val="FF0000"/></a:glow>',
    )
  })

  it('a reflection states its end opacity, 0.3% unless told, and none at 0', async () => {
    const { slide, el } = await shapeSlide()
    const refl = (endA?: number) => {
      setElementEffects(slide, el.id, {
        reflection: {
          blurRad: 6350,
          startA: 0.5,
          endPos: 0.4,
          dist: 0,
          ...(endA != null ? { endA } : {}),
        },
      })
      return /<a:reflection[^>]*>/.exec(el.anchor.originalXml)![0]
    }
    expect(refl()).toContain(' stA="50000" endA="300" endPos="40000"')
    expect(refl(0.00275)).toContain(' stA="50000" endA="275" endPos="40000"')
    expect(refl(0)).toContain(' stA="50000" endPos="40000"')
    expect(el.reflection!.endA).toBe(0)
  })

  it('writes a field of view, a bottom bevel and a contour colour with no width, and reads them', async () => {
    const { slide, el } = await shapeSlide()
    setElementEffects(slide, el.id, {
      camera: { prst: 'perspectiveFront', fov: 3300000, rot: { lat: 1, lon: 2, rev: 3 } },
      bevel: { prst: 'circle', w: 25400, h: 19050 },
      bevelBottom: { prst: 'softRound' },
      contour: { w: 0, color: '#FFFFFF' },
    })
    const xml = el.anchor.originalXml
    expect(xml).toContain(
      '<a:camera prst="perspectiveFront" fov="3300000"><a:rot lat="1" lon="2" rev="3"/></a:camera>',
    )
    expect(xml).toContain(
      '<a:sp3d><a:bevelT w="25400" h="19050"/><a:bevelB prst="softRound"/><a:contourClr><a:srgbClr val="FFFFFF"/></a:contourClr></a:sp3d>',
    )
    const NS = 'xmlns:a="a" xmlns:p="p"'
    const again = parseSlide({
      path: 'ppt/slides/slide1.xml',
      slideXml: `<p:sld ${NS}><p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>${xml}</p:spTree></p:cSld></p:sld>`,
      ctx: {},
    }).elements[0] as TextElement
    expect(again.scene3d).toMatchObject({
      cameraFov: 3300000,
      bevelTop: { wEmu: 25400, hEmu: 19050, preset: 'circle' },
      bevelBottom: { wEmu: 76200, hEmu: 76200, preset: 'softRound' },
    })
    setElementEffects(slide, el.id, { bevelBottom: null, contour: null, bevel: null, camera: null })
    expect(el.anchor.originalXml).not.toMatch(/a:scene3d|a:sp3d/)
  })

  it('a contour with a width is in the model at once, as it is after the file is read', async () => {
    const { slide, el } = await shapeSlide()
    setElementEffects(slide, el.id, { contour: { w: 38100, color: '#C00000' } })
    expect(el.anchor.originalXml).toContain(
      '<a:sp3d contourW="38100"><a:contourClr><a:srgbClr val="C00000"/></a:contourClr></a:sp3d>',
    )
    expect((el as TextElement).scene3d?.contour).toEqual({ wEmu: 38100, color: '#C00000' })
    // the colour alone draws nothing, and is kept in the model as it is in the file
    setElementEffects(slide, el.id, { contour: { w: 0, color: '#C00000' } })
    expect((el as TextElement).scene3d?.contour).toEqual({ wEmu: 0, color: '#C00000' })
    expect(el.anchor.originalXml).toContain('<a:contourClr>')
    expect(el.anchor.originalXml).not.toContain('contourW')
  })
})

describe('Bevel None', () => {
  const SHADOW =
    '<a:effectLst><a:outerShdw blurRad="44450" dist="27940" dir="5400000" algn="ctr"><a:srgbClr val="000000"><a:alpha val="32000"/></a:srgbClr></a:outerShdw></a:effectLst>'
  const SCENE =
    '<a:scene3d><a:camera prst="orthographicFront"><a:rot lat="0" lon="0" rev="0"/></a:camera>' +
    '<a:lightRig rig="balanced" dir="t"><a:rot lat="0" lon="0" rev="8700000"/></a:lightRig></a:scene3d>'

  it("after a preset keeps the preset's scene over an empty sp3d, and the shadow; file and model agree after a reopen", async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const el = addElement(slide, {
      kind: 'rect',
      offset: { x: 0, y: 0, cx: 1000, cy: 1000 },
    }) as EffectsElement & { scene3d?: object }
    // Preset 2
    setElementEffects(slide, el.id, {
      shadow: {
        color: '#00000052',
        blurRad: 44450,
        dist: 27940,
        dirDeg: 90,
        algn: 'ctr',
        rotWithShape: true,
      },
      camera: { prst: 'orthographicFront', rot: { lat: 0, lon: 0, rev: 0 } },
      lightRig: { rig: 'balanced', dir: 't', rot: { lat: 0, lon: 0, rev: 8700000 } },
      bevel: { prst: 'circle', w: 190500, h: 38100 },
    })
    expect(el.anchor.originalXml).toContain(
      `${SHADOW}${SCENE}<a:sp3d><a:bevelT w="190500" h="38100"/></a:sp3d></p:spPr>`,
    )

    setElementEffects(slide, el.id, { bevel: null })
    expect(el.anchor.originalXml).toContain(`${SHADOW}${SCENE}<a:sp3d/></p:spPr>`)
    expect(el.scene3d).toEqual({
      cameraPreset: 'orthographicFront',
      cameraRot: { lat: 0, lon: 0, rev: 0 },
      lightRig: 'balanced',
      lightDir: 't',
      lightRot: { lat: 0, lon: 0, rev: 8700000 },
    })
    const again = await openPptx(await savePptx(opened))
    const reread = again.deck.slides[0]!.elements[0] as TextElement
    expect(reread.scene3d).toEqual(el.scene3d)
    expect(reread.anchor.originalXml).toContain(`${SHADOW}${SCENE}<a:sp3d/></p:spPr>`)
  })

  it('on a shape that only ever had a bevel takes the scene with it, in file and model', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    const el = addElement(slide, {
      kind: 'rect',
      offset: { x: 0, y: 0, cx: 1000, cy: 1000 },
    }) as EffectsElement & { scene3d?: object }
    setElementEffects(slide, el.id, { bevel: { prst: 'circle' } })
    expect(el.anchor.originalXml).toContain(
      '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d><a:bevelT/></a:sp3d>',
    )
    setElementEffects(slide, el.id, { bevel: null })
    expect(el.anchor.originalXml).not.toMatch(/a:scene3d|a:sp3d/)
    expect(el.scene3d).toBeUndefined()
    const again = await openPptx(await savePptx(opened))
    expect((again.deck.slides[0]!.elements[0] as TextElement).scene3d).toBeUndefined()
  })

  it('the rig put back to the one a scene starts with lets the scene go with the last 3-D part', async () => {
    const { slide, el } = await shapeSlide()
    const withScene = el as EffectsElement & { scene3d?: object }
    setElementEffects(slide, el.id, {
      camera: { prst: 'orthographicFront', rot: { lat: 0, lon: 0, rev: 0 } },
      lightRig: { rig: 'balanced', dir: 't', rot: { lat: 0, lon: 0, rev: 8700000 } },
      bevel: { prst: 'circle' },
    })
    setElementEffects(slide, el.id, { bevel: null, camera: null, lightRig: null })
    expect(el.anchor.originalXml).not.toMatch(/a:scene3d|a:sp3d/)
    expect(withScene.scene3d).toBeUndefined()
  })

  it('a camera that is turned, or a depth still set, keeps the scene in both', async () => {
    const { slide, el } = await shapeSlide()
    const withScene = el as EffectsElement & { scene3d?: object }
    setElementEffects(slide, el.id, {
      camera: { prst: 'orthographicFront', rot: { lat: 0, lon: 600000, rev: 0 } },
      bevel: { prst: 'circle' },
    })
    setElementEffects(slide, el.id, { bevel: null })
    expect(el.anchor.originalXml).toContain('<a:scene3d>')
    expect(withScene.scene3d).toBeDefined()

    setElementEffects(slide, el.id, {
      camera: { prst: 'orthographicFront', rot: { lat: 0, lon: 0, rev: 0 } },
      extrusion: 38100,
    })
    expect(el.anchor.originalXml).toContain('<a:sp3d extrusionH="38100"/>')
    expect(withScene.scene3d).toBeDefined()
  })
})

describe('an empty effect list beside a 3-D scene', () => {
  it('a 3-D pick on a clean shape states <a:effectLst/> ahead of the scene, and leaves it there', async () => {
    const { slide, el } = await shapeSlide()
    setElementEffects(slide, el.id, { camera: { prst: 'perspectiveFront' } })
    expect(el.anchor.originalXml).toContain(
      '<a:effectLst/><a:scene3d><a:camera prst="perspectiveFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>',
    )
    // the rotation taken away again: the scene goes, the empty list stays as it was
    setElementEffects(slide, el.id, { camera: null })
    expect(el.anchor.originalXml).toContain('<a:effectLst/></p:spPr>')
    expect(el.anchor.originalXml).not.toContain('a:scene3d')
  })

  it('a shadow cleared on a shape with a scene leaves the empty list; with no scene, none', async () => {
    const withScene = await shapeSlide()
    setElementEffects(withScene.slide, withScene.el.id, {
      shadow: { color: '#000000', blurRad: 0, dist: 12700, dirDeg: 90 },
      bevel: { prst: 'circle' },
    })
    setElementEffects(withScene.slide, withScene.el.id, { shadow: null })
    expect(withScene.el.anchor.originalXml).toContain('<a:effectLst/><a:scene3d>')

    const flat = await shapeSlide()
    setElementEffects(flat.slide, flat.el.id, {
      shadow: { color: '#000000', blurRad: 0, dist: 12700, dirDeg: 90 },
    })
    setElementEffects(flat.slide, flat.el.id, { shadow: null })
    expect(flat.el.anchor.originalXml).not.toContain('a:effectLst')
  })

  it('a list with effects in it is untouched by a 3-D pick', async () => {
    const { slide, el } = await shapeSlide()
    setElementEffects(slide, el.id, { softEdge: 63500 })
    setElementEffects(slide, el.id, { bevel: { prst: 'circle' } })
    expect(el.anchor.originalXml).toContain(
      '<a:effectLst><a:softEdge rad="63500"/></a:effectLst><a:scene3d>',
    )
  })
})
