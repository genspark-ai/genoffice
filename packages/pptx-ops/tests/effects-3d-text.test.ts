import { describe, it, expect } from 'vitest'
import {
  addElement,
  createBlankPptx,
  groupElements,
  openPptx,
  patchedElementXml,
  savePptx,
  type GroupElement,
  type OpenedPptx,
  type TextElement,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const BOX = { x: 0, y: 0, cx: 2000000, cy: 1000000 }

async function deck(): Promise<{ opened: OpenedPptx; id: string }> {
  const opened = await openPptx(await createBlankPptx())
  const id = addElement(opened.deck.slides[0]!, { kind: 'rect', offset: BOX }).id
  const r = runTxn(opened, {
    ops: [
      {
        op: 'setText',
        target: { slide: 0, el: id },
        paragraphs: [{ runs: [{ text: 'Word' }] }],
      },
    ],
  })
  expect(r.applied).toBe(true)
  return { opened, id }
}

const shape = (o: OpenedPptx, id: string) =>
  o.deck.slides[0]!.elements.find((e) => e.id === id) as TextElement
const reopened = async (o: OpenedPptx) =>
  (await openPptx(await savePptx(o))).deck.slides[0]!.elements.find(
    (e) => e.type === 'shape' || e.type === 'text',
  ) as TextElement
const effects = (o: OpenedPptx, id: string, e: Record<string, unknown>) =>
  runTxn(o, { ops: [{ op: 'setEffects', target: { slide: 0, el: id }, effects: e }] })

describe('setEffects: bevel and 3-D rotation', () => {
  it('writes scene3d and sp3d after the effect list and reads them back', async () => {
    const { opened, id } = await deck()
    expect(
      effects(opened, id, {
        shadow: { color: '#00000066', blurRad: 50800, dist: 38100, dirDeg: 45 },
        bevel: { prst: 'softRound', w: 152400, h: 50800 },
      }).applied,
    ).toBe(true)
    const xml = patchedElementXml(shape(opened, id))
    expect(xml).toMatch(
      /<\/a:effectLst><a:scene3d><a:camera prst="orthographicFront"\/><a:lightRig rig="threePt" dir="t"\/><\/a:scene3d><a:sp3d><a:bevelT w="152400" h="50800" prst="softRound"\/><\/a:sp3d><\/p:spPr>/,
    )
    expect(effects(opened, id, { camera: { prst: 'isometricLeftDown' } }).applied).toBe(true)
    const again = await reopened(opened)
    expect(again.scene3d).toMatchObject({
      cameraPreset: 'isometricLeftDown',
      lightRig: 'threePt',
      bevelTop: { wEmu: 152400, hEmu: 50800, preset: 'softRound' },
    })
    expect(again.scene3d).toEqual(shape(opened, id).scene3d)
    expect(again.shadow?.dist).toBe(38100)
  })

  it('a circle bevel is the bare element, and clearing everything drops both parts', async () => {
    const { opened, id } = await deck()
    effects(opened, id, { bevel: { prst: 'circle' }, camera: { prst: 'perspectiveLeft' } })
    expect(patchedElementXml(shape(opened, id))).toContain('<a:sp3d><a:bevelT/></a:sp3d>')
    effects(opened, id, { bevel: null })
    expect(patchedElementXml(shape(opened, id))).toContain('<a:camera prst="perspectiveLeft"/>')
    // under a scene that stays, the emptied 3-D shape is left as an empty element
    expect(patchedElementXml(shape(opened, id))).toContain('</a:scene3d><a:sp3d/>')
    effects(opened, id, { camera: null })
    expect(patchedElementXml(shape(opened, id))).not.toMatch(/a:scene3d|a:sp3d/)
    expect(shape(opened, id).scene3d).toBeUndefined()
  })

  it('keeps what it does not edit: rig rotation, material, bottom bevel, extrusion colour', async () => {
    const { opened, id } = await deck()
    const el = shape(opened, id)
    el.anchor.originalXml = patchedElementXml(el).replace(
      '</p:spPr>',
      '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="soft" dir="t"><a:rot lat="0" lon="0" rev="1200000"/></a:lightRig></a:scene3d>' +
        '<a:sp3d extrusionH="76200" prstMaterial="metal"><a:bevelT/><a:bevelB w="1" h="2"/><a:extrusionClr><a:srgbClr val="FF0000"/></a:extrusionClr></a:sp3d></p:spPr>',
    )
    effects(opened, id, { bevel: { prst: 'angle' }, camera: { prst: 'obliqueTopLeft' } })
    const xml = patchedElementXml(shape(opened, id))
    expect(xml).toContain(
      '<a:scene3d><a:camera prst="obliqueTopLeft"/><a:lightRig rig="soft" dir="t"><a:rot lat="0" lon="0" rev="1200000"/></a:lightRig></a:scene3d>' +
        '<a:sp3d extrusionH="76200" prstMaterial="metal"><a:bevelT prst="angle"/><a:bevelB w="1" h="2"/><a:extrusionClr><a:srgbClr val="FF0000"/></a:extrusionClr></a:sp3d>',
    )
  })

  it('reaches a group member and rejects a bad preset name', async () => {
    const opened = await openPptx(await createBlankPptx())
    const s = opened.deck.slides[0]!
    const a = addElement(s, { kind: 'rect', offset: BOX }).id
    const b = addElement(s, { kind: 'rect', offset: { ...BOX, x: 3000000 } }).id
    const { groupId, slide } = groupElements(opened, 0, [a, b])!
    const grp = slide.elements.find((e) => e.id === groupId) as GroupElement
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setEffects',
          target: { slide: 0, el: grp.children[0]!.id },
          group: groupId,
          effects: { bevel: { prst: 'cross' } },
        },
      ],
    })
    expect(r.applied).toBe(true)
    const after = (await openPptx(await savePptx(opened))).deck.slides[0]!
      .elements[0] as GroupElement
    expect((after.children[0] as TextElement).scene3d?.bevelTop?.preset).toBe('cross')
    expect((after.children[1] as TextElement).scene3d).toBeUndefined()
    expect(effects(opened, groupId, { camera: { prst: 'a"b' } }).applied).toBe(false)
  })
})

describe('text effects', () => {
  it('setFont writes shadow, glow and reflection into the run and removes them again', async () => {
    const { opened, id } = await deck()
    const font = (f: Record<string, unknown>) =>
      runTxn(opened, { ops: [{ op: 'setFont', target: { slide: 0, el: id }, font: f }] })
    expect(
      font({
        shadow: { color: '#00000059', blurRad: 50800, dist: 38100, dirDeg: 90 },
        glow: { color: '#4472C4', radius: 63500 },
        reflection: { blurRad: 6350, startA: 0.52, endPos: 0.35, dist: 0 },
        color: '#FF0000',
      }).applied,
    ).toBe(true)
    const xml = (await savedSlide(opened)).match(/<a:rPr\b[\s\S]*?<\/a:rPr>/)![0]
    expect(xml).toMatch(
      /<a:solidFill><a:srgbClr val="FF0000"\/><\/a:solidFill><a:effectLst><a:glow rad="63500">.*<\/a:glow><a:outerShdw blurRad="50800" dist="38100" dir="5400000" rotWithShape="0">.*<\/a:outerShdw><a:reflection [^>]*endPos="35000"[^>]*\/><\/a:effectLst>/,
    )
    const run = (await reopened(opened)).text!.paragraphs[0]!.runs[0]!
    expect(run.shadow?.dist).toBe(38100)
    expect(run.glow?.radius).toBe(63500)
    expect(run.reflection).toBe(true)

    expect(font({ shadow: null, glow: null }).applied).toBe(true)
    const kept = (await reopened(opened)).text!.paragraphs[0]!.runs[0]!
    expect(kept.shadow).toBeUndefined()
    expect(kept.glow).toBeUndefined()
    expect(kept.reflection).toBe(true)
    expect(font({ reflection: null }).applied).toBe(true)
    expect(await savedSlide(opened)).not.toContain('a:effectLst')
  })

  it('setTextBodyProps writes the transform first and the 3-D parts after the autofit', async () => {
    const { opened, id } = await deck()
    const props = (p: Record<string, unknown>) =>
      runTxn(opened, { ops: [{ op: 'setTextBodyProps', target: { slide: 0, el: id }, props: p }] })
    expect(props({ autofit: 'none' }).applied).toBe(true)
    expect(
      props({
        warp: { prst: 'textArchUp' },
        text3d: { camera: { prst: 'perspectiveRelaxed' }, bevel: { prst: 'circle' } },
      }).applied,
    ).toBe(true)
    const body = (await savedSlide(opened)).match(/<a:bodyPr\b[\s\S]*?<\/a:bodyPr>/)![0]
    expect(body).toMatch(
      /^<a:bodyPr[^>]*><a:prstTxWarp prst="textArchUp"><a:avLst\/><\/a:prstTxWarp><a:noAutofit\/><a:scene3d><a:camera prst="perspectiveRelaxed"\/><a:lightRig rig="threePt" dir="t"\/><\/a:scene3d><a:sp3d><a:bevelT\/><\/a:sp3d><\/a:bodyPr>$/,
    )
    const text = (await reopened(opened)).text!
    expect(text.txWarp).toEqual({ prst: 'textArchUp' })
    expect(text.scene3d?.cameraPreset).toBe('perspectiveRelaxed')
    expect(text).toMatchObject({ txWarp: shape(opened, id).text!.txWarp })

    expect(props({ warp: null, text3d: { camera: null, bevel: null } }).applied).toBe(true)
    const plain = (await savedSlide(opened)).match(/<a:bodyPr\b[\s\S]*?(?:\/>|<\/a:bodyPr>)/)![0]
    expect(plain).not.toMatch(/prstTxWarp|scene3d|sp3d/)
    expect(props({ warp: { prst: 'arch' } }).applied).toBe(false)
  })

  it('every transform of the gallery is written and read back, Square included', async () => {
    const { opened, id } = await deck()
    for (const prst of [
      'textPlain',
      'textCircle',
      'textButton',
      'textRingInside',
      'textRingOutside',
      'textFadeUp',
      'textFadeDown',
    ]) {
      const r = runTxn(opened, {
        ops: [{ op: 'setTextBodyProps', target: { slide: 0, el: id }, props: { warp: { prst } } }],
      })
      expect(r.applied, prst).toBe(true)
      expect(shape(opened, id).text!.txWarp).toEqual({ prst })
      expect(await savedSlide(opened)).toContain(
        `<a:prstTxWarp prst="${prst}"><a:avLst/></a:prstTxWarp>`,
      )
      expect((await reopened(opened)).text!.txWarp).toEqual({ prst })
    }
  })

  it('a transform with adjust values stays as written when another body property changes', async () => {
    const { opened, id } = await deck()
    const props = (p: Record<string, unknown>) =>
      runTxn(opened, { ops: [{ op: 'setTextBodyProps', target: { slide: 0, el: id }, props: p }] })
    const adj = { adj1: 9000000, adj2: 30000 }
    expect(props({ warp: { prst: 'textArchUpPour', adj } }).applied).toBe(true)
    const warp = /<a:prstTxWarp\b[\s\S]*?<\/a:prstTxWarp>/
    const written = (await savedSlide(opened)).match(warp)![0]
    expect(written).toMatch(
      /^<a:prstTxWarp prst="textArchUpPour"><a:avLst>(<a:gd [^>]*\/>){2}<\/a:avLst>/,
    )
    expect(props({ autofit: 'shrink' }).applied).toBe(true)
    expect((await savedSlide(opened)).match(warp)![0]).toBe(written)
    expect((await reopened(opened)).text!.txWarp).toEqual({ prst: 'textArchUpPour', adj })
  })
})

describe('None after a preset, as PowerPoint leaves the file', () => {
  it('3-D Rotation > None takes the rotation off the camera and nothing else', async () => {
    const { opened, id } = await deck()
    // Preset 2
    effects(opened, id, {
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
    expect(patchedElementXml(shape(opened, id))).toContain(
      '<a:camera prst="orthographicFront"><a:rot lat="0" lon="0" rev="0"/></a:camera>',
    )
    expect(effects(opened, id, { camera: null }).applied).toBe(true)
    expect(patchedElementXml(shape(opened, id))).toMatch(
      /<a:outerShdw blurRad="44450" dist="27940" dir="5400000" algn="ctr"[^>]*>[\s\S]*?<\/a:effectLst><a:scene3d><a:camera prst="orthographicFront"\/><a:lightRig rig="balanced" dir="t"><a:rot lat="0" lon="0" rev="8700000"\/><\/a:lightRig><\/a:scene3d><a:sp3d><a:bevelT w="190500" h="38100"\/><\/a:sp3d><\/p:spPr>/,
    )
    const again = await reopened(opened)
    expect(again.scene3d).toEqual(shape(opened, id).scene3d)
    expect(again.scene3d).toMatchObject({
      cameraPreset: 'orthographicFront',
      lightRig: 'balanced',
      lightRot: { lat: 0, lon: 0, rev: 8700000 },
      bevelTop: { wEmu: 190500, hEmu: 38100, preset: 'circle' },
    })
    expect(again.scene3d?.cameraRot).toBeUndefined()
    expect(again.shadow?.dist).toBe(27940)
  })

  it('text Bevel > None under a 3-D rotation keeps the scene over an empty sp3d', async () => {
    const { opened, id } = await deck()
    const props = (text3d: Record<string, unknown>) =>
      runTxn(opened, {
        ops: [{ op: 'setTextBodyProps', target: { slide: 0, el: id }, props: { text3d } }],
      })
    const body = async () => (await savedSlide(opened)).match(/<a:bodyPr\b[\s\S]*?<\/a:bodyPr>/)![0]
    props({
      camera: { prst: 'perspectiveFront' },
      bevel: { prst: 'angle', w: 38100, h: 38100 },
      extrusion: 57150,
    })
    expect(await body()).toContain(
      '<a:scene3d><a:camera prst="perspectiveFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d extrusionH="57150"><a:bevelT w="38100" h="38100" prst="angle"/></a:sp3d></a:bodyPr>',
    )
    expect(props({ bevel: null, extrusion: null }).applied).toBe(true)
    expect(await body()).toContain(
      '<a:scene3d><a:camera prst="perspectiveFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d><a:sp3d/></a:bodyPr>',
    )
    const scene = shape(opened, id).text!.scene3d
    expect(scene).toEqual({ cameraPreset: 'perspectiveFront', lightRig: 'threePt', lightDir: 't' })
    expect((await reopened(opened)).text!.scene3d).toEqual(scene)
  })
})

describe('text effects on a group member', () => {
  it('writes the run effects and the transform inside the group', async () => {
    const opened = await openPptx(await createBlankPptx())
    const s = opened.deck.slides[0]!
    const a = addElement(s, { kind: 'rect', offset: BOX }).id
    const b = addElement(s, { kind: 'rect', offset: { ...BOX, x: 3000000 } }).id
    for (const id of [a, b])
      runTxn(opened, {
        ops: [
          {
            op: 'setText',
            target: { slide: 0, el: id },
            paragraphs: [{ runs: [{ text: 'Word' }] }],
          },
        ],
      })
    const { groupId, slide } = groupElements(opened, 0, [a, b])!
    const grp = slide.elements.find((e) => e.id === groupId) as GroupElement
    const at = { target: { slide: 0, el: grp.children[0]!.id }, group: groupId }
    const r = runTxn(opened, {
      ops: [
        { op: 'setFont', ...at, font: { glow: { color: '#FFC00066', radius: 63500 } } },
        { op: 'setTextBodyProps', ...at, props: { warp: { prst: 'textWave1' } } },
      ],
    })
    expect(r.applied).toBe(true)
    const after = (await openPptx(await savePptx(opened))).deck.slides[0]!
      .elements[0] as GroupElement
    const [first, second] = after.children as TextElement[]
    expect(first!.text!.paragraphs[0]!.runs[0]!.glow?.radius).toBe(63500)
    expect(first!.text!.txWarp).toEqual({ prst: 'textWave1' })
    expect(second!.text!.paragraphs[0]!.runs[0]!.glow).toBeUndefined()
    expect(second!.text!.txWarp).toBeUndefined()
  })
})

async function savedSlide(o: OpenedPptx): Promise<string> {
  const again = await openPptx(await savePptx(o))
  return again.deck.slides[0]!.elements.map((e) => patchedElementXml(e)).join('')
}
