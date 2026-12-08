import { describe, expect, it } from 'vitest'
import {
  animDefaultDuration,
  buildTimingXml,
  patchSlideTimingXml,
  readSlideTimingXml,
  type AnimEffectKind,
  type SlideAnimation,
} from '../src/index'
import { animFrameAt, presetProgram } from '../src/anim-behaviors'

const anim = (effect: AnimEffectKind, more: Partial<SlideAnimation> = {}): SlideAnimation => ({
  spid: 2,
  effect,
  trigger: 'onClick',
  durationMs: animDefaultDuration(effect),
  delayMs: 0,
  ...more,
})
const sld = (anims: SlideAnimation[]) => `<p:sld>${buildTimingXml(anims)}</p:sld>`
const ids = (xml: string) => xml.replace(/(<p:cTn) id="\d+"/g, '$1')
const effectPar = (xml: string) => /<p:par><p:cTn id="\d+" presetID[\s\S]*?<\/p:par>/.exec(xml)![0]

// the effect node and its letter build as PowerPoint for Mac writes them on a text box
// (Blink: the preset's published form, not seen in a PowerPoint-saved file here)
const NODES: Array<[AnimEffectKind, string, string, number, number]> = [
  [
    'drop',
    'presetID="38" presetClass="entr" presetSubtype="0" accel="50000" fill="hold"',
    'tmPct val="50000"',
    1000,
    500,
  ],
  [
    'flip',
    'presetID="56" presetClass="entr" presetSubtype="0" fill="hold"',
    'tmPct val="10000"',
    1000,
    100,
  ],
  [
    'whip',
    'presetID="41" presetClass="entr" presetSubtype="0" fill="hold"',
    'tmPct val="10000"',
    500,
    50,
  ],
  [
    'blink',
    'presetID="35" presetClass="emph" presetSubtype="0" fill="hold"',
    'tmPct val="0"',
    1000,
    0,
  ],
  [
    'fontColor',
    'presetID="3" presetClass="emph" presetSubtype="2" fill="hold"',
    'tmPct val="0"',
    2000,
    0,
  ],
  [
    'boldFlash',
    'presetID="10" presetClass="emph" presetSubtype="0" fill="hold"',
    'tmPct val="0"',
    2000,
    0,
  ],
  [
    'brushColor',
    'presetID="16" presetClass="emph" presetSubtype="0" fill="hold"',
    'tmPct val="4000"',
    500,
    20,
  ],
  [
    'underline',
    'presetID="18" presetClass="emph" presetSubtype="0" fill="hold"',
    'tmPct val="4000"',
    500,
    20,
  ],
  [
    'growWithColor',
    'presetID="28" presetClass="emph" presetSubtype="0" fill="hold"',
    'tmPct val="10000"',
    500,
    50,
  ],
  [
    'shimmer',
    'presetID="36" presetClass="emph" presetSubtype="0" fill="hold"',
    'tmPct val="10000"',
    500,
    50,
  ],
  ['boldReveal', 'presetID="15" presetClass="emph" presetSubtype="0"', 'tmAbs val="25"', 0, 25],
  [
    'wave',
    'presetID="34" presetClass="emph" presetSubtype="0" fill="hold"',
    'tmPct val="10000"',
    500,
    50,
  ],
  [
    'dropOut',
    'presetID="38" presetClass="exit" presetSubtype="0" accel="50000" fill="hold"',
    'tmPct val="50000"',
    1000,
    500,
  ],
  [
    'flipOut',
    'presetID="56" presetClass="exit" presetSubtype="0" fill="hold"',
    'tmPct val="10000"',
    1000,
    100,
  ],
  [
    'whipOut',
    'presetID="41" presetClass="exit" presetSubtype="0" fill="hold"',
    'tmPct val="10000"',
    500,
    50,
  ],
]

describe('Blink, the text effects and Drop, Flip, Whip as presets', () => {
  it('each is written with its preset ids and the wait between letters PowerPoint gives it', () => {
    for (const [kind, head, iterate] of NODES) {
      expect(effectPar(sld([anim(kind)])), kind).toContain(
        `<p:par><p:cTn id="3" ${head} grpId="0" nodeType="clickEffect">` +
          `<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:iterate type="lt"><p:${iterate}/></p:iterate><p:childTnLst>`,
      )
    }
  })

  it('Bold Reveal and Blink, whole', () => {
    const T = '<p:tgtEl><p:spTgt spid="2"/></p:tgtEl>'
    expect(effectPar(sld([anim('boldReveal')]))).toBe(
      '<p:par><p:cTn id="3" presetID="15" presetClass="emph" presetSubtype="0" grpId="0" nodeType="clickEffect">' +
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:iterate type="lt"><p:tmAbs val="25"/></p:iterate><p:childTnLst>' +
        `<p:set><p:cBhvr override="childStyle"><p:cTn id="4" dur="indefinite"/>${T}` +
        '<p:attrNameLst><p:attrName>style.fontWeight</p:attrName></p:attrNameLst></p:cBhvr>' +
        '<p:to><p:strVal val="bold"/></p:to></p:set></p:childTnLst></p:cTn></p:par>',
    )
    expect(effectPar(sld([anim('blink')]))).toBe(
      '<p:par><p:cTn id="3" presetID="35" presetClass="emph" presetSubtype="0" fill="hold" grpId="0" nodeType="clickEffect">' +
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:iterate type="lt"><p:tmPct val="0"/></p:iterate><p:childTnLst>' +
        `<p:anim calcmode="discrete" valueType="str"><p:cBhvr><p:cTn id="4" dur="1000" fill="hold"/>${T}` +
        '<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst>' +
        '<p:tav tm="0"><p:val><p:strVal val="hidden"/></p:val></p:tav>' +
        '<p:tav tm="50000"><p:val><p:strVal val="visible"/></p:val></p:tav></p:tavLst></p:anim>' +
        '</p:childTnLst></p:cTn></p:par>',
    )
  })

  it('each is read back as itself, on a shape and on one paragraph, through another edit of the list', () => {
    for (const [kind] of NODES) {
      for (const own of [anim(kind), anim(kind, { paragraph: 1 })]) {
        const xml = sld([own])
        expect(readSlideTimingXml(xml), kind).toEqual([own])
        const more = patchSlideTimingXml(xml, [anim('appear', { spid: 4 }), own])
        expect(readSlideTimingXml(more)[1], kind).toEqual(own)
        expect(ids(effectPar(more.slice(more.indexOf('<p:spTgt spid="4"'))))).toBe(
          ids(effectPar(xml)),
        )
      }
    }
  })

  it('one written with another wait between its letters keeps its bytes under the preset name', () => {
    const slower = sld([anim('whip')]).replace('tmPct val="10000"', 'tmPct val="25000"')
    const [read] = readSlideTimingXml(slower)
    expect(read!.effect).toBe('whip')
    expect(read!.presetXml).toContain('tmPct val="25000"')
    expect(patchSlideTimingXml(slower, [read!, anim('appear', { spid: 4 })])).toContain(
      'tmPct val="25000"',
    )
  })

  it('each plays for its own length, letter after letter at its own wait', () => {
    for (const [kind, , , durMs, stepMs] of NODES) {
      const program = presetProgram(kind)!
      expect(program.durMs, kind).toBe(durMs)
      expect(program.build?.stepMs ?? 0, kind).toBe(stepMs)
      if (stepMs) expect(program.build, kind).toEqual({ unit: 'letter', stepMs, backwards: false })
    }
    // no wait: Flip, Shimmer and the like would still be by letter; a colour or a weight is not
    expect(presetProgram('fontColor')!.build).toBeUndefined()
    expect(presetProgram('boldFlash')!.build).toBeUndefined()
    expect(presetProgram('blink')!.build).toBeUndefined()
  })

  const box = { x: 0.5, y: 0.5, w: 0.2, h: 0.1 }
  const at = (kind: AnimEffectKind, ms: number) => animFrameAt(presetProgram(kind)!, ms, box)
  const round = (...v: number[]) => v.map((n) => +n.toFixed(4))

  it('Blink is gone for the first half and back for the second', () => {
    expect(at('blink', 100).visible).toBe(false)
    expect(at('blink', 499).visible).toBe(false)
    expect(at('blink', 500).visible).toBe(true)
    expect(at('blink', 1000).visible).toBe(true)
  })

  it('Drop falls in turned and settles; Drop out falls away turning', () => {
    const start = at('drop', 0)
    expect(round(start.dy, start.rotationDeg)).toEqual([-1, -45])
    const end = at('drop', 1000)
    expect(round(end.dy, end.rotationDeg)).toEqual([0, 0])
    expect(end.visible).toBe(true)
    const out = at('dropOut', 1000)
    expect(round(out.dy, out.rotationDeg)).toEqual([1, 45])
    expect(out.visible).toBe(false)
    expect(at('dropOut', 0).visible).toBeUndefined()
  })

  it('Whip grows from a tenth past its size while it swings right and fades in over the first half', () => {
    const start = at('whip', 0)
    expect(round(start.scaleX, start.scaleY, start.opacity, start.dx)).toEqual([0.1, 0.1, 0, 0])
    const mid = at('whip', 250)
    expect(round(mid.scaleX, mid.scaleY, mid.opacity, mid.dx)).toEqual([1.05, 1.1, 1, 0.1])
    const end = at('whip', 500)
    expect(round(end.scaleX, end.scaleY, end.opacity, end.dx)).toEqual([1, 1, 1, 0])
    // out: the fade is the second half
    expect(at('whipOut', 250).opacity).toBe(1)
    expect(at('whipOut', 375).opacity).toBeCloseTo(0.5)
    const gone = at('whipOut', 500)
    expect(round(gone.scaleX, gone.scaleY)).toEqual([0.1, 0.1])
    expect(gone.visible).toBe(false)
  })

  it('Flip out turns once as it falls off the bottom of the slide', () => {
    const end = at('flipOut', 1000)
    expect(round(end.dy, end.rotationDeg)).toEqual([0.55, 360])
    expect(end.visible).toBe(false)
    expect(at('flipOut', 500).dy).toBeCloseTo(0.275)
  })

  it('Wave lifts the letter and rocks it both ways', () => {
    expect(round(at('wave', 125).rotationDeg, at('wave', 375).rotationDeg)).toEqual([25, -25])
    expect(at('wave', 250).dy).toBeCloseTo(-0.07213)
    const end = at('wave', 500)
    expect(round(end.dy, end.rotationDeg)).toEqual([0, 0])
  })

  it('the colour and font effects: what the text is given, and when', () => {
    const accent2 = { scheme: 'accent2' }
    expect(at('fontColor', 1000).colors.text).toEqual({ to: { color: accent2, t: 0.5 } })
    expect(at('fontColor', 2000).colors).toEqual({ text: { to: { color: accent2, t: 1 } } })
    // Brush Color is set, not blended: the letter has the colour from its first moment
    expect(at('brushColor', 0).colors.text).toEqual({ to: { color: accent2, t: 1 } })
    expect(at('brushColor', 500).colors.fill).toEqual({ to: { color: accent2, t: 1 } })
    expect(at('underline', 0).text).toEqual({ underline: true })
    expect(at('boldReveal', 0).text).toEqual({ bold: true })
    expect(at('boldFlash', 900).text).toEqual({ bold: false })
    expect(at('boldFlash', 1100).text).toEqual({ bold: true })
    expect(at('boldFlash', 2000).text).toEqual({ bold: false })
    expect(at('growWithColor', 250).text!.size).toBeCloseTo(1.25)
    expect(at('growWithColor', 500).colors.text).toEqual({ to: { color: accent2, t: 1 } })
    const shimmer = at('shimmer', 250)
    expect(round(shimmer.scaleX, shimmer.dx, shimmer.dy, shimmer.rotationDeg)).toEqual([
      0.8, 0.02, -0.02, -8,
    ])
  })
})
