import { describe, expect, it } from 'vitest'
import {
  ANIM_EFFECTS,
  animClassOf,
  animDefaultDuration,
  buildTimingXml,
  patchSlideTimingXml,
  readSlideTimingXml,
  type SlideAnimation,
} from '../src/index'
import { ANIM_PRESET_KINDS, animPresetOf } from '../src/anim-presets'
import {
  animFrameAt,
  animSchemeColors,
  evalAnimFormula,
  parProgram,
  presetProgram,
} from '../src/anim-behaviors'

const anim = (effect: SlideAnimation['effect'], more: Partial<SlideAnimation> = {}) => ({
  spid: 2,
  effect,
  trigger: 'onClick' as const,
  durationMs: animDefaultDuration(effect),
  delayMs: 0,
  ...more,
})
const sld = (anims: SlideAnimation[]) => `<p:sld>${buildTimingXml(anims)}</p:sld>`
const effectPar = (xml: string) => /<p:par><p:cTn id="\d+" presetID[\s\S]*?<\/p:par>/.exec(xml)![0]
const box = { x: 0.5, y: 0.5, w: 0.2, h: 0.1 }

describe("PowerPoint's own animation presets", () => {
  it('every preset is an effect of its class with its own length', () => {
    expect(ANIM_PRESET_KINDS).toHaveLength(82)
    for (const kind of ANIM_PRESET_KINDS) {
      const def = animPresetOf(kind)!
      expect(ANIM_EFFECTS).toContain(kind)
      expect(animClassOf(kind)).toBe({ entr: 'entrance', emph: 'emphasis', exit: 'exit' }[def.cls])
      expect(animDefaultDuration(kind)).toBe(def.dur)
    }
  })

  it('reads every preset back as itself, at its own length and at another', () => {
    for (const kind of ANIM_PRESET_KINDS) {
      const own = anim(kind)
      expect(readSlideTimingXml(sld([own])), kind).toEqual([own])
      if (!own.durationMs) continue
      for (const durationMs of [300, 1234, 4000]) {
        const back = readSlideTimingXml(sld([anim(kind, { durationMs })]))
        expect(back[0]!.effect, kind).toBe(kind)
        expect(back[0]!.presetXml, kind).toBeUndefined()
        expect(Math.abs(back[0]!.durationMs - durationMs), kind).toBeLessThanOrEqual(1)
        expect(readSlideTimingXml(sld(back)), kind).toEqual(back)
      }
    }
  })

  it('writes Blinds in and out the way PowerPoint does', () => {
    expect(effectPar(sld([anim('blinds')]))).toBe(
      '<p:par><p:cTn id="3" presetID="3" presetClass="entr" presetSubtype="10" fill="hold" grpId="0" nodeType="clickEffect">' +
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:iterate type="lt"><p:tmPct val="0"/></p:iterate><p:childTnLst>' +
        '<p:set><p:cBhvr><p:cTn id="4" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>' +
        '<p:tgtEl><p:spTgt spid="2"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>' +
        '<p:to><p:strVal val="visible"/></p:to></p:set>' +
        '<p:animEffect transition="in" filter="blinds(horizontal)"><p:cBhvr><p:cTn id="5" dur="500"/>' +
        '<p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cBhvr></p:animEffect></p:childTnLst></p:cTn></p:par>',
    )
    const out = effectPar(sld([anim('blindsOut', { durationMs: 1000 })]))
    expect(out).toContain('presetID="3" presetClass="exit" presetSubtype="10"')
    expect(out).toContain('<p:animEffect transition="out" filter="blinds(horizontal)">')
    // the shape is hidden on the last millisecond of the effect, whatever its length
    expect(out).toMatch(/dur="1" fill="hold"><p:stCondLst><p:cond delay="999"\/>/)
  })

  it('writes Fill Color without a build group, as PowerPoint does', () => {
    const xml = sld([anim('fade'), anim('fillColor'), anim('darken')])
    expect(effectPar(xml.slice(xml.indexOf('presetID="1" presetClass="emph"') - 30))).toMatch(
      /^<p:par><p:cTn id="\d+" presetID="1" presetClass="emph" presetSubtype="2" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"\/><\/p:stCondLst><p:childTnLst><p:animClr clrSpc="rgb" dir="cw">/,
    )
    // the two effects around it keep consecutive build groups
    expect(xml).toContain(
      '<p:bldLst><p:bldP spid="2" grpId="0"/><p:bldP spid="2" grpId="1"/></p:bldLst>',
    )
    expect(readSlideTimingXml(xml).map((a) => a.effect)).toEqual(['fade', 'fillColor', 'darken'])
  })

  it('keeps a variant PowerPoint wrote under the preset name, bytes and all', () => {
    const own = effectPar(sld([anim('fillColor')]))
    const picked = own.replace('<a:schemeClr val="accent2"/>', '<a:srgbClr val="FF0000"/>')
    const vertical = effectPar(sld([anim('blinds', { spid: 3 })]))
      .replace('presetSubtype="10"', 'presetSubtype="5"')
      .replace('blinds(horizontal)', 'blinds(vertical)')
    const timing = sld([anim('fillColor'), anim('blinds', { spid: 3 })])
      .replace(own, picked)
      .replace(
        effectPar(sld([anim('fillColor'), anim('blinds', { spid: 3 })]).split(own)[1]!),
        vertical,
      )
    const read = readSlideTimingXml(timing)
    expect(read.map((a) => a.effect)).toEqual(['fillColor', 'blinds'])
    expect(read[0]!.presetXml).toContain('FF0000')
    // Blinds > Vertical is an Effect Option of the preset, not kept bytes
    expect(read[1]).toMatchObject({ effect: 'blinds', variant: 'vertical' })
    expect(read[1]!.presetXml).toBeUndefined()

    // another effect added in front: both variants are written back as they came
    const rebuilt = patchSlideTimingXml(timing, [anim('appear', { spid: 4 }), ...read])
    expect(rebuilt).toContain('<a:srgbClr val="FF0000"/>')
    // Fill Color has no build group, kept or not
    expect(rebuilt).toMatch(
      /presetID="1" presetClass="emph" presetSubtype="2" fill="hold" nodeType=/,
    )
    expect(rebuilt).toContain('filter="blinds(vertical)"')
    expect(readSlideTimingXml(rebuilt).map((a) => a.effect)).toEqual([
      'appear',
      'fillColor',
      'blinds',
    ])
  })

  it("tells PowerPoint's Float from the hand-written effects that share its preset id", () => {
    for (const [hand, preset] of [
      ['flipIn', 'floatAcross'],
      ['shrink', 'floatAcrossOut'],
    ] as const) {
      expect(readSlideTimingXml(sld([anim(hand)]))).toEqual([anim(hand)])
      expect(readSlideTimingXml(sld([anim(preset)]))).toEqual([anim(preset)])
    }
    // a Float PowerPoint timed its own way is neither: it keeps its bytes under Float's name
    const variant = sld([anim('floatAcross')]).replace('decel="100000" fill="hold"', 'fill="hold"')
    const [read] = readSlideTimingXml(variant)
    expect(read!.effect).toBe('floatAcross')
    expect(read!.presetXml).toBeDefined()
  })

  it('keeps a path PowerPoint wrote as it is, and the plain path written here stays editable', () => {
    const mine = anim('motionPath', { motionPath: 'M 0 0 L 0.25 0' })
    expect(readSlideTimingXml(sld([mine]))).toEqual([mine])
    const circle =
      '<p:par><p:cTn id="5" presetID="1" presetClass="path" presetSubtype="0" accel="50000" decel="50000" fill="hold" nodeType="clickEffect">' +
      '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:iterate type="lt"><p:tmPct val="0"/></p:iterate><p:childTnLst>' +
      '<p:animMotion origin="layout" path="M 0 0 L 0.25 0 E" pathEditMode="relative" ptsTypes=""><p:cBhvr><p:cTn id="6" dur="2000" fill="hold"/>' +
      '<p:tgtEl><p:spTgt spid="2"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>' +
      '</p:cBhvr></p:animMotion></p:childTnLst></p:cTn></p:par>'
    const timing = sld([mine]).replace(effectPar(sld([mine])), circle)
    const [read] = readSlideTimingXml(timing)
    expect(read).toMatchObject({
      effect: 'motionPath',
      motionPath: 'M 0 0 L 0.25 0',
      durationMs: 2000,
    })
    expect(read!.presetXml).toBe(circle)
    expect(read!.preset).toEqual({ id: 1, cls: 'path', sub: 0 })
    expect(patchSlideTimingXml(timing, [anim('appear', { spid: 4 }), read!])).toContain(
      'presetID="1" presetClass="path" presetSubtype="0" accel="50000" decel="50000"',
    )
  })
})

describe('behaviours of an effect', () => {
  it('evaluates PowerPoint formulas', () => {
    const vars = { '#ppt_x': 0.5, '#ppt_h': 0.2, ppt_w: 0.4 }
    expect(evalAnimFormula('1+#ppt_h/2', vars)).toBeCloseTo(1.1)
    expect(evalAnimFormula('-0.38*ppt_w', vars)).toBeCloseTo(-0.152)
    expect(evalAnimFormula('#ppt_x-sin(pi*$)/3', { ...vars, $: 0.5 })).toBeCloseTo(0.5 - 1 / 3)
    expect(evalAnimFormula('ppt_w*.05', vars)).toBeCloseTo(0.02)
    expect(evalAnimFormula('2^3*(1-.5)', {})).toBe(4)
  })

  it('every preset has behaviours the player runs, as long as the effect itself', () => {
    for (const kind of ANIM_PRESET_KINDS) {
      const program = presetProgram(kind)
      expect(program, kind).not.toBeNull()
      expect(program!.durMs, kind).toBe(animPresetOf(kind)!.dur)
    }
    expect(presetProgram('fade')).toBeNull()
  })

  it('Peek In slides the content up under a wipe that stays in place', () => {
    const program = presetProgram('peekIn')!
    const start = animFrameAt(program, 0, box)
    expect(start.innerDy).toBeCloseTo(box.h * 1.125)
    expect(start.dy).toBe(0)
    expect(start.masks).toEqual([{ filter: 'wipe(up)', t: 0, out: false }])
    const half = animFrameAt(program, 250, box)
    expect(half.innerDy).toBeCloseTo((box.h * 1.125) / 2)
    expect(half.masks[0]!.t).toBeCloseTo(0.5)
    const end = animFrameAt(program, 500, box)
    expect(end.innerDy).toBeCloseTo(0)
    expect(end.masks).toEqual([])
  })

  it('Grow & Turn comes from nothing, a quarter turn away, fading in', () => {
    const program = presetProgram('growTurn')!
    const start = animFrameAt(program, 0, box)
    expect([start.scaleX, start.scaleY, start.rotationDeg, start.opacity]).toEqual([0, 0, 90, 0])
    const half = animFrameAt(program, 500, box)
    expect(half.scaleX).toBeCloseTo(0.5)
    expect(half.rotationDeg).toBeCloseTo(45)
    expect(half.opacity).toBeCloseTo(0.5)
    const end = animFrameAt(program, 1000, box)
    expect([end.scaleX, end.scaleY, end.rotationDeg, end.opacity]).toEqual([1, 1, 0, 1])
  })

  it("Float's exit mirrors its entrance: later behaviours start where earlier ones left the shape", () => {
    const out = animFrameAt(presetProgram('floatAcrossOut')!, 1000, box)
    expect(out.dx).toBeCloseTo(0.4)
    expect(out.dy).toBeCloseTo(-0.4)
    const entering = animFrameAt(presetProgram('floatAcross')!, 0, box)
    expect(entering.dx).toBeCloseTo(0.4)
    expect(entering.dy).toBeCloseTo(-0.4)
  })

  it('colour effects carry a turn in HSL or a blend to a named colour; Color Pulse lets go at its end', () => {
    const darken = animFrameAt(presetProgram('darken')!, 250, box)
    expect(darken.colors.fill!.hsl![2]).toBeCloseTo(-0.25098 / 2)
    expect(darken.colors.stroke).toBeDefined()
    expect(darken.colors.text).toBeDefined()
    const fill = presetProgram('fillColor')!
    expect(animFrameAt(fill, 2000, box).colors.fill).toEqual({
      to: { color: { scheme: 'accent2' }, t: 1 },
    })
    expect(animSchemeColors(fill, { accent2: 'ED7D31', lt1: 'FFFFFF' })).toEqual({
      accent2: 'ED7D31',
    })
    const pulse = presetProgram('colorPulse')!
    expect(animSchemeColors(pulse, { accent2: 'ED7D31', lt1: 'FFFFFF' })).toEqual({ bg1: 'FFFFFF' })
    expect(animFrameAt(pulse, 250, box).colors.fill!.to!.t).toBeCloseTo(1)
    expect(animFrameAt(pulse, 500, box).colors).toEqual({})
    expect(animFrameAt(presetProgram('transparency')!, 0, box).opacity).toBe(0.5)
  })

  it('runs an effect kept from a file from its own XML, and declines what it cannot run', () => {
    const wheel4 = effectPar(sld([anim('wheel')])).replace('wheel(1)', 'wheel(4)')
    const program = parProgram(wheel4)!
    expect(animFrameAt(program, 1000, box).masks).toEqual([
      { filter: 'wheel(4)', t: 0.5, out: false },
    ])
    expect(parProgram(wheel4.replace('wheel(4)', 'pixelate'))).toBeNull()
    expect(parProgram(wheel4.replace('fill="hold"', 'repeatDur="3000" fill="hold"'))).toBeNull()
    expect(
      parProgram(wheel4.replace('fill="hold"', 'repeatCount="3000" fill="hold"')),
    ).not.toBeNull()
  })
})
