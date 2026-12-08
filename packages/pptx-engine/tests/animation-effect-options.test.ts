/** Effect Options of the animation presets: what each choice writes, and that it reads back. */
import { describe, it, expect } from 'vitest'
import {
  animOptionPicks,
  animOptionSections,
  animPresetOf,
  animVariantOf,
  expandPresetBody,
} from '../src/anim-presets'
import { animFrameAt, presetProgram } from '../src/anim-behaviors'
import {
  buildTimingXml,
  readSlideTimingXml,
  type AnimEffectKind,
  type SlideAnimation,
} from '../src/index'

const anim = (effect: AnimEffectKind, variant?: string): SlideAnimation => ({
  spid: 2,
  effect,
  trigger: 'onClick',
  durationMs: animPresetOf(effect, variant)?.dur ?? 500,
  delayMs: 0,
  ...(variant ? { variant } : {}),
})
const sld = (a: SlideAnimation): string => `</p:cSld>${buildTimingXml([a])}</p:sld>`
const bodyOf = (effect: string, variant: string): string =>
  expandPresetBody(animPresetOf(effect, variant)!.body, '{T}')
const head = (effect: string, variant: string): number[] => {
  const def = animPresetOf(effect, variant)!
  return [def.id, def.sub]
}

const EFFECTS = [
  'blinds',
  'blindsOut',
  'randomBars',
  'randomBarsOut',
  'basicSwivel',
  'basicSwivelOut',
  'checkerboard',
  'checkerboardOut',
  'peekIn',
  'peekOut',
  'shapeIn',
  'shapeOut',
  'splitIn',
  'splitOut',
  'strips',
  'stripsOut',
  'wheel',
  'wheelOut',
  'stretch',
  'collapse',
  'zoom',
  'zoomOut',
  'fadedZoom',
  'fadedZoomOut',
  'grow',
  'spin',
  'transparency',
] as const

const variantsOf = (effect: string): string[] => {
  const combos = animOptionSections(effect).reduce<Array<Record<string, string>>>(
    (all, s) => all.flatMap((picks) => s.choices.map((c) => ({ ...picks, [s.id]: c }))),
    [{}],
  )
  return combos.flatMap((picks) => animVariantOf(effect, picks) ?? [])
}

const SIZE = '(6*min(max(ppt_w*ppt_h,.3),1)-7.4)/-.7*'

describe("Basic Zoom to and from the screen's bottom", () => {
  const vals = (body: string): string[] =>
    [...body.matchAll(/<p:attrName>(\w+)<\/p:attrName>.*?<p:tavLst>(.*?)<\/p:tavLst>/g)].map(
      (m) => `${m[1]}: ${[...m[2]!.matchAll(/val="([^"]*)"/g)].map((v) => v[1]).join(' -> ')}`,
    )

  it("the exit is PowerPoint's formulas, and leaves x alone", () => {
    expect(head('zoomOut', 'inBottom')).toEqual([23, 20])
    expect(vals(bodyOf('zoomOut', 'inBottom'))).toEqual([
      `ppt_w: ppt_w -> ${SIZE}ppt_w`,
      `ppt_h: ppt_h -> ${SIZE}ppt_h`,
      `ppt_y: ppt_y -> 1+${SIZE}ppt_h/2`,
    ])
  })

  it('the entrance is the same from the place the target has on the slide, x from the middle', () => {
    const size = SIZE.replace(/ppt_/g, '#ppt_')
    expect(head('zoom', 'outBottom')).toEqual([23, 36])
    const body = bodyOf('zoom', 'outBottom')
    expect(vals(body)).toEqual([
      `ppt_w: ${size}#ppt_w -> #ppt_w`,
      `ppt_h: ${size}#ppt_h -> #ppt_h`,
      'ppt_x: 0.5 -> #ppt_x',
      `ppt_y: 1+${size}#ppt_h/2 -> #ppt_y`,
    ])
    expect(body).toContain('<p:fltVal val="0.5"/>')
  })
})

describe('Effect Options of an animation', () => {
  it("lists PowerPoint's choices in its order, the default each effect starts with among them", () => {
    const menu = (effect: string) =>
      animOptionSections(effect).map((s) => [s.id, s.choices.join(' '), s.def])
    expect(menu('blinds')).toEqual([['direction', 'horizontal vertical', 'horizontal']])
    expect(menu('checkerboard')).toEqual([['direction', 'across down', 'across']])
    expect(menu('checkerboardOut')).toEqual([['direction', 'across up', 'across']])
    expect(menu('peekIn')).toEqual([['direction', 'bottom left right top', 'bottom']])
    expect(menu('shapeIn')).toEqual([
      ['direction', 'in out', 'in'],
      ['shapes', 'circle box diamond plus', 'circle'],
    ])
    expect(menu('shapeOut')[0]).toEqual(['direction', 'in out', 'out'])
    expect(menu('splitIn')).toEqual([
      ['direction', 'horizontalIn horizontalOut verticalIn verticalOut', 'verticalIn'],
    ])
    expect(menu('strips')).toEqual([['direction', 'leftDown leftUp rightDown rightUp', 'leftDown']])
    expect(menu('wheelOut')).toEqual([['spokes', '1 2 3 4 8', '1']])
    expect(menu('stretch')).toEqual([['direction', 'across bottom left right top', 'across']])
    expect(menu('zoom')).toEqual([
      ['zoom', 'in inCenter inSlightly out outBottom outSlightly', 'in'],
    ])
    expect(menu('zoomOut')).toEqual([
      ['zoom', 'out outCenter outSlightly in inBottom inSlightly', 'out'],
    ])
    expect(menu('fadedZoom')).toEqual([
      ['vanishingPoint', 'objectCenter slideCenter', 'objectCenter'],
    ])
    expect(menu('grow')).toEqual([
      ['direction', 'horizontal vertical both', 'both'],
      ['amount', 'tiny smaller larger huge', 'larger'],
    ])
    expect(menu('spin')).toEqual([
      ['direction', 'clockwise counterclockwise', 'clockwise'],
      ['amount', 'quarter half full two', 'full'],
    ])
    expect(menu('transparency')).toEqual([['amount', '25 50 75 100', '50']])
    expect(menu('fade')).toEqual([])
  })

  it('a variant names the choices off their default, in section order', () => {
    expect(animVariantOf('shapeIn', { direction: 'out', shapes: 'box' })).toBe('out+box')
    expect(animVariantOf('shapeIn', { direction: 'in', shapes: 'circle' })).toBeUndefined()
    expect(animOptionPicks('shapeOut', 'plus')).toEqual({ direction: 'out', shapes: 'plus' })
    expect(animOptionPicks('grow')).toEqual({ direction: 'both', amount: 'larger' })
  })

  it('writes what PowerPoint for Mac saved for the measured choices', () => {
    expect(head('blinds', 'vertical')).toEqual([3, 5])
    expect(bodyOf('blindsOut', 'vertical')).toContain('filter="blinds(vertical)"')
    expect(bodyOf('randomBars', 'vertical')).toContain('filter="randombar(vertical)"')
    expect(head('checkerboardOut', 'up')).toEqual([5, 5])
    expect(bodyOf('checkerboardOut', 'up')).toContain('filter="checkerboard(down)"')
    expect(head('peekIn', 'left')).toEqual([12, 8])
    expect(bodyOf('peekIn', 'left')).toContain(
      '<p:strVal val="#ppt_x-#ppt_w*1.125000"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav></p:tavLst></p:anim><p:animEffect transition="in" filter="wipe(right)">',
    )
    expect(bodyOf('peekOut', 'left')).toContain(
      '<p:strVal val="#ppt_x-#ppt_w*1.125000"/></p:val></p:tav></p:tavLst></p:anim><p:animEffect transition="out" filter="wipe(left)">',
    )
    expect(head('shapeIn', 'out')).toEqual([6, 32])
    expect(bodyOf('shapeIn', 'out')).toContain('filter="circle(out)"')
    expect(head('shapeOut', 'in')).toEqual([6, 16])
    expect(head('shapeOut', 'in+diamond')).toEqual([8, 16])
    expect(bodyOf('shapeIn', 'plus')).toContain('filter="plus(in)"')
    expect(head('splitIn', 'horizontalIn')).toEqual([16, 26])
    expect(bodyOf('splitOut', 'horizontalIn')).toContain('filter="barn(inHorizontal)"')
    expect(head('splitIn', 'verticalOut')).toEqual([16, 37])
    expect(head('strips', 'leftUp')).toEqual([18, 9])
    expect(bodyOf('stripsOut', 'leftUp')).toContain('filter="strips(upLeft)"')
    expect(head('wheel', '2')).toEqual([21, 2])
    expect(bodyOf('wheel', '8')).toContain('filter="wheel(8)"')
    expect(head('stretch', 'bottom')).toEqual([17, 4])
    expect(bodyOf('stretch', 'bottom').replace(/<p:tgtEl>|\{T\}/g, '')).toContain(
      '<p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_y+#ppt_h/2"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/>',
    )
    expect(bodyOf('collapse', 'bottom')).toContain(
      '<p:strVal val="ppt_y"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="ppt_y+ppt_h/2"/>',
    )
    expect(head('zoom', 'inCenter')).toEqual([23, 528])
    expect(bodyOf('zoom', 'inCenter')).toContain(
      '<p:attrName>ppt_x</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:fltVal val="0.5"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/>',
    )
    expect(head('zoomOut', 'outCenter')).toEqual([23, 544])
    expect(head('fadedZoom', 'slideCenter')).toEqual([53, 528])
    expect(head('fadedZoomOut', 'slideCenter')).toEqual([53, 544])
    expect(bodyOf('fadedZoomOut', 'slideCenter')).toMatch(
      /filter="fade".*ppt_x.*<p:strVal val="ppt_x"\/><\/p:val><\/p:tav><p:tav tm="100000"><p:val><p:fltVal val="0.5"\/>.*ppt_y.*visibility/,
    )
    expect(head('basicSwivel', 'vertical')).toEqual([19, 5])
    expect(bodyOf('basicSwivelOut', 'vertical')).toMatch(
      /^<p:anim[^>]*><p:cBhvr><p:cTn dur="5000"\/>\{T\}<p:attrNameLst><p:attrName>ppt_w<\/p:attrName>.*<p:strVal val="0.92\*ppt_h"\/>/,
    )
    expect(bodyOf('grow', 'horizontal')).toContain('<p:by x="150000" y="100000"/>')
    expect(bodyOf('grow', 'vertical+huge')).toContain('<p:by x="100000" y="400000"/>')
    expect(bodyOf('spin', 'counterclockwise')).toContain('<p:animRot by="-21600000">')
    expect(bodyOf('spin', 'quarter')).toContain('<p:animRot by="5400000">')
    expect(bodyOf('transparency', '25')).toContain('<p:strVal val="0.75"/>')
    expect(bodyOf('transparency', '25')).toContain('prLst="opacity: 0.75"')
  })

  it('every choice of every effect is read back as the choice it is', () => {
    for (const effect of EFFECTS) {
      const variants = variantsOf(effect)
      expect(variants.length, effect).toBeGreaterThan(0)
      for (const variant of variants) {
        const a = anim(effect, variant)
        expect(readSlideTimingXml(sld(a)), `${effect} ${variant}`).toEqual([a])
      }
      // with every option at its default it has no variant
      expect(readSlideTimingXml(sld(anim(effect)))[0]!.variant, effect).toBeUndefined()
    }
  })

  it('an effect of a shape PowerPoint saved without a text build shows its option and keeps its bytes', () => {
    for (const [effect, variant] of [
      ['blinds', 'vertical'],
      ['shapeIn', 'out+box'],
      ['spin', 'counterclockwise+half'],
      ['zoom', 'inCenter'],
      ['transparency', '75'],
    ] as const) {
      const ours = sld(anim(effect, variant))
      const theirs = ours.replace(/<p:iterate type="lt"><p:tmPct val="0"\/><\/p:iterate>/, '')
      const [read] = readSlideTimingXml(theirs.replace(/ dur="2000"/g, ' dur="3000"'))
      expect(read, effect).toMatchObject({ effect, variant })
      if (theirs !== ours) expect(readSlideTimingXml(theirs)[0]!.presetXml, effect).toBeTruthy()
    }
  })

  it('a subtype alone names the option when the behaviours are not the ones written here', () => {
    const xml = sld(anim('zoom', 'inSlightly')).replace(/2\/3\*#ppt_w/g, '#ppt_w*0.70')
    const [read] = readSlideTimingXml(xml)
    expect(read).toMatchObject({ effect: 'zoom', variant: 'inSlightly' })
    expect(read!.presetXml).toContain('#ppt_w*0.70')
  })

  it('a changed length keeps the option', () => {
    const a = { ...anim('wheel', '4'), durationMs: 3000 }
    expect(readSlideTimingXml(sld(a))).toEqual([a])
  })

  it('Basic Zoom, Split and exit Basic Zoom are written as PowerPoint writes their defaults', () => {
    expect(sld(anim('splitIn'))).toMatch(
      /presetID="16" presetClass="entr" presetSubtype="21" fill="hold" grpId="0" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"\/><\/p:stCondLst><p:childTnLst><p:set>.*filter="barn\(inVertical\)"/,
    )
    expect(sld(anim('zoom'))).toContain('<p:attrName>ppt_w</p:attrName>')
    expect(sld(anim('zoomOut'))).toContain('presetID="23" presetClass="exit" presetSubtype="32"')
    for (const effect of ['splitIn', 'zoom', 'zoomOut'] as const)
      expect(readSlideTimingXml(sld(anim(effect)))).toEqual([anim(effect)])
  })

  it('the player runs each choice: a spin the other way, a wheel of four, a zoom from the slide centre', () => {
    const box = { x: 0.25, y: 0.25, w: 0.2, h: 0.1 }
    const spin = presetProgram('spin', 'counterclockwise+half')!
    expect(animFrameAt(spin, 2000, box).rotationDeg).toBeCloseTo(-180)
    const grow = presetProgram('grow', 'horizontal+tiny')!
    expect(animFrameAt(grow, 2000, box).scaleX).toBeCloseTo(0.25)
    expect(animFrameAt(grow, 2000, box).scaleY).toBeCloseTo(1)
    const wheel = presetProgram('wheel', '4')!
    expect(animFrameAt(wheel, 1000, box).masks).toEqual([
      { filter: 'wheel(4)', t: 0.5, out: false },
    ])
    const zoom = presetProgram('fadedZoom', 'slideCenter')!
    expect(animFrameAt(zoom, 0, box).dx).toBeCloseTo(0.5 - box.x)
    expect(animFrameAt(zoom, 500, box).dx).toBeCloseTo(0)
    const stretch = presetProgram('stretch', 'bottom')!
    const half = animFrameAt(stretch, 250, box)
    expect(half.scaleY).toBeCloseTo(0.5)
    expect(half.dy).toBeCloseTo(box.h / 4)
    // In To Screen Bottom ends with its top on the bottom edge, where Out From Screen Bottom starts
    const sinks = presetProgram('zoomOut', 'inBottom')!
    const rises = presetProgram('zoom', 'outBottom')!
    for (const [b, times] of [
      [box, 8],
      [{ x: 0.5, y: 0.5, w: 0.8, h: 0.8 }, (6 * 0.64 - 7.4) / -0.7],
      [{ x: 0.5, y: 0.5, w: 1, h: 1 }, 2],
    ] as const) {
      const end = animFrameAt(sinks, sinks.durMs, b)
      const start = animFrameAt(rises, 0, b)
      expect([end.scaleX, end.scaleY, start.scaleX, start.scaleY]).toEqual(
        [times, times, times, times].map((n) => expect.closeTo(n)),
      )
      expect(b.y + end.dy - (times * b.h) / 2).toBeCloseTo(1)
      expect(start.dy).toBeCloseTo(end.dy)
      expect(end.dx).toBe(0)
      expect(b.x + start.dx).toBeCloseTo(0.5)
    }
    expect(presetProgram('spin')).toBeNull()
  })
})
