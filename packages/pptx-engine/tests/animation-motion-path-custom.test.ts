import { describe, expect, it } from 'vitest'
import {
  buildTimingXml,
  holdLockedPaths,
  lockedPathOrigins,
  readSlideTimingXml,
  type Slide,
  type SlideAnimation,
} from '../src/index'
import {
  modelMotionPath,
  motionPathPresetOf,
  motionPathPresetPar,
  shiftMotionPath,
} from '../src/anim-paths'
import { animFrameAt, parProgram } from '../src/anim-behaviors'

const own = (more: Partial<SlideAnimation> = {}): SlideAnimation => ({
  spid: 2,
  effect: 'motionPath',
  trigger: 'onClick',
  durationMs: 2000,
  delayMs: 0,
  motionPath: 'M 0 0 L 0.1 0.2 L 0.3 0.05',
  ...more,
})
const sld = (anims: SlideAnimation[]) => `<p:sld>${buildTimingXml(anims)}</p:sld>`

/** A slide as far as locked paths look at it: its timing and where its objects sit. */
const slideWith = (anims: SlideAnimation[], at: { x: number; y: number }): Slide =>
  ({
    path: 'ppt/slides/slide1.xml',
    bodySuffix: sld(anims),
    elements: [
      {
        anchor: { originalXml: '<p:sp><p:nvSpPr><p:cNvPr id="2" name="a"/></p:nvSpPr></p:sp>' },
        transform: { offset: { ...at, cx: 1000, cy: 1000 }, rot: 0, flipH: false, flipV: false },
      },
    ],
  }) as unknown as Slide

describe('a motion path of its own', () => {
  it('is written as PowerPoint writes a drawn path: preset 0, eased, a type for every point, no end marker', () => {
    const xml = sld([own()])
    expect(xml).toContain(
      'presetID="0" presetClass="path" presetSubtype="0" accel="50000" decel="50000" fill="hold" grpId="0" nodeType="clickEffect"',
    )
    expect(xml).toContain(
      '<p:animMotion origin="layout" path="M 0 0 L 0.1 0.2 L 0.3 0.05 " pathEditMode="relative" ptsTypes="AAA">',
    )
    expect(readSlideTimingXml(xml)).toEqual([own()])
  })

  it('counts a curve and a closing Z as PowerPoint counts points', () => {
    const curve = 'M 0.1 0.1 C 0.2 0 0.2 -0.1 0.3 0 C 0.3 0 0.4 0.2 0.4 0.2 L 0.5 0.2'
    expect(sld([own({ motionPath: curve })])).toContain(
      `path="${curve} " pathEditMode="relative" ptsTypes="AAAA"`,
    )
    expect(sld([own({ motionPath: 'M 0 0 L 0.1 0 L 0.1 0.1 Z' })])).toContain(
      'path="M 0 0 L 0.1 0 L 0.1 0.1 Z " pathEditMode="relative" ptsTypes="AAA"',
    )
  })

  // the effect node PowerPoint for Mac saved for a curve drawn with four clicks
  const DRAWN =
    '<p:par><p:cTn id="13" presetID="0" presetClass="path" presetSubtype="0" accel="50000" decel="50000" fill="hold" grpId="0" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>' +
    '<p:animMotion origin="layout" path="M 0.13125 0.07963 C 0.18125 0.00162 0.23125 -0.07616 0.28125 -0.05394 C 0.33125 -0.03171 0.38125 0.19074 0.43125 0.21296 C 0.48125 0.23518 0.53125 0.15741 0.58125 0.07963 " pathEditMode="relative" ptsTypes="AAAA">' +
    '<p:cBhvr><p:cTn id="14" dur="2000" fill="hold"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr></p:animMotion></p:childTnLst></p:cTn></p:par>'
  const inTiming = (par: string): string =>
    sld([own()]).replace(/<p:par><p:cTn id="\d+" presetID[\s\S]*?<\/p:par>/, par)

  it('reads a path PowerPoint drew as one of its own and writes the same effect node back', () => {
    const back = readSlideTimingXml(inTiming(DRAWN))
    expect(back).toHaveLength(1)
    expect(back[0]!.presetXml).toBeUndefined()
    expect(back[0]!.motionPath).toBe(
      'M 0.13125 0.07963 C 0.18125 0.00162 0.23125 -0.07616 0.28125 -0.05394 C 0.33125 -0.03171 0.38125 0.19074 0.43125 0.21296 C 0.48125 0.23518 0.53125 0.15741 0.58125 0.07963',
    )
    const again = sld(back)
    const strip = (xml: string) => xml.replace(/ id="\d+"/g, '')
    expect(strip(again)).toContain(strip(DRAWN))
  })

  it('a path written the earlier way, or touched by Edit Points in PowerPoint, keeps its bytes', () => {
    const earlier = DRAWN.replace(' accel="50000" decel="50000"', '')
      .replace('0.07963 " pathEditMode', '0.07963 E" pathEditMode')
      .replace(' ptsTypes="AAAA"', '')
    const edited = DRAWN.replace(' ptsTypes="AAAA"', ' rAng="0" ptsTypes="AAAA"')
    for (const par of [earlier, edited]) {
      const back = readSlideTimingXml(inTiming(par))
      expect(back[0]!.presetXml).toBe(par)
      const strip = (xml: string) => xml.replace(/ id="\d+"/g, '')
      expect(strip(sld(back))).toContain(strip(par))
    }
  })

  it('keeps Origin > Locked through a save, on a path of its own and on a preset', () => {
    const preset = own({
      motionPath: modelMotionPath(motionPathPresetOf(38)!.path),
      pathPreset: 38,
      pathLocked: true,
    })
    const xml = sld([own({ pathLocked: true }), preset])
    expect(xml.match(/pathEditMode="fixed"/g)).toHaveLength(2)
    const back = readSlideTimingXml(xml)
    expect(back).toEqual([own({ pathLocked: true }), preset])
    expect(back.some((a) => a.presetXml)).toBe(false)
  })

  it('leaves an unlocked path without the flag', () => {
    expect(readSlideTimingXml(sld([own()]))[0]).not.toHaveProperty('pathLocked')
  })
})

describe('shiftMotionPath', () => {
  it('moves the absolute points and leaves the relative ones as they are written', () => {
    expect(shiftMotionPath('M 0 0 L 0.25 0 C 0.3 0.1 0.3 0.2 0.25 0.3 Z E', 0.1, -0.05)).toBe(
      'M 0.1 -0.05 L 0.35 -0.05 C 0.4 0.05 0.4 0.15 0.35 0.25 Z E',
    )
    expect(shiftMotionPath('M 0 0 l 0.036 0 c 0.01 0 0.02 0.01 0.02 0.02 E', 0.5, 0.5)).toBe(
      'M 0.5 0.5 l 0.036 0 c 0.01 0 0.02 0.01 0.02 0.02 E',
    )
    expect(shiftMotionPath('m 0 0 0.1 0', 0.2, 0)).toBe('m 0.2 0 0.1 0')
  })

  it('reads an upper-case exponent as part of its number, not as the end command', () => {
    expect(shiftMotionPath('M 0 0 L 4.16667E-6 0.2 L 0.3 0.05 E', 0.1, 0.1)).toBe(
      'M 0.1 0.1 L 0.1 0.3 L 0.4 0.15 E',
    )
    expect(sld([own({ motionPath: 'M 0 0 L 4.16667E-6 0.2 L 0.3 0.05' })])).toContain(
      'ptsTypes="AAA"',
    )
    const box = { x: 0.25, y: 0.25, w: 0.2, h: 0.1 }
    const end = (path: string) =>
      animFrameAt(parProgram(motionPathPresetPar({ id: 0, name: 'p', path }))!, 2000, box)
    expect(end('M 0 0 L 0.25 1E-6 E').dy).toBeCloseTo(1e-6)
  })

  it('plays a path with a stray number after its close without hanging', () => {
    const box = { x: 0.25, y: 0.25, w: 0.2, h: 0.1 }
    const par = motionPathPresetPar({ id: 0, name: 'p', path: 'M 0 0 L 0.25 0 Z 5 E' })
    expect(animFrameAt(parProgram(par)!, 2000, box).dx).toBeCloseTo(0)
  })
})

describe('a locked path when its object is moved', () => {
  const size = { cx: 10000, cy: 5000 }

  it('stays where it is on the slide', () => {
    const slide = slideWith([own({ pathLocked: true })], { x: 0, y: 0 })
    const before = lockedPathOrigins([slide])
    slide.elements[0]!.transform.offset.x = 1000
    slide.elements[0]!.transform.offset.y = 500
    holdLockedPaths([slide], before, size)
    expect(readSlideTimingXml(slide.bodySuffix)).toEqual([
      own({ pathLocked: true, motionPath: 'M -0.1 -0.1 L 0 0.1 L 0.2 -0.05' }),
    ])
    expect(slide.structureDirty).toBe(true)
  })

  it('goes with the object when it is unlocked', () => {
    const slide = slideWith([own()], { x: 0, y: 0 })
    const xml = slide.bodySuffix
    const before = lockedPathOrigins([slide])
    slide.elements[0]!.transform.offset.x = 1000
    holdLockedPaths([slide], before, size)
    expect(before.size).toBe(0)
    expect(slide.bodySuffix).toBe(xml)
  })

  it('moves only the locked path of the object that moved', () => {
    const other = own({ spid: 3, pathLocked: true })
    const slide = slideWith([own({ pathLocked: true }), own(), other], { x: 0, y: 0 })
    const before = lockedPathOrigins([slide])
    slide.elements[0]!.transform.offset.x = 2000
    holdLockedPaths([slide], before, size)
    const back = readSlideTimingXml(slide.bodySuffix)
    expect(back.map((a) => a.motionPath)).toEqual([
      'M -0.2 0 L -0.1 0.2 L 0.1 0.05',
      'M 0 0 L 0.1 0.2 L 0.3 0.05',
      'M 0 0 L 0.1 0.2 L 0.3 0.05',
    ])
  })

  it('leaves the timing byte for byte when nothing moved', () => {
    const slide = slideWith([own({ pathLocked: true })], { x: 0, y: 0 })
    const xml = slide.bodySuffix
    holdLockedPaths([slide], lockedPathOrigins([slide]), size)
    expect(slide.bodySuffix).toBe(xml)
    expect(slide.structureDirty).toBeUndefined()
  })
})
