import { describe, expect, it } from 'vitest'
import { buildTimingXml, readSlideTimingXml, type SlideAnimation } from '../src/index'
import {
  MOTION_PATH_FAMILIES,
  MOTION_PATH_PRESETS,
  modelMotionPath,
  motionPathFamilyOf,
  motionPathPresetByPath,
  motionPathPresetOf,
  motionPathPresetPar,
  reverseMotionPath,
} from '../src/anim-paths'
import { animFrameAt, parProgram } from '../src/anim-behaviors'

const path = (id: number, more: Partial<SlideAnimation> = {}): SlideAnimation => ({
  spid: 2,
  effect: 'motionPath',
  trigger: 'onClick',
  durationMs: 2000,
  delayMs: 0,
  motionPath: modelMotionPath(motionPathPresetOf(id)!.path),
  pathPreset: id,
  ...more,
})
const sld = (anims: SlideAnimation[]) => `<p:sld>${buildTimingXml(anims)}</p:sld>`
const effectPar = (xml: string) =>
  /<p:par><p:cTn id="\d+" presetID[\s\S]*?<\/p:par>/.exec(xml)![0].replace(/ id="\d+"/g, '')

describe("PowerPoint's preset motion paths", () => {
  it('has the 64 presets, each with its own id, name and path', () => {
    expect(MOTION_PATH_PRESETS).toHaveLength(64)
    expect(new Set(MOTION_PATH_PRESETS.map((p) => p.id))).toEqual(
      new Set(Array.from({ length: 64 }, (_, i) => i + 1)),
    )
    expect(new Set(MOTION_PATH_PRESETS.map((p) => p.name)).size).toBe(64)
    expect(new Set(MOTION_PATH_PRESETS.map((p) => modelMotionPath(p.path))).size).toBe(64)
    for (const p of MOTION_PATH_PRESETS) {
      expect(motionPathPresetByPath(modelMotionPath(p.path)), p.name).toBe(p)
    }
  })

  it('writes Zigzag the way PowerPoint does', () => {
    expect(effectPar(sld([path(38)]))).toBe(
      '<p:par><p:cTn presetID="38" presetClass="path" presetSubtype="0" accel="50000" decel="50000" fill="hold" grpId="0" nodeType="clickEffect">' +
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:iterate type="lt"><p:tmPct val="0"/></p:iterate><p:childTnLst>' +
        '<p:animMotion origin="layout" path="M 0 0 L 0.016 0.099 L 0.031 0 L 0.047 0.099 L 0.063 0 L 0.078 0.099 L 0.094 0 L 0.109 0.099 L 0.125 0 L 0.141 0.099 L 0.156 0 L 0.172 0.099 L 0.187 0 L 0.203 0.099 L 0.219 0 L 0.234 0.099 L 0.25 0 E" pathEditMode="relative" ptsTypes="">' +
        '<p:cBhvr><p:cTn dur="2000" fill="hold"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl>' +
        '<p:attrNameLst><p:attrName>ppt_x</p:attrName><p:attrName>ppt_y</p:attrName></p:attrNameLst>' +
        '</p:cBhvr></p:animMotion></p:childTnLst></p:cTn></p:par>',
    )
  })

  it('reads every preset back as itself, at any length', () => {
    for (const p of MOTION_PATH_PRESETS) {
      for (const durationMs of [2000, 750]) {
        const own = path(p.id, { durationMs })
        const back = readSlideTimingXml(sld([own]))
        expect(back, p.name).toEqual([own])
        expect(back[0]!.presetXml, p.name).toBeUndefined()
      }
    }
  })

  it('a closed path keeps the Z PowerPoint ends it with and takes no end marker', () => {
    expect(sld([path(1)])).toContain('C -0.125 0.056 -0.069 0 0 0 Z" pathEditMode')
  })

  it('a path that is no longer the preset is written as a custom path', () => {
    const xml = sld([path(63, { motionPath: 'M 0 0 L 0.4 0' })])
    expect(xml).toContain(
      'presetID="0" presetClass="path" presetSubtype="0" accel="50000" decel="50000"',
    )
    expect(xml).not.toContain('<p:iterate')
    expect(readSlideTimingXml(xml)[0]!.pathPreset).toBeUndefined()
  })

  it('a plain path that happens to be a preset path stays a custom path', () => {
    const { pathPreset: _id, ...plain } = path(63)
    const xml = sld([plain])
    expect(xml).toContain('presetID="0" presetClass="path"')
    expect(readSlideTimingXml(xml)).toEqual([plain])
  })

  it('a preset PowerPoint wrote with another easing keeps its bytes', () => {
    const xml = sld([path(63)]).replace('accel="50000" decel="50000"', 'accel="20000"')
    const back = readSlideTimingXml(xml)[0]!
    expect(back.pathPreset).toBeUndefined()
    expect(back.presetXml).toContain('accel="20000"')
  })

  it('plays eased: slow at both ends, half way at half time', () => {
    const program = parProgram(motionPathPresetPar(motionPathPresetOf(63)!))!
    const box = { x: 0.5, y: 0.5, w: 0.2, h: 0.1 }
    const dx = (f: number) => animFrameAt(program, f * program.durMs, box).dx
    expect(dx(0.5)).toBeCloseTo(0.125, 3)
    expect(dx(0.1)).toBeLessThan(0.025)
    expect(dx(0.9)).toBeGreaterThan(0.225)
    expect(dx(1)).toBeCloseTo(0.25, 5)
  })

  it("groups 63 presets into PowerPoint for Mac's twelve families; Buzz Saw is in none", () => {
    expect(MOTION_PATH_FAMILIES.map((f) => [f.id, f.group, f.presets.length])).toEqual([
      ['arcs', 'basic', 4],
      ['lines', 'basic', 6],
      ['loops', 'basic', 3],
      ['shapes', 'basic', 11],
      ['turns', 'basic', 4],
      ['bounce', 'complex', 2],
      ['invertedShape', 'complex', 2],
      ['specialCurve', 'complex', 5],
      ['specialShape', 'complex', 12],
      ['spiral', 'complex', 2],
      ['star', 'complex', 4],
      ['waves', 'complex', 8],
    ])
    const placed = MOTION_PATH_FAMILIES.flatMap((f) => f.presets)
    expect(placed.every(Boolean)).toBe(true)
    expect(new Set(placed).size).toBe(63)
    expect(MOTION_PATH_PRESETS.filter((p) => !placed.includes(p)).map((p) => p.name)).toEqual([
      'BuzzSaw',
    ])
    expect(MOTION_PATH_FAMILIES.map((f) => f.presets[0]!.name)).toEqual([
      'ArcDown',
      'Down',
      'HorizontalFigure8',
      'Circle',
      'TurnDown',
      'BounceLeft',
      'InvertedSquare',
      'Figure8Four',
      'Bean',
      'SpiralLeft',
      '4PointStar',
      'CurvyLeft',
    ])
    expect(motionPathFamilyOf(motionPathPresetOf(45))!.id).toBe('specialCurve')
    expect(motionPathFamilyOf(motionPathPresetOf(25))).toBeUndefined()
    expect(motionPathFamilyOf(undefined)).toBeUndefined()
  })

  it('reverses a path where it lies: an open one starts at its old end, a closed one at the same point', () => {
    expect(reverseMotionPath('M 0 0 L 0.25 0')).toBe('M 0.25 0 L 0 0')
    expect(reverseMotionPath('M 0 0 L 0.1 0 C 0.2 0 0.3 0.1 0.3 0.2 E')).toBe(
      'M 0.3 0.2 C 0.3 0.1 0.2 0 0.1 0 L 0 0',
    )
    expect(reverseMotionPath('M 0 0 l 0.1 0 l 0 0.1 c 0.1 0 0.1 0.1 0.2 0.1')).toBe(
      'M 0.3 0.2 C 0.2 0.2 0.2 0.1 0.1 0.1 L 0.1 0 L 0 0',
    )
    expect(reverseMotionPath('M 0 0 L 0.25 0 L 0.25 0.25 L 0 0.25 L 0 0 Z')).toBe(
      'M 0 0 L 0 0.25 L 0.25 0.25 L 0.25 0 L 0 0 Z',
    )
    // a path closed by its Z alone gets the closing side as a line
    expect(reverseMotionPath('M 0 0 L 0.2 0 L 0.2 0.2 Z')).toBe('M 0 0 L 0.2 0.2 L 0.2 0 L 0 0 Z')
  })

  it('a preset reversed is a custom path; reversed again it is the preset once more', () => {
    for (const id of [63, 1, 37, 16]) {
      const preset = motionPathPresetOf(id)!
      const once = reverseMotionPath(preset.path)
      expect(motionPathPresetByPath(once), preset.name).toBeUndefined()
      expect(reverseMotionPath(once), preset.name).toBe(modelMotionPath(preset.path))
    }
    const xml = sld([path(63, { motionPath: reverseMotionPath(motionPathPresetOf(63)!.path) })])
    expect(xml).toContain('presetID="0" presetClass="path"')
    expect(xml).toContain('path="M 0.25 0 L 0 0 " pathEditMode="relative" ptsTypes="AA"')
    expect(readSlideTimingXml(xml)[0]!.motionPath).toBe('M 0.25 0 L 0 0')
  })
})
