import { buildTimingXml, readSlideTimingXml } from '@genoffice/pptx-engine'
import { describe, expect, it } from 'vitest'
import {
  buildSteps,
  computeNodeStates,
  hasLiveRepeat,
  pieceAnimState,
  repeatsOn,
} from '../src/renderer/animation-play'
import type { AnimationItem } from '../src/shared/ipc'

/** A 500 ms fade as a file holds it with Timing > Repeat set */
function fadeXml(count: string, untilNext = false): string {
  const xml = buildTimingXml([
    { spid: 4, effect: 'fade', trigger: 'onClick', durationMs: 500, delayMs: 0 },
  ]).replace(/(<p:cTn id="\d+") (presetID=)/, `$1 repeatCount="${count}" $2`)
  const at = xml.indexOf('<p:childTnLst>', xml.indexOf('repeatCount='))
  const end = '<p:endCondLst><p:cond evt="onNext" delay="0"/></p:endCondLst>'
  const timing = untilNext ? xml.slice(0, at) + end + xml.slice(at) : xml
  return readSlideTimingXml(`</p:cSld>${timing}</p:sld>`)[0]!.presetXml!
}
const item = (o: Partial<AnimationItem> & Pick<AnimationItem, 'sourceId'>): AnimationItem => ({
  targetName: 'Shape',
  effect: 'fade',
  trigger: 'onClick',
  durationMs: 500,
  delayMs: 0,
  ...o,
})
/** How far into its pass a kept effect is (ms); undefined once it rests */
const passMs = (st: { fx?: Array<{ ms: number }> } | undefined) => st?.fx?.at(-1)?.ms
const H = 540
const W = 960

describe('a counted repeat', () => {
  const steps = buildSteps([
    item({ sourceId: 'a', presetXml: fadeXml('3000') }),
    item({ sourceId: 'b', trigger: 'afterPrev' }),
  ])

  it('holds what comes after it until its last pass', () => {
    expect(steps[0]!.items.map((t) => [t.startMs, t.endMs])).toEqual([
      [0, 1500],
      [1500, 2000],
    ])
  })

  it('starts over each pass and rests when the last is done', () => {
    const at = (ms: number) => passMs(computeNodeStates(steps, 0, ms, H, W).get('a'))
    expect(at(125)).toBeCloseTo(125)
    expect(at(625)).toBeCloseTo(125)
    expect(at(1375)).toBeCloseTo(375)
    expect(at(1600)).toBeUndefined()
    expect(passMs(computeNodeStates(steps, 1, null, H, W).get('a'))).toBeUndefined()
  })
})

describe('a repeat of an effect built by letter', () => {
  const TGT = '<p:tgtEl><p:spTgt spid="2"/></p:tgtEl>'
  const xml =
    '<p:par><p:cTn id="5" presetID="10" presetClass="entr" presetSubtype="0" repeatCount="2000" fill="hold" nodeType="clickEffect">' +
    '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:iterate type="lt"><p:tmPct val="10000"/></p:iterate><p:childTnLst>' +
    `<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="7" dur="500"/>${TGT}</p:cBhvr></p:animEffect>` +
    '</p:childTnLst></p:cTn></p:par>'
  const steps = buildSteps([item({ sourceId: 'a', presetXml: xml, buildUnits: 5 })])
  const lastLetter = (ms: number) =>
    passMs(pieceAnimState(computeNodeStates(steps, 0, ms, H, W).get('a')!, 4, 5))

  it('starts its next pass once the last letter has played through', () => {
    expect(steps[0]!.totalMs).toBe(2 * (500 + 4 * 50))
    // the last letter starts 200 ms in and is 10 ms short of done as the pass ends
    expect(lastLetter(690)).toBeCloseTo(490)
    expect(lastLetter(700 + 690)).toBeCloseTo(490)
  })
})

describe('a count with a fraction', () => {
  const steps = buildSteps([item({ sourceId: 'a', presetXml: fadeXml('2500') })])

  it('rests part way through its last pass', () => {
    expect(steps[0]!.totalMs).toBe(1250)
    expect(passMs(computeNodeStates(steps, 0, 1100, H, W).get('a'))).toBeCloseTo(100)
    expect(passMs(computeNodeStates(steps, 0, 1250, H, W).get('a'))).toBeCloseTo(250)
    expect(passMs(computeNodeStates(steps, 1, null, H, W).get('a'))).toBeCloseTo(250)
  })
})

describe('a repeat with no end of its own', () => {
  const steps = buildSteps([
    item({ sourceId: 'a', presetXml: fadeXml('indefinite', true) }),
    item({ sourceId: 'b', presetXml: fadeXml('indefinite') }),
    item({ sourceId: 'c' }),
  ])
  const clock = (now: number) => ({ now, starts: [1000, 5000] })

  it('takes one pass of its step, so the next click is not kept waiting', () => {
    expect(steps[0]!.totalMs).toBe(500)
  })

  it('goes on by the clock once its step is done', () => {
    const at = (now: number) => computeNodeStates(steps, 1, null, H, W, clock(now)).get('a')!
    expect(at(1000 + 2125).hidden).toBe(false)
    expect(passMs(at(1000 + 2125))).toBeCloseTo(125)
    expect(passMs(at(1000 + 4875))).toBeCloseTo(375)
  })

  it('rests without a clock, and for a step landed on already played', () => {
    expect(passMs(computeNodeStates(steps, 1, null, H, W).get('a'))).toBeUndefined()
    const landed = { now: 9000, starts: [] }
    expect(passMs(computeNodeStates(steps, 1, null, H, W, landed).get('a'))).toBeUndefined()
  })

  it('until the next click ends when that click starts something; until the end of the slide does not', () => {
    // step 1 running: a rests, and b is on its first pass
    const running = computeNodeStates(steps, 1, 100, H, W, clock(5100))
    expect(passMs(running.get('a'))).toBeUndefined()
    expect(passMs(running.get('b'))).toBeCloseTo(100)
    // steps 0 and 1 done, step 2 running: b still repeats
    const later = computeNodeStates(steps, 2, 100, H, W, clock(5000 + 2125))
    expect(passMs(later.get('a'))).toBeUndefined()
    expect(passMs(later.get('b'))).toBeCloseTo(125)
    expect(repeatsOn('untilNext', 0, 1, false)).toBe(true)
    expect(repeatsOn('untilNext', 0, 1, true)).toBe(false)
    expect(repeatsOn('untilNext', 0, 2, false)).toBe(false)
    expect(repeatsOn('forever', 0, 3, true)).toBe(true)
    expect(repeatsOn(3, 0, 1, false)).toBe(false)
  })

  it('keeps the page moving only while one of them is on and its start is known', () => {
    expect(hasLiveRepeat(steps, 0, false, [])).toBe(false)
    expect(hasLiveRepeat(steps, 1, false, [1000])).toBe(true)
    expect(hasLiveRepeat(steps, 1, true, [1000])).toBe(false)
    expect(hasLiveRepeat(steps, 2, false, [1000, 5000])).toBe(true)
    expect(hasLiveRepeat(steps, 2, false, [1000])).toBe(false)
  })
})
