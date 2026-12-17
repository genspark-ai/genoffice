/**
 * Timing > Repeat (`repeatCount` on the effect's node, an `onNext` end condition for
 * Until Next Click): kept with the effect and read for the player.
 */
import { describe, it, expect } from 'vitest'
import { buildTimingXml, readSlideTimingXml, type SlideAnimation } from '../src/index'
import { parProgram, parRepeat } from '../src/anim-behaviors'

const fade: SlideAnimation = {
  spid: 4,
  effect: 'fade',
  trigger: 'onClick',
  durationMs: 500,
  delayMs: 0,
}
const body = (timing: string): string => `</p:cSld>${timing}</p:sld>`
/** The effect as a file holds it with a repeat on its node */
function repeated(count: string, untilNext = false, durationMs = 500): SlideAnimation {
  const xml = buildTimingXml([{ ...fade, durationMs }]).replace(
    /(<p:cTn id="\d+") (presetID=)/,
    `$1 repeatCount="${count}" $2`,
  )
  const at = xml.indexOf('<p:childTnLst>', xml.indexOf('repeatCount='))
  const end = '<p:endCondLst><p:cond evt="onNext" delay="0"/></p:endCondLst>'
  return readSlideTimingXml(body(untilNext ? xml.slice(0, at) + end + xml.slice(at) : xml))[0]!
}

describe('an effect that repeats', () => {
  it('keeps its bytes, and so its repeat when the list is written again', () => {
    const read = repeated('3000')
    expect(read).toMatchObject({ spid: 4, effect: 'fade', durationMs: 500 })
    expect(read.presetXml).toContain('repeatCount="3000"')
    const again = readSlideTimingXml(body(buildTimingXml([fade, read])))
    expect(again.map((a) => (a.presetXml ? parRepeat(a.presetXml) : null))).toEqual([null, 3])
  })

  it('leaves the wait of what follows it as set, however often it is written again', () => {
    const next: SlideAnimation = { ...fade, spid: 5, trigger: 'afterPrev', delayMs: 250 }
    let list = [repeated('3000'), next]
    // written to start once all three passes are over
    expect(buildTimingXml(list)).toContain('<p:cond delay="1750"/>')
    for (let i = 0; i < 3; i++) list = readSlideTimingXml(body(buildTimingXml(list)))
    expect(list.map((a) => [a.trigger, a.delayMs])).toEqual([
      ['onClick', 0],
      ['afterPrev', 250],
    ])
  })

  it('keeps that start a whole number of milliseconds for a count with a fraction', () => {
    const odd = repeated('2500', false, 333)
    const next: SlideAnimation = { ...fade, spid: 5, trigger: 'afterPrev', delayMs: 250 }
    const xml = buildTimingXml([odd, next])
    expect(xml).not.toMatch(/delay="\d+\.\d+"/)
    expect(readSlideTimingXml(body(xml))[1]!.delayMs).toBe(250)
  })

  it('is read as a number of times, until the next click, or until the slide ends', () => {
    expect(parRepeat(repeated('2000').presetXml!)).toBe(2)
    expect(parRepeat(repeated('2500').presetXml!)).toBe(2.5)
    expect(parRepeat(repeated('indefinite').presetXml!)).toBe('forever')
    expect(parRepeat(repeated('indefinite', true).presetXml!)).toBe('untilNext')
  })

  it('is once for a count of one and for an effect without a count', () => {
    expect(parRepeat(repeated('1000').presetXml!)).toBeNull()
    expect(
      parRepeat('<p:par><p:cTn id="5" presetID="10" presetClass="entr"></p:cTn></p:par>'),
    ).toBeNull()
  })

  it('plays the program of one pass', () => {
    expect(parProgram(repeated('indefinite').presetXml!)?.durMs).toBe(500)
    expect(parProgram(repeated('4000').presetXml!)?.durMs).toBe(500)
  })
})
