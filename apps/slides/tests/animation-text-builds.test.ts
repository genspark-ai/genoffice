import { describe, expect, it } from 'vitest'
import { parProgram, presetProgram } from '@genoffice/pptx-engine/anim-behaviors'
import type {
  GlyphRun,
  RenderNode,
  RenderTextLayout,
  ShapeRenderNode,
  TextLine,
} from '@genoffice/pptx-render'
import { animBuildOf, animTextStyles } from '../src/main/anim-text'
import { animPieces, buildSlots, reflowText, restylePieces } from '../src/renderer/anim-text'
import {
  animStateKey,
  buildSteps,
  buildUnitOf,
  computeNodeStates,
  paragraphBodyState,
  pieceAnimState,
  resolveAnimState,
  unbuiltAnimState,
} from '../src/renderer/animation-play'
import type { AnimTextVariant, AnimationItem } from '../src/shared/ipc'

const TGT = '<p:tgtEl><p:spTgt spid="2"/></p:tgtEl>'
const SHOW =
  '<p:set><p:cBhvr><p:cTn id="6" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>' +
  `${TGT}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>` +
  '<p:to><p:strVal val="visible"/></p:to></p:set>'
const FADE = `<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="7" dur="500"/>${TGT}</p:cBhvr></p:animEffect>`
const BOLD =
  '<p:set><p:cBhvr override="childStyle"><p:cTn id="6" dur="500" fill="hold"/>' +
  `${TGT}<p:attrNameLst><p:attrName>style.fontWeight</p:attrName></p:attrNameLst></p:cBhvr>` +
  '<p:to><p:strVal val="bold"/></p:to></p:set>'
const GROW = `<p:anim to="1.5" calcmode="lin" valueType="num"><p:cBhvr override="childStyle"><p:cTn id="6" dur="500" fill="hold"/>${TGT}<p:attrNameLst><p:attrName>style.fontSize</p:attrName></p:attrNameLst></p:cBhvr></p:anim>`

const par = (cls: string, iterate: string, body: string): string =>
  `<p:par><p:cTn id="5" presetID="10" presetClass="${cls}" presetSubtype="0" fill="hold" nodeType="clickEffect">` +
  `<p:stCondLst><p:cond delay="0"/></p:stCondLst>${iterate}<p:childTnLst>${body}</p:childTnLst></p:cTn></p:par>`
const byLetter = '<p:iterate type="lt"><p:tmPct val="10000"/></p:iterate>'

const item = (o: Partial<AnimationItem>): AnimationItem => ({
  sourceId: 's',
  targetName: 'Shape',
  effect: 'fade',
  trigger: 'onClick',
  durationMs: 500,
  delayMs: 0,
  ...o,
})

describe('the build an effect declares', () => {
  it('is read from the iterate element: by letter, a share of the effect between letters', () => {
    expect(parProgram(par('entr', byLetter, SHOW + FADE))?.build).toEqual({
      unit: 'letter',
      stepMs: 50,
      backwards: false,
    })
  })

  it('by word with a fixed delay, and backwards', () => {
    const it2 = '<p:iterate type="wd" backwards="1"><p:tmAbs val="25"/></p:iterate>'
    expect(parProgram(par('entr', it2, SHOW + FADE))?.build).toEqual({
      unit: 'word',
      stepMs: 25,
      backwards: true,
    })
  })

  it('is none for an effect built by element, or with no wait when every letter would look the same', () => {
    const zero = '<p:iterate type="lt"><p:tmPct val="0"/></p:iterate>'
    const el = '<p:iterate type="el"><p:tmPct val="10000"/></p:iterate>'
    expect(parProgram(par('entr', zero, SHOW + FADE))?.build).toBeUndefined()
    expect(parProgram(par('entr', el, SHOW + FADE))?.build).toBeUndefined()
  })

  it('with no wait is still by letter when the effect works from the size of its target', () => {
    const zero = '<p:iterate type="lt"><p:tmAbs val="0"/></p:iterate>'
    const fly = `<p:anim from="(-#ppt_w/2)" to="(#ppt_x)" calcmode="lin" valueType="num"><p:cBhvr><p:cTn dur="500" fill="hold"/>${TGT}<p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst></p:cBhvr></p:anim>`
    const slide = fly.replace('(-#ppt_w/2)', '0')
    const spin = `<p:animRot by="21600000"><p:cBhvr><p:cTn dur="500" fill="hold"/>${TGT}<p:attrNameLst><p:attrName>r</p:attrName></p:attrNameLst></p:cBhvr></p:animRot>`
    const build = { unit: 'letter', stepMs: 0, backwards: false }
    expect(parProgram(par('entr', zero, SHOW + fly))?.build).toEqual(build)
    expect(parProgram(par('emph', zero, spin))?.build).toEqual(build)
    expect(parProgram(par('entr', zero, SHOW + slide))?.build).toBeUndefined()
    expect(parProgram(par('entr', '', SHOW + fly))?.build).toBeUndefined()
  })

  it('a preset written with a build of no wait is by letter when it turns or sizes its target', () => {
    expect(presetProgram('spinner')?.build).toEqual({ unit: 'letter', stepMs: 0, backwards: false })
    expect(presetProgram('growTurn')?.build?.unit).toBe('letter')
    expect(presetProgram('blinds')?.build).toBeUndefined()
    expect(presetProgram('darken')?.build).toBeUndefined()
  })
})

describe('a text effect picked from the gallery plays letter after letter at its own wait', () => {
  const picked = (effect: AnimationItem['effect'], durationMs: number, buildUnits: number) =>
    buildSteps([item({ effect, durationMs, buildUnits })])[0]!.totalMs

  it('lasts its own length and one wait for every further letter', () => {
    expect(picked('whip', 500, 5)).toBe(500 + 4 * 50)
    expect(picked('drop', 1000, 3)).toBe(1000 + 2 * 500)
    expect(picked('wave', 500, 4)).toBe(500 + 3 * 50)
    expect(picked('brushColor', 500, 6)).toBe(500 + 5 * 20)
    expect(picked('flipOut', 1000, 2)).toBe(1000 + 100)
    // a longer effect keeps the wait as a share of it; Bold Reveal's is 25 ms whatever its length
    expect(picked('whip', 1000, 5)).toBe(1000 + 4 * 100)
    expect(picked('boldReveal', 0, 4)).toBe(1 + 3 * 25)
    // no wait: the letters of Font Color and Bold Flash go together
    expect(picked('fontColor', 2000, 5)).toBe(2000)
    expect(picked('boldFlash', 2000, 5)).toBe(2000)
  })

  it('each letter is at its own moment of the effect', () => {
    const whip = item({ effect: 'whip', durationMs: 500, buildUnits: 3 })
    const st = computeNodeStates(buildSteps([whip]), 0, 300, 540, 960).get('s')!
    expect(buildUnitOf(st)).toBe('letter')
    const box = { x: 0, y: 0, w: 96, h: 54 }
    const at = (i: number) => resolveAnimState(pieceAnimState(st, i, 3), box, 960, 540)
    // 300, 250 and 200 ms in: past the swing, at its peak, on the way to it
    expect(at(1).dx).toBeCloseTo(96)
    expect(at(0).dx).toBeCloseTo(96 * 0.8)
    expect(at(2).dx).toBeCloseTo(96 * 0.8)
    expect(at(2).opacity).toBeCloseTo(0.8)
  })
})

describe('an effect built by letter plays on each letter in turn', () => {
  const built = item({ presetXml: par('entr', byLetter, SHOW + FADE), buildUnits: 5 })

  it('lasts until its last letter is done', () => {
    expect(buildSteps([built])[0]!.totalMs).toBe(500 + 4 * 50)
    expect(buildSteps([{ ...built, buildUnits: 1 }])[0]!.totalMs).toBe(500)
    expect(buildSteps([{ ...built, buildUnits: undefined }])[0]!.totalMs).toBe(500)
  })

  it('an effect after it waits for the last letter', () => {
    const next = item({ sourceId: 'b', trigger: 'afterPrev' })
    expect(buildSteps([built, next])[0]!.items[1]!.startMs).toBe(700)
  })

  it('gives each letter its own moment: the first is ahead, the last not yet there', () => {
    const st = computeNodeStates(buildSteps([built]), 0, 120, 540, 960).get('s')!
    expect(st.hidden).toBe(false)
    expect(buildUnitOf(st)).toBe('letter')
    const box = { x: 0, y: 0, w: 10, h: 10 }
    const at = (i: number) => resolveAnimState(pieceAnimState(st, i, 5), box, 960, 540)
    expect(at(0).hidden).toBe(false)
    expect(at(0).opacity).toBeCloseTo(120 / 500)
    expect(at(2).opacity).toBeCloseTo(20 / 500)
    expect(at(3).hidden).toBe(true)
    expect(at(4).hidden).toBe(true)
  })

  it('a letter whose turn is over is simply there while later ones still play', () => {
    const st = computeNodeStates(buildSteps([built]), 0, 620, 540, 960).get('s')!
    const first = pieceAnimState(st, 0, 5)
    expect(first.hidden).toBe(false)
    expect(first.fx).toEqual([])
    expect(pieceAnimState(st, 4, 5).fx).toHaveLength(1)
  })

  it('once the step is played nothing is built any more', () => {
    const st = computeNodeStates(buildSteps([built]), 1, null, 540, 960).get('s')!
    expect(st.hidden).toBe(false)
    expect(buildUnitOf(st)).toBeUndefined()
  })

  it('backwards starts from the last letter', () => {
    const back = item({
      presetXml: par(
        'entr',
        '<p:iterate type="lt" backwards="1"><p:tmPct val="10000"/></p:iterate>',
        SHOW + FADE,
      ),
      buildUnits: 5,
    })
    const st = computeNodeStates(buildSteps([back]), 0, 60, 540, 960).get('s')!
    expect(pieceAnimState(st, 4, 5).hidden).toBe(false)
    expect(pieceAnimState(st, 0, 5).hidden).toBe(true)
  })

  it('an exit takes the letters away one by one', () => {
    const out = FADE.replace('transition="in"', 'transition="out"')
    const exit = item({
      effect: 'fadeOut',
      presetXml: par('exit', byLetter, out),
      buildUnits: 3,
    })
    const st = computeNodeStates(buildSteps([exit]), 0, 520, 540, 960).get('s')!
    expect(st.hidden).toBe(false)
    expect(pieceAnimState(st, 0, 3).hidden).toBe(true)
    expect(pieceAnimState(st, 2, 3).hidden).toBe(false)
    expect(computeNodeStates(buildSteps([exit]), 1, null, 540, 960).get('s')!.hidden).toBe(true)
  })

  it("the shape's own body plays the effect once, from the start", () => {
    const st = computeNodeStates(buildSteps([built]), 0, 250, 540, 960).get('s')!
    const body = resolveAnimState(unbuiltAnimState(st), { x: 0, y: 0, w: 9, h: 9 }, 960, 540)
    expect(body.opacity).toBeCloseTo(0.5)
  })

  it('a held emphasis keeps every letter in its last frame', () => {
    const emph = item({ effect: 'pulse', presetXml: par('emph', byLetter, BOLD), buildUnits: 4 })
    const st = computeNodeStates(buildSteps([emph]), 1, null, 540, 960).get('s')!
    const last = resolveAnimState(pieceAnimState(st, 3, 4), { x: 0, y: 0, w: 9, h: 9 }, 960, 540)
    expect(last.text).toEqual({ bold: true })
  })
})

// the cases measured in PowerPoint for Mac: a Fade of 500 ms on "ab cd" / "ef"
describe('Light Speed kept from a file with a wait between letters', () => {
  const b = (inner: string, attrs: string) => `<p:anim${attrs}><p:cBhvr>${inner}</p:cBhvr></p:anim>`
  const ctn = (dur: number, more: string, delay: number) =>
    `<p:cTn dur="${dur}"${more} fill="hold"><p:stCondLst><p:cond delay="${delay}"/></p:stCondLst></p:cTn>`
  const name = (n: string) => `${TGT}<p:attrNameLst><p:attrName>${n}</p:attrName></p:attrNameLst>`
  const lin = ' calcmode="lin" valueType="num"'
  const body =
    SHOW +
    b(ctn(600, '', 0) + name('ppt_x'), ` from="(-#ppt_w/2)" to="(#ppt_x)"${lin}`) +
    b(ctn(200, ' decel="50000" autoRev="1"', 600) + name('xshear'), ` from="0" to="-1.0"${lin}`)
  const lightSpeed = (iterate: string) =>
    item({ durationMs: 1000, presetXml: par('entr', iterate, body) })

  it('leans each letter about its own middle, one after the other', () => {
    // a tenth of the 1000 ms effect between letters
    const steps = buildSteps([{ ...lightSpeed(byLetter), buildUnits: 3 }])
    expect(steps[0]!.totalMs).toBe(1200)
    const raw = computeNodeStates(steps, 0, 800, 540, 960).get('s')!
    expect(buildUnitOf(raw)).toBe('letter')
    const letter = (i: number) =>
      resolveAnimState(
        pieceAnimState(raw, i, 3),
        { x: 100 + 20 * i, y: 100, w: 20, h: 40 },
        960,
        540,
      )
    expect(letter(0).shearX).toBeCloseTo(-1)
    expect(Math.abs(letter(1).shearX!)).toBeLessThan(1)
    expect(letter(2).shearX ?? 0).toBe(0)
    expect(letter(2).hidden).toBe(false)
  })

  const zero = '<p:iterate type="lt"><p:tmPct val="0"/></p:iterate>'

  it('with no wait between letters every letter starts with the body, from its own width and about its own middle', () => {
    const steps = buildSteps([
      { ...lightSpeed(zero), buildUnits: 3, buildBody: true, delayMs: 300 },
    ])
    expect(steps[0]!.items[0]).toMatchObject({ startMs: 300, endMs: 1300 })
    const box = (i: number) => ({ x: 100 + 20 * i, y: 100, w: 20, h: 40 })
    const at = (ms: number, i: number) => {
      const raw = computeNodeStates(steps, 0, 300 + ms, 540, 960).get('s')!
      expect(buildUnitOf(raw)).toBe('letter')
      return resolveAnimState(pieceAnimState(raw, i, 3), box(i), 960, 540)
    }
    for (const i of [0, 1, 2]) {
      expect(at(1, i).hidden).toBe(false)
      // the letter's middle is half its own width left of the slide's edge
      expect(box(i).x + 10 + at(0.001, i).dx).toBeCloseTo(-10, 0)
      expect(at(800, i).shearX).toBeCloseTo(-1)
      expect(at(800, i).dx).toBeCloseTo(0)
    }
    const raw = computeNodeStates(steps, 0, 300 + 0.001, 540, 960).get('s')!
    const body = resolveAnimState(unbuiltAnimState(raw), { x: 100, y: 100, w: 60, h: 40 }, 960, 540)
    expect(130 + body.dx).toBeCloseTo(-30, 0)
  })

  it('with no wait a single letter is still its own target', () => {
    const one = computeNodeStates(
      buildSteps([{ ...lightSpeed(zero), buildUnits: 1 }]),
      0,
      800,
      540,
      960,
    )
    expect(buildUnitOf(one.get('s')!)).toBe('letter')
    const none = computeNodeStates(buildSteps([lightSpeed(zero)]), 0, 800, 540, 960)
    expect(buildUnitOf(none.get('s')!)).toBeUndefined()
  })

  it('without a build the text moves and leans as one block', () => {
    const raw = computeNodeStates(
      buildSteps([{ ...lightSpeed(''), buildUnits: 3 }]),
      0,
      800,
      540,
      960,
    )
    expect(buildUnitOf(raw.get('s')!)).toBeUndefined()
    const whole = resolveAnimState(raw.get('s')!, { x: 100, y: 100, w: 60, h: 40 }, 960, 540)
    expect(whole.shearX).toBeCloseTo(-1)
  })
})

describe('a build is timed as PowerPoint plays it', () => {
  const iter = (type: 'lt' | 'wd', tm: string, more = '') =>
    `<p:iterate type="${type}"${more}>${tm}</p:iterate>`
  const abs = (ms: number) => `<p:tmAbs val="${ms}"/>`
  const LETTERS = [0, 0, 0, 0, 1, 1]
  const WORDS = [0, 0, 1]

  const onsets = (it: AnimationItem, paras: number[], unit: 'letter' | 'word'): number[] => {
    const steps = buildSteps([it])
    const slots = buildSlots(paras, unit)
    const last = slots[slots.length - 1]!
    const shown = (i: number, ms: number): boolean => {
      const st = computeNodeStates(steps, 0, ms, 540, 960).get('s')!
      return !pieceAnimState(st, i, paras.length, { slot: slots[i]!, last }).hidden
    }
    return paras.map((_, i) => {
      let ms = 0
      while (!shown(i, ms + 1)) ms += 250
      expect(shown(i, ms)).toBe(false)
      return ms
    })
  }
  const built = (iterate: string, paras: number[], o: Partial<AnimationItem> = {}): AnimationItem =>
    item({
      presetXml: par('entr', iterate, SHOW + FADE),
      trigger: 'afterPrev',
      buildUnits: paras.length,
      buildBody: true,
      ...o,
    })

  it('by letter: the body alone for the effect, the delay again, then a letter per interval', () => {
    const it1 = built(iter('lt', abs(500)), LETTERS, { delayMs: 1000 })
    expect(onsets(it1, LETTERS, 'letter')).toEqual([2500, 3000, 3500, 4000, 4500, 5000])
    expect(buildSteps([it1])[0]!.totalMs).toBe(5500)
    const none = built(iter('lt', abs(500)), LETTERS)
    expect(onsets(none, LETTERS, 'letter')).toEqual([500, 1000, 1500, 2000, 2500, 3000])
    const late = built(iter('lt', abs(500)), LETTERS, { delayMs: 2000 })
    expect(onsets(late, LETTERS, 'letter')).toEqual([4500, 5000, 5500, 6000, 6500, 7000])
  })

  it('the body fades in from the start of the effect while no letter is there yet', () => {
    const it1 = built(iter('lt', abs(500)), LETTERS, { delayMs: 1000 })
    const st = computeNodeStates(buildSteps([it1]), 0, 1250, 540, 960).get('s')!
    const body = resolveAnimState(unbuiltAnimState(st), { x: 0, y: 0, w: 9, h: 9 }, 960, 540)
    expect(body.hidden).toBe(false)
    expect(body.opacity).toBeCloseTo(0.5)
    expect(pieceAnimState(st, 0, 6).hidden).toBe(true)
    const later = computeNodeStates(buildSteps([it1]), 0, 2400, 540, 960).get('s')!
    expect(unbuiltAnimState(later).fx).toEqual([])
    expect(pieceAnimState(later, 0, 6).hidden).toBe(true)
  })

  it('an interval given as a share is a share of the effect; the first letter is not moved by it', () => {
    const it1 = built(iter('lt', '<p:tmPct val="50000"/>'), LETTERS, { delayMs: 1000 })
    expect(onsets(it1, LETTERS, 'letter')).toEqual([2500, 2750, 3000, 3250, 3500, 3750])
  })

  it('by word a paragraph break takes an interval of its own', () => {
    const it1 = built(iter('wd', abs(1000)), WORDS, { delayMs: 1000, buildSteps: 3 })
    expect(onsets(it1, WORDS, 'word')).toEqual([2500, 3500, 5500])
    expect(buildSteps([it1])[0]!.totalMs).toBe(6000)
    const three = [0, 0, 1, 2, 2]
    const it2 = built(iter('wd', abs(1000)), three, { buildSteps: 6 })
    expect(onsets(it2, three, 'word')).toEqual([500, 1500, 3500, 5500, 6500])
  })

  it('a shape that draws nothing of its own starts its first letter with the effect', () => {
    const it1 = built(iter('lt', abs(500)), LETTERS, { buildBody: undefined })
    expect(onsets(it1, LETTERS, 'letter')).toEqual([0, 500, 1000, 1500, 2000, 2500])
    expect(buildSteps([it1])[0]!.totalMs).toBe(3000)
  })

  it('backwards only turns the order round', () => {
    const it1 = built(iter('lt', abs(500), ' backwards="1"'), LETTERS)
    expect(onsets(it1, LETTERS, 'letter')).toEqual([3000, 2500, 2000, 1500, 1000, 500])
    const it2 = built(iter('wd', abs(1000), ' backwards="1"'), WORDS, { buildSteps: 3 })
    expect(onsets(it2, WORDS, 'word')).toEqual([3500, 2500, 500])
  })

  it('the effect after it waits for the last piece', () => {
    const it1 = built(iter('wd', abs(1000)), WORDS, { delayMs: 1000, buildSteps: 3 })
    const next = item({ sourceId: 'b', trigger: 'afterPrev' })
    expect(buildSteps([it1, next])[0]!.items[1]!.startMs).toBe(6000)
  })

  it('a single letter in a shape that draws its body still waits for the body', () => {
    const one = built(iter('lt', abs(500)), [0], { delayMs: 250 })
    expect(onsets(one, [0], 'letter')).toEqual([1000])
    expect(buildSteps([one])[0]!.totalMs).toBe(1500)
    expect(buildSteps([{ ...one, buildBody: undefined }])[0]!.totalMs).toBe(750)
  })

  it('an effect on one paragraph has no body to wait for', () => {
    const it1 = built(iter('wd', abs(1000)), [1, 1], { paragraph: 1 })
    expect(buildSteps([it1])[0]!.totalMs).toBe(1500)
  })

  // exits measured in PowerPoint for Mac: Fade out of 500 ms on a filled "ab cd" / "ef" (/ "gh ij")
  describe('an exit is timed as an entrance is', () => {
    const out = FADE.replace('transition="in"', 'transition="out"')
    const leaving = (iterate: string, paras: number[], o: Partial<AnimationItem> = {}) =>
      built(iterate, paras, { effect: 'fadeOut', presetXml: par('exit', iterate, out), ...o })
    const fadesFrom = (it: AnimationItem, paras: number[], unit: 'letter' | 'word'): number[] => {
      const steps = buildSteps([it])
      const slots = buildSlots(paras, unit)
      const last = slots[slots.length - 1]!
      const whole = (i: number, ms: number): boolean => {
        const st = computeNodeStates(steps, 0, ms, 540, 960).get('s')!
        const piece = pieceAnimState(st, i, paras.length, { slot: slots[i]!, last })
        return !piece.hidden && !piece.fx?.length
      }
      return paras.map((_, i) => {
        let ms = 0
        while (whole(i, ms + 1)) ms += 250
        return ms
      })
    }

    it('by letter: the body goes first, the letters after its length and the delay again', () => {
      const it1 = leaving(iter('lt', abs(500)), LETTERS, { delayMs: 1000 })
      expect(fadesFrom(it1, LETTERS, 'letter')).toEqual([2500, 3000, 3500, 4000, 4500, 5000])
      expect(buildSteps([it1])[0]!.totalMs).toBe(5500)
      const st = computeNodeStates(buildSteps([it1]), 0, 1250, 540, 960).get('s')!
      const body = resolveAnimState(unbuiltAnimState(st), { x: 0, y: 0, w: 9, h: 9 }, 960, 540)
      expect(body.opacity).toBeCloseTo(0.5)
      const gone = computeNodeStates(buildSteps([it1]), 0, 1600, 540, 960).get('s')!
      expect(unbuiltAnimState(gone).hidden).toBe(true)
      expect(gone.hidden).toBe(false)
    })

    it('by word a paragraph break takes an interval of its own', () => {
      const three = [0, 0, 1, 2, 2]
      const it1 = leaving(iter('wd', abs(1000)), three, { buildSteps: 6 })
      expect(fadesFrom(it1, three, 'word')).toEqual([500, 1500, 3500, 5500, 6500])
    })

    it('a shape that draws nothing of its own loses its first letter at once', () => {
      const it1 = leaving(iter('lt', abs(500)), LETTERS, { buildBody: undefined })
      expect(fadesFrom(it1, LETTERS, 'letter')).toEqual([0, 500, 1000, 1500, 2000, 2500])
    })

    it('backwards, and an interval given as a share', () => {
      const back = leaving(iter('lt', abs(500), ' backwards="1"'), LETTERS)
      expect(fadesFrom(back, LETTERS, 'letter')).toEqual([3000, 2500, 2000, 1500, 1000, 500])
      const share = leaving(iter('lt', '<p:tmPct val="50000"/>'), LETTERS, { delayMs: 1000 })
      expect(fadesFrom(share, LETTERS, 'letter')).toEqual([2500, 2750, 3000, 3250, 3500, 3750])
    })
  })
})

const run = (text: string, x: number, widthPx: number, more: Partial<GlyphRun> = {}): GlyphRun =>
  ({ text, x, baselineY: 20, widthPx, fontSizePx: 20, bold: false, ...more }) as GlyphRun
const line = (top: number, runs: GlyphRun[], more: Partial<TextLine> = {}): TextLine =>
  ({ runs: runs.map((r) => ({ ...r, baselineY: top + 20 })), top, height: 24, ...more }) as TextLine
const layout = (lines: TextLine[], more: Partial<RenderTextLayout> = {}): RenderTextLayout =>
  ({
    lines,
    insets: { l: 10, t: 5, r: 10, b: 5 },
    anchor: 'top',
    contentHeight: 0,
    ...more,
  }) as RenderTextLayout
const shape = (text: RenderTextLayout): RenderNode =>
  ({
    type: 'text',
    sourceId: 's',
    box: { x: 100, y: 50, w: 300, h: 200, rotationDeg: 0, centerX: 250, centerY: 150 },
    text,
  }) as unknown as RenderNode

describe('the letters and words a build is played on', () => {
  const node = shape(
    layout([
      line(0, [run('•', 0, 10, { isBullet: true }), run('ab c', 20, 40)]),
      line(24, [run('de', 20, 20)], { paraStart: false }),
      line(48, [run('fg', 0, 20)]),
    ]),
  )

  it('are cut in reading order and placed on the slide; the bullet goes with the first', () => {
    const pieces = animPieces(node, 'letter')
    expect(pieces.map((p) => p.runs.map((r) => r.text).join(''))).toEqual([
      '•a',
      'b',
      'c',
      'd',
      'e',
      'f',
      'g',
    ])
    expect(pieces[1]!.box).toEqual({ x: 100 + 10 + 30, y: 50 + 5, w: 10, h: 24 })
    expect(pieces[3]!.box.y).toBe(50 + 5 + 24)
  })

  it('of one paragraph only, by word', () => {
    expect(animPieces(node, 'word', 0).map((p) => p.runs[p.runs.length - 1]!.text)).toEqual([
      'ab',
      'c',
      'de',
    ])
    expect(animPieces(node, 'word', 1).map((p) => p.runs[0]!.text)).toEqual(['fg'])
  })

  it('the main process counts the pieces the player cuts, from the text as it is laid out', () => {
    const el = { id: 's', type: 'text', text: { paragraphs: [] } } as never
    const laid = (text: RenderTextLayout, box = {}) => {
      const render = () => ({
        nodes: [{ ...node, sourceId: 's', box: { ...node.box, ...box }, text }],
      })
      return (unit: 'letter' | 'word', para?: number) =>
        animBuildOf({ elements: [] } as never, el, para, unit, render as never).units
    }
    const whole = (node as ShapeRenderNode).text!
    const count = laid(whole)
    expect(count('letter')).toBe(animPieces(node, 'letter').length)
    expect(count('word')).toBe(animPieces(node, 'word').length)
    expect(count('word', 0)).toBe(3)
    // a right-to-left run is one piece whatever its length, and so is one step of the build
    const rtl = layout([
      line(0, [run('ab', 0, 20), { ...run('\u05d0\u05d1\u05d2', 20, 30), rtl: true }]),
    ])
    expect(laid(rtl)('letter')).toBe(3)
    expect(animPieces({ ...node, text: rtl } as RenderNode, 'letter')).toHaveLength(3)
    // text the player does not cut is not timed as a build
    expect(laid(whole, { flipH: true })('letter')).toBe(0)
    expect(
      animBuildOf(
        {} as never,
        { type: 'picture' } as never,
        undefined,
        'letter',
        () => ({ nodes: [] }) as never,
      ).units,
    ).toBe(0)
  })

  it('the main process tells a shape that draws a fill or a line from one that draws nothing', () => {
    const el = { id: 's', type: 'text', text: { paragraphs: [] } } as never
    const of = (more: object, unit: 'letter' | 'word' = 'word') =>
      animBuildOf(
        { elements: [] } as never,
        el,
        undefined,
        unit,
        () => ({ nodes: [{ ...node, sourceId: 's', ...more }] }) as never,
      )
    expect(of({}).body).toBe(false)
    expect(of({ fill: { kind: 'none' } }).body).toBe(false)
    expect(of({ fill: { kind: 'solid', color: '#fff' } }).body).toBe(true)
    expect(of({ fill: { kind: 'none' }, stroke: { color: '#000', widthPx: 1 } }).body).toBe(true)
    // four words in two paragraphs: the break between them is an interval of its own
    expect(of({})).toMatchObject({ units: 4, steps: 4 })
    expect(of({}, 'letter')).toMatchObject({ units: 7, steps: 6 })
  })

  it('a paragraph built by letter plays its effect once on the band of the shape under it', () => {
    const wipe =
      '<p:animEffect transition="in" filter="wipe(left)"><p:cBhvr><p:cTn id="7" dur="500"/>' +
      TGT +
      '</p:cBhvr></p:animEffect>'
    const built = item({
      presetXml: par('entr', byLetter, SHOW + wipe),
      buildUnits: 5,
      paragraph: 0,
    })
    const steps = buildSteps([built])
    const band = { x: 100, y: 55, w: 200, h: 48 }
    const at = (ms: number) =>
      paragraphBodyState(
        computeNodeStates(steps, 0, ms, 540, 960).get(animStateKey('s', 0))!,
        band,
        960,
        540,
      )
    // half way through the first letter the band is half revealed, not all there at once
    const half = at(250)
    expect(half.hidden).toBeFalsy()
    expect(half.clip ?? half.masks?.[0]).toMatchObject({ t: 0.5 })
    expect(at(500).clip?.t ?? at(500).masks?.[0]?.t ?? 1).toBe(1)
    expect(half.text).toBeUndefined()
  })
})

describe('text set again in the font style an effect gives it', () => {
  const plain = layout([
    line(0, [run('one two', 0, 70)]),
    line(24, [run('three', 0, 50)]),
    line(48, [run('four', 0, 40)]),
  ])
  // paragraph 0 in bold no longer fits one line
  const bold0: AnimTextVariant = {
    bold: true,
    size: 1,
    lines: [
      line(0, [run('one', 0, 36, { bold: true })]),
      line(24, [run('two', 0, 38, { bold: true })], { paraStart: false }),
      line(48, [run('three', 0, 50)]),
      line(72, [run('four', 0, 40)]),
    ],
  }

  it('takes the lines the style breaks the paragraph into and moves what follows down', () => {
    const out = reflowText(plain, (p) =>
      p === 0 ? { style: { bold: true }, variants: [bold0] } : undefined,
    )!
    expect(out.lines.map((l) => [l.runs[0]!.text, l.top, l.runs[0]!.bold])).toEqual([
      ['one', 0, true],
      ['two', 24, true],
      ['three', 48, false],
      ['four', 72, false],
    ])
    expect(out.lines[3]!.runs[0]!.baselineY).toBe(92)
    expect(out.contentHeight).toBe(24)
  })

  it('keeps a middle-anchored text about its middle', () => {
    const out = reflowText({ ...plain, anchor: 'middle' }, (p) =>
      p === 0 ? { style: { bold: true }, variants: [bold0] } : undefined,
    )!
    expect(out.lines.map((l) => l.top)).toEqual([-12, 12, 36, 60])
  })

  it('a size between two layouts takes the smaller and scales the rest from the paragraph start', () => {
    const grown: AnimTextVariant = {
      size: 1.25,
      lines: [
        line(0, [run('one two', 0, 87.5, { fontSizePx: 25 })], { height: 30 }),
        line(30, [run('three', 0, 50)]),
        line(54, [run('four', 0, 40)]),
      ],
    }
    const out = reflowText(plain, (p) =>
      p === 0 ? { style: { size: 1.5 }, variants: [grown, { ...grown, size: 2 }] } : undefined,
    )!
    expect(out.lines[0]!.height).toBeCloseTo(36)
    expect(out.lines[0]!.runs[0]!.fontSizePx).toBeCloseTo(30)
    expect(out.lines[0]!.runs[0]!.widthPx).toBeCloseTo(105)
    expect(out.lines[1]!.top).toBeCloseTo(36)
  })

  it('an underline changes no layout; a style with no layout made for it gives nothing', () => {
    const under = reflowText(plain, () => ({ style: { underline: true } }))!
    expect(under.lines.map((l) => l.top)).toEqual([0, 24, 48])
    expect(under.lines[0]!.runs[0]!.underline).toBe(true)
    expect(reflowText(plain, () => ({ style: { bold: true }, variants: [] }))).toBeNull()
    expect(reflowText(plain, () => ({ style: { italic: true }, variants: [bold0] }))).toBeNull()
  })

  it('the main process lists the styles and sizes an effect passes through', () => {
    expect(animTextStyles(parProgram(par('emph', '', BOLD))!)).toEqual([{ bold: true, size: 1 }])
    const sizes = animTextStyles(parProgram(par('emph', '', GROW))!).map((s) => s.size)
    expect(sizes[0]).toBeGreaterThan(1)
    expect(sizes[sizes.length - 1]).toBeCloseTo(1.5)
    expect(sizes.length).toBe(6)
    expect(animTextStyles(parProgram(par('entr', '', SHOW + FADE))!)).toEqual([])
  })

  it('letters styled one by one push the rest of their line along', () => {
    const node = shape(layout([line(0, [run('abc', 0, 30)])]))
    const pieces = animPieces(node, 'letter')
    const out = restylePieces(node, pieces, [{ bold: true }, { size: 2 }, undefined], () => 1.2)
    expect(out.map((p) => [p.box.x, p.box.w])).toEqual([
      [110, 12],
      [122, 20],
      [142, 10],
    ])
    expect(out[0]!.runs[0]!.bold).toBe(true)
    expect(out[1]!.runs[0]!.fontSizePx).toBe(40)
    expect(out[2]!.runs[0]!.x).toBe(32)
  })
})
