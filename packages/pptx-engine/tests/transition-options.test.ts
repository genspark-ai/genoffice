import { describe, it, expect } from 'vitest'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import {
  getSlideTransition,
  getSlideTransitionOptions,
  openPptx,
  savePptx,
  setSlideAdvanceTime,
  setSlideTransition,
  setSlideTransitionOptions,
  transitionVariantsOf,
} from '../src/index'
import {
  copySlideTransitionXml,
  patchSlideAdvanceOnClickXml,
  patchSlideTransitionDurationXml,
  patchSlideTransitionVariantXml,
  patchSlideTransitionXml,
  readSlideAdvanceOnClickXml,
  readSlideAdvanceTimeXml,
  readSlideTransitionDurationXml,
  readSlideTransitionVariantXml,
  readSlideTransitionXml,
} from '../src/generate'

const here = dirname(fileURLToPath(import.meta.url))
const fx = (name: string) => readFileSync(join(here, 'fixtures', name))
const body = (transition: string) => `</p:cSld><p:clrMapOvr/>${transition}</p:sld>`

describe('transition variants', () => {
  it('lists a choice only for the kinds that have a direction', () => {
    expect(transitionVariantsOf('push')).toEqual(['fromBottom', 'fromLeft', 'fromRight', 'fromTop'])
    expect(transitionVariantsOf('wipe')[0]).toBe('fromRight')
    expect(transitionVariantsOf('split')).toHaveLength(4)
    expect(transitionVariantsOf('fade')).toEqual(['smoothly', 'throughBlack'])
    expect(transitionVariantsOf('dissolve')).toEqual([])
    expect(transitionVariantsOf('morph')).toEqual(['byObject', 'byWord', 'byChar'])
  })

  it('Morph is written with what it matches: objects, words or characters', () => {
    const plain = patchSlideTransitionXml(body(''), 'morph')
    expect(plain).toContain('<p159:morph option="byObject"/>')
    expect(readSlideTransitionVariantXml(plain)).toBe('byObject')
    for (const option of ['byWord', 'byChar'] as const) {
      const out = patchSlideTransitionXml(plain, 'morph', option)
      expect(out).toContain(`<p159:morph option="${option}"/>`)
      expect(out.match(/<p159:morph /g)).toHaveLength(1)
      expect(readSlideTransitionXml(out)).toBe('morph')
      expect(readSlideTransitionVariantXml(out)).toBe(option)
    }
    // an option this app does not know is played as Objects
    const odd = plain.replace('option="byObject"', 'option="byParagraph"')
    expect(readSlideTransitionVariantXml(odd)).toBe('byObject')
  })

  it('reads the direction a kind is written with by default', () => {
    expect(readSlideTransitionVariantXml(patchSlideTransitionXml(body(''), 'push'))).toBe(
      'fromBottom',
    )
    expect(readSlideTransitionVariantXml(patchSlideTransitionXml(body(''), 'wipe'))).toBe(
      'fromRight',
    )
    expect(readSlideTransitionVariantXml(patchSlideTransitionXml(body(''), 'split'))).toBe(
      'verticalOut',
    )
    expect(readSlideTransitionVariantXml(patchSlideTransitionXml(body(''), 'dissolve'))).toBeNull()
  })

  it('applies the schema defaults when the file leaves the attributes out', () => {
    expect(readSlideTransitionVariantXml(body('<p:transition><p:push/></p:transition>'))).toBe(
      'fromRight',
    )
    expect(readSlideTransitionVariantXml(body('<p:transition><p:split/></p:transition>'))).toBe(
      'horizontalOut',
    )
  })

  it('writes each variant so that it reads back, for every kind that has them', () => {
    for (const kind of ['push', 'wipe', 'cover', 'pull', 'split'] as const) {
      for (const variant of transitionVariantsOf(kind)) {
        const out = patchSlideTransitionXml(body(''), kind, variant)
        expect(readSlideTransitionXml(out)).toBe(kind)
        expect(readSlideTransitionVariantXml(out)).toBe(variant)
      }
    }
  })

  it('a page that comes from the left travels right', () => {
    const out = patchSlideTransitionVariantXml(
      patchSlideTransitionXml(body(''), 'push'),
      'fromLeft',
    )
    expect(out).toContain('<p:push dir="r"/>')
  })

  it('leaves a diagonal cover untouched by other edits', () => {
    const src = body('<p:transition spd="med"><p:cover dir="lu"/></p:transition>')
    expect(readSlideTransitionVariantXml(src)).toBe('fromBottomRight')
    expect(patchSlideAdvanceOnClickXml(src, false)).toContain('<p:cover dir="lu"/>')
    expect(patchSlideTransitionDurationXml(src, 1500)).toContain('<p:cover dir="lu"/>')
  })

  it('ignores a variant that does not belong to the kind', () => {
    const src = patchSlideTransitionXml(body(''), 'fade')
    expect(patchSlideTransitionVariantXml(src, 'fromLeft')).toBe(src)
    expect(patchSlideTransitionXml(body(''), 'fade', 'fromLeft')).toBe(src)
  })

  it('changes the direction in both branches of a transition that carries a duration', () => {
    const timed = patchSlideTransitionDurationXml(patchSlideTransitionXml(body(''), 'wipe'), 2000)
    const out = patchSlideTransitionVariantXml(timed, 'fromTop')
    expect(out.match(/<p:wipe dir="d"\/>/g)).toHaveLength(2)
    expect(readSlideTransitionDurationXml(out)).toBe(2000)
  })
})

describe('transition duration', () => {
  it('is what the speed stands for until written, then exact', () => {
    const push = patchSlideTransitionXml(body(''), 'push')
    expect(push).toContain('<p:transition spd="slow"><p:push dir="u"/></p:transition>')
    expect(readSlideTransitionDurationXml(push)).toBe(1000)
    const out = patchSlideTransitionDurationXml(push, 1250)
    expect(readSlideTransitionDurationXml(out)).toBe(1250)
    expect(readSlideTransitionXml(out)).toBe('push')
    expect(out).toContain('Requires="p14"')
    expect(out).toContain('<mc:Fallback><p:transition spd="slow"><p:push dir="u"/></p:transition>')
  })

  it('falls back on spd when the file has no exact time', () => {
    expect(
      readSlideTransitionDurationXml(body('<p:transition spd="med"><p:fade/></p:transition>')),
    ).toBe(750)
  })

  it('rewrites the time of a morph in place', () => {
    const out = patchSlideTransitionDurationXml(patchSlideTransitionXml(body(''), 'morph'), 3000)
    expect(readSlideTransitionXml(out)).toBe('morph')
    expect(readSlideTransitionDurationXml(out)).toBe(3000)
    expect(out.match(/p14:dur=/g)).toHaveLength(1)
    expect(out.match(/xmlns:p14=/g)).toHaveLength(1)
  })

  it('writes the time again without stacking wrappers', () => {
    const once = patchSlideTransitionDurationXml(patchSlideTransitionXml(body(''), 'fade'), 700)
    const twice = patchSlideTransitionDurationXml(once, 400)
    expect(twice.match(/<mc:AlternateContent/g)).toHaveLength(1)
    expect(readSlideTransitionDurationXml(twice)).toBe(400)
    expect(twice).toContain('<mc:Fallback><p:transition spd="fast">')
  })

  it('has nothing to time on a slide without an effect', () => {
    const src = body('<p:transition advTm="3000"/>')
    expect(patchSlideTransitionDurationXml(src, 900)).toBe(src)
    expect(patchSlideTransitionDurationXml(body(''), 900)).toBe(body(''))
  })
})

describe('advance on click', () => {
  it('is on unless the file turns it off', () => {
    expect(readSlideAdvanceOnClickXml(body(''))).toBe(true)
    expect(readSlideAdvanceOnClickXml(body('<p:transition advClick="0"/>'))).toBe(false)
  })

  it('turns off on a slide with no transition, and back on', () => {
    const off = patchSlideAdvanceOnClickXml(body(''), false)
    expect(off).toContain('<p:clrMapOvr/><p:transition advClick="0"/>')
    expect(readSlideAdvanceOnClickXml(patchSlideAdvanceOnClickXml(off, true))).toBe(true)
  })

  it('survives a change of effect together with the advance time', () => {
    let out = patchSlideAdvanceOnClickXml(patchSlideTransitionXml(body(''), 'fade'), false)
    out = patchSlideTransitionXml(
      out.replace('<p:transition', '<p:transition advTm="4000"'),
      'push',
    )
    expect(readSlideTransitionXml(out)).toBe('push')
    expect(readSlideAdvanceOnClickXml(out)).toBe(false)
    expect(readSlideAdvanceTimeXml(out)).toBe(4000)
    out = patchSlideTransitionXml(out, 'none')
    expect(readSlideAdvanceOnClickXml(out)).toBe(false)
    expect(readSlideAdvanceTimeXml(out)).toBe(4000)
  })
})

describe('copying a transition to another slide', () => {
  const diagonal =
    '<p:transition spd="med" advClick="0" advTm="2000"><p:wheel spokes="3"/></p:transition>'

  it('carries a choice the model does not list, and the settings around it, unchanged', () => {
    const out = copySlideTransitionXml(body(diagonal), patchSlideTransitionXml(body(''), 'fade'))
    expect(out).toBe(body(diagonal))
    expect(readSlideTransitionVariantXml(out)).toBeNull()
  })

  it('carries a transition with a duration as one block', () => {
    const timed = patchSlideTransitionDurationXml(patchSlideTransitionXml(body(''), 'wipe'), 1300)
    expect(copySlideTransitionXml(timed, body(diagonal))).toBe(timed)
  })

  it('clears the target when the source has no transition', () => {
    expect(copySlideTransitionXml(body(''), body(diagonal))).toBe(body(''))
  })
})

describe('transition options in a saved file', () => {
  it('round-trips direction, duration, click advance and advance time', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    const slide = opened.deck.slides[0]!
    setSlideTransition(slide, 'cover', 'fromTop')
    setSlideTransitionOptions(slide, { durationMs: 1800, advanceOnClick: false })
    setSlideAdvanceTime(slide, 2500)
    const reopened = await openPptx(await savePptx(opened))
    const again = reopened.deck.slides[0]!
    expect(getSlideTransition(again)).toBe('cover')
    expect(getSlideTransitionOptions(again)).toEqual({
      variant: 'fromTop',
      durationMs: 1800,
      advanceOnClick: false,
    })
    expect(readSlideAdvanceTimeXml(again.bodySuffix)).toBe(2500)
  })
})
