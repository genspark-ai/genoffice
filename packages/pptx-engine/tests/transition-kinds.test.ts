import { describe, it, expect } from 'vitest'
import {
  createBlankPptx,
  getSlideTransition,
  getSlideTransitionOptions,
  openPptx,
  savePptx,
  setSlideTransition,
  setSlideTransitionOptions,
  TRANSITION_GALLERY,
  TRANSITION_KINDS,
  transitionVariantsOf,
  type SlideTransitionKind,
  type SlideTransitionVariant,
} from '../src/index'
import {
  patchSlideAdvanceOnClickXml,
  patchSlideAdvanceTimeXml,
  patchSlideTransitionDurationXml,
  patchSlideTransitionSoundXml,
  patchSlideTransitionVariantXml,
  patchSlideTransitionXml,
  readSlideAdvanceTimeXml,
  readSlideTransitionDurationXml,
  readSlideTransitionVariantXml,
  readSlideTransitionXml,
} from '../src/generate'
import { resolveTransitionKind } from '../src/transition-kinds'
import { validatePptx, xmllintAvailable } from '../../../tools/ooxml-validate/validate-pptx.mjs'

const body = (transition: string) => `</p:cSld><p:clrMapOvr/>${transition}</p:sld>`

describe('the transition gallery', () => {
  it("has PowerPoint's 48 transitions and None, in three categories", () => {
    expect(TRANSITION_KINDS).toHaveLength(49)
    expect(new Set(TRANSITION_KINDS).size).toBe(49)
    expect(TRANSITION_GALLERY.subtle).toHaveLength(13)
    expect(TRANSITION_GALLERY.exciting).toHaveLength(29)
    expect(TRANSITION_GALLERY.dynamic).toHaveLength(7)
  })

  it('lists the Effect Options in the order PowerPoint shows them', () => {
    const sides = ['fromRight', 'fromTop', 'fromLeft', 'fromBottom']
    const corners = ['fromTopRight', 'fromBottomRight', 'fromTopLeft', 'fromBottomLeft']
    expect(transitionVariantsOf('wipe')).toEqual([...sides, ...corners])
    expect(transitionVariantsOf('cover')).toEqual([...sides, ...corners])
    expect(transitionVariantsOf('pull')).toEqual([...sides, ...corners])
    expect(transitionVariantsOf('fade')).toEqual(['smoothly', 'throughBlack'])
    expect(transitionVariantsOf('shape')).toEqual(['circle', 'diamond', 'plus', 'in', 'out'])
    expect(transitionVariantsOf('split')[0]).toBe('verticalOut')
  })
})

describe('every transition and choice', () => {
  type Case = readonly [SlideTransitionKind, SlideTransitionVariant | undefined]
  const all = TRANSITION_KINDS.filter((k) => k !== 'none').flatMap((kind): Case[] => {
    const variants = transitionVariantsOf(kind)
    return variants.length ? variants.map((v) => [kind, v]) : [[kind, undefined]]
  })

  it.each(all)('%s %s is read back as written', (kind, variant) => {
    const out = patchSlideTransitionXml(body(''), kind, variant)
    expect(readSlideTransitionXml(out)).toBe(kind)
    expect(readSlideTransitionVariantXml(out)).toBe(variant ?? null)
    expect(out).not.toContain('undefined')
    // applying it again over itself leaves one transition
    const twice = patchSlideTransitionXml(out, kind, variant)
    expect(twice).toBe(out)
  })

  it('a kind applied with no choice takes the first of its Effect Options', () => {
    for (const kind of TRANSITION_KINDS) {
      const out = patchSlideTransitionXml(body(''), kind)
      expect(readSlideTransitionVariantXml(out)).toBe(transitionVariantsOf(kind)[0] ?? null)
    }
  })
})

describe('how the newer effects are written', () => {
  it('a 2010 effect goes in an AlternateContent Choice with its duration, a fade as the Fallback', () => {
    const out = patchSlideTransitionXml(body(''), 'vortex', 'fromTop')
    expect(out).toContain(
      '<mc:Choice xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" Requires="p14">' +
        '<p:transition spd="slow" p14:dur="4000"><p14:vortex dir="d"/></p:transition></mc:Choice>' +
        '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback>',
    )
    expect(readSlideTransitionDurationXml(out)).toBe(4000)
  })

  it('a 2012 preset names its namespace on the Choice', () => {
    const out = patchSlideTransitionXml(body(''), 'peelOff', 'right')
    expect(out).toContain('Requires="p15"')
    expect(out).toContain('<p15:prstTrans prst="peelOff" invX="1"/>')
    expect(out).toContain('<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition>')
  })

  it('the corners of Wipe are strips, the In and Out of Shape a box zoom', () => {
    expect(patchSlideTransitionXml(body(''), 'wipe', 'fromTopRight')).toContain(
      '<p:transition spd="slow"><p:strips dir="ld"/></p:transition>',
    )
    expect(patchSlideTransitionXml(body(''), 'shape', 'in')).toContain('<p:zoom dir="in"/>')
    expect(patchSlideTransitionXml(body(''), 'shape', 'out')).toContain('<p:zoom/>')
    expect(patchSlideTransitionXml(body(''), 'fade', 'throughBlack')).toContain(
      '<p:fade thruBlk="1"/>',
    )
    // Zoom: In states its direction, Out is the schema default and is left out
    expect(patchSlideTransitionXml(body(''), 'zoom')).toContain('<p14:warp dir="in"/>')
    expect(patchSlideTransitionXml(body(''), 'zoom', 'out')).toContain(
      '<p:transition spd="slow" p14:dur="900"><p14:warp/></p:transition>',
    )
  })

  it('the four prism transitions differ by their flags', () => {
    expect(patchSlideTransitionXml(body(''), 'cube')).toContain('<p14:prism/>')
    expect(patchSlideTransitionXml(body(''), 'box', 'fromTop')).toContain(
      '<p14:prism isInverted="1" dir="d"/>',
    )
    expect(
      readSlideTransitionXml(body('<p:transition><p14:prism isContent="1"/></p:transition>')),
    ).toBe('rotate')
    expect(
      readSlideTransitionXml(
        body(
          '<p:transition><p14:prism isContent="true" isInverted="true" dir="u"/></p:transition>',
        ),
      ),
    ).toBe('orbit')
  })
})

describe('reading what the gallery does not offer', () => {
  it('keeps the kind and reports no choice', () => {
    const wheel = body('<p:transition><p:wheel spokes="3"/></p:transition>')
    expect(readSlideTransitionXml(wheel)).toBe('clock')
    expect(readSlideTransitionVariantXml(wheel)).toBeNull()
    const cut = body('<p:transition><p:cut thruBlk="1"/></p:transition>')
    expect(readSlideTransitionXml(cut)).toBe('cut')
    const flipped = body('<p:transition><p15:prstTrans prst="wind" invY="1"/></p:transition>')
    expect(readSlideTransitionXml(flipped)).toBe('wind')
    expect(readSlideTransitionVariantXml(flipped)).toBeNull()
  })

  it('an effect the app does not know reads as none and is not the sound', () => {
    expect(readSlideTransitionXml(body('<p:transition><p:newsflash/></p:transition>'))).toBe('none')
    expect(
      readSlideTransitionXml(body('<p:transition><p15:prstTrans prst="someday"/></p:transition>')),
    ).toBe('none')
    expect(
      readSlideTransitionXml(body('<p:transition><p:sndAc><p:endSnd/></p:sndAc></p:transition>')),
    ).toBe('none')
  })

  it('reads the Choice of a wrapped transition, not its Fallback', () => {
    const out = patchSlideTransitionXml(body(''), 'honeycomb')
    expect(readSlideTransitionXml(out)).toBe('honeycomb')
  })
})

describe('changing the choice of a transition', () => {
  it('keeps the duration, the advance time and the wrapper of a 2010 effect', () => {
    let out = patchSlideTransitionXml(body(''), 'gallery')
    out = patchSlideTransitionDurationXml(out, 2300)
    out = patchSlideAdvanceTimeXml(out, 5000)
    out = patchSlideTransitionVariantXml(out, 'fromLeft')
    expect(out).toContain('<p14:gallery dir="r"/>')
    expect(readSlideTransitionDurationXml(out)).toBe(2300)
    expect(readSlideAdvanceTimeXml(out)).toBe(5000)
    expect(out.match(/<mc:AlternateContent/g)).toHaveLength(1)
  })

  it('moves between elements of one kind', () => {
    let out = patchSlideTransitionXml(body(''), 'clock')
    expect(out).toContain('<p:wheel spokes="1"/>')
    out = patchSlideTransitionVariantXml(out, 'counterclockwise')
    expect(out).toContain('<p14:wheelReverse spokes="1"/>')
    expect(out).not.toContain('<p:wheel')
    out = patchSlideTransitionVariantXml(out, 'wedge')
    expect(out).toContain('<p:wedge/>')
    expect(out).not.toContain('wheelReverse')
  })
})

describe('older kind names', () => {
  it('circle is the Circle choice of Shape', () => {
    expect(resolveTransitionKind('circle')).toEqual({ kind: 'shape', variant: 'circle' })
    expect(resolveTransitionKind('swirl')).toBeNull()
    expect(resolveTransitionKind('wipe', 'fromTopLeft')).toEqual({
      kind: 'wipe',
      variant: 'fromTopLeft',
    })
    expect(resolveTransitionKind('wipe', 'circle')).toEqual({ kind: 'wipe' })
  })
})

describe('a saved deck', () => {
  it('keeps each kind of transition through save and reopen', async () => {
    const opened = await openPptx(await createBlankPptx())
    const slide = opened.deck.slides[0]!
    for (const [kind, variant] of [
      ['wipe', 'fromBottomLeft'],
      ['ripple', 'fromTopRight'],
      ['pageCurl', 'singleRight'],
      ['shape', 'plus'],
    ] as const) {
      setSlideTransition(slide, kind, variant)
      setSlideTransitionOptions(slide, { durationMs: 1750 })
      const again = (await openPptx(await savePptx(opened))).deck.slides[0]!
      expect(getSlideTransition(again)).toBe(kind)
      expect(getSlideTransitionOptions(again).variant).toBe(variant)
      expect(getSlideTransitionOptions(again).durationMs).toBe(1750)
    }
  })

  it.skipIf(!xmllintAvailable() && !process.env.CI)('validates with each namespace', async () => {
    for (const kind of ['randomBars', 'clock', 'flash', 'origami'] as const) {
      const opened = await openPptx(await createBlankPptx())
      setSlideTransition(opened.deck.slides[0]!, kind)
      expect(await validatePptx(await savePptx(opened))).toEqual([])
    }
  })
})

describe('what PowerPoint writes that the gallery does not offer', () => {
  const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
  const zoomOut =
    `<mc:AlternateContent ${MC}><mc:Choice Requires="p14"><p:transition spd="slow" p14:dur="900"><p14:warp/></p:transition></mc:Choice>` +
    '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>'

  it('a warp with no direction is Zoom > Out', () => {
    expect(readSlideTransitionXml(body(zoomOut))).toBe('zoom')
    expect(readSlideTransitionVariantXml(body(zoomOut))).toBe('out')
    expect(
      readSlideTransitionVariantXml(body(zoomOut.replace('<p14:warp/>', '<p14:warp dir="in"/>'))),
    ).toBe('in')
  })

  it.each(['byWord', 'byChar'])(
    'a Morph by %s keeps its option through a new duration, timing and sound',
    (option) => {
      const morph =
        `<mc:AlternateContent ${MC}><mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159">` +
        `<p:transition spd="slow" p14:dur="2000"><p159:morph option="${option}"/></p:transition></mc:Choice>` +
        '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>'
      expect(readSlideTransitionXml(body(morph))).toBe('morph')
      let out = patchSlideTransitionDurationXml(body(morph), 3000)
      out = patchSlideAdvanceTimeXml(out, 5000)
      out = patchSlideAdvanceOnClickXml(out, false)
      out = patchSlideTransitionSoundXml(out, '<p:sndAc><p:endSnd/></p:sndAc>')
      expect(out).toContain(`<p159:morph option="${option}"/>`)
      expect(out).toContain('p14:dur="3000"')
      expect(readSlideTransitionXml(out)).toBe('morph')
    },
  )
})
