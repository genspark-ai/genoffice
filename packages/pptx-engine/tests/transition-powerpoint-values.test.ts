/**
 * A transition picked from the gallery is written as PowerPoint writes it: the element,
 * the wrapper, the speed and the duration. The expected markup is PowerPoint's own for
 * each effect applied with its default choice.
 */
import { describe, expect, it } from 'vitest'
import {
  patchSlideTransitionXml,
  readSlideTransitionDurationXml,
  readSlideTransitionVariantXml,
  readSlideTransitionXml,
} from '../src/generate'
import { TRANSITION_DEFAULT_MS } from '../src/transition-kinds'

const body = '</p:cSld><p:clrMapOvr/></p:sld>'
// PowerPoint leaves out an attribute that has the schema's default; this app writes it
const SCHEMA_DEFAULTS = /<p:(?:wipe|pull|cover) dir="l"\/>|<p:split orient="vert" dir="out"\/>/g
const written = (...args: [Parameters<typeof patchSlideTransitionXml>[1], string?]) =>
  patchSlideTransitionXml(body, args[0], args[1] as never)
    .slice('</p:cSld><p:clrMapOvr/>'.length, -'</p:sld>'.length)
    .replace(SCHEMA_DEFAULTS, (el) => el.replace(/ dir="(?:l|out)"/, ''))

const MC = 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
const P14 = 'xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"'
const P15 = 'xmlns:p15="http://schemas.microsoft.com/office/powerpoint/2012/main"'
const P159 = 'xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main"'

describe('a 2006 effect with a duration is wrapped, the same effect as its Fallback', () => {
  it('Fade is medium at 700 ms', () => {
    expect(written('fade')).toBe(
      `<mc:AlternateContent ${MC}><mc:Choice ${P14} Requires="p14">` +
        '<p:transition spd="med" p14:dur="700"><p:fade/></p:transition></mc:Choice>' +
        '<mc:Fallback><p:transition spd="med"><p:fade/></p:transition></mc:Fallback>' +
        '</mc:AlternateContent>',
    )
  })

  it('Cut carries its 100 ms and no speed', () => {
    expect(written('cut')).toBe(
      `<mc:AlternateContent ${MC}><mc:Choice ${P14} Requires="p14">` +
        '<p:transition p14:dur="100"><p:cut/></p:transition></mc:Choice>' +
        '<mc:Fallback><p:transition><p:cut/></p:transition></mc:Fallback>' +
        '</mc:AlternateContent>',
    )
  })

  it('Split and Random are slow at 1500 ms', () => {
    expect(written('split')).toBe(
      `<mc:AlternateContent ${MC}><mc:Choice ${P14} Requires="p14">` +
        '<p:transition spd="slow" p14:dur="1500"><p:split orient="vert"/></p:transition></mc:Choice>' +
        '<mc:Fallback><p:transition spd="slow"><p:split orient="vert"/></p:transition></mc:Fallback>' +
        '</mc:AlternateContent>',
    )
    expect(written('random')).toBe(
      `<mc:AlternateContent ${MC}><mc:Choice ${P14} Requires="p14">` +
        '<p:transition spd="slow" p14:dur="1500"><p:random/></p:transition></mc:Choice>' +
        '<mc:Fallback><p:transition spd="slow"><p:random/></p:transition></mc:Fallback>' +
        '</mc:AlternateContent>',
    )
  })
})

describe('Cut has two choices', () => {
  it('None is the plain cut; Through Black sets thruBlk on the Choice and the Fallback', () => {
    expect(readSlideTransitionVariantXml(`</p:cSld>${written('cut')}</p:sld>`)).toBe('plain')
    const black = written('cut', 'throughBlack')
    expect(black).toBe(
      `<mc:AlternateContent ${MC}><mc:Choice ${P14} Requires="p14">` +
        '<p:transition p14:dur="100"><p:cut thruBlk="1"/></p:transition></mc:Choice>' +
        '<mc:Fallback><p:transition><p:cut thruBlk="1"/></p:transition></mc:Fallback>' +
        '</mc:AlternateContent>',
    )
    expect(readSlideTransitionVariantXml(`</p:cSld>${black}</p:sld>`)).toBe('throughBlack')
    // a file that spells the default out is still the plain cut
    expect(
      readSlideTransitionVariantXml(
        '</p:cSld><p:transition><p:cut thruBlk="0"/></p:transition></p:sld>',
      ),
    ).toBe('plain')
  })
})

describe('the effects PowerPoint writes with a speed alone', () => {
  it.each([
    ['push', '<p:transition spd="slow"><p:push dir="u"/></p:transition>'],
    ['wipe', '<p:transition spd="slow"><p:wipe/></p:transition>'],
    ['randomBars', '<p:transition spd="slow"><p:randomBar dir="vert"/></p:transition>'],
    ['pull', '<p:transition spd="med"><p:pull/></p:transition>'],
    ['cover', '<p:transition spd="slow"><p:cover/></p:transition>'],
    ['clock', '<p:transition spd="slow"><p:wheel spokes="1"/></p:transition>'],
    ['comb', '<p:transition spd="slow"><p:comb/></p:transition>'],
  ] as const)('%s is bare', (kind, xml) => {
    expect(written(kind)).toBe(xml)
  })

  it('Flash is a 2010 effect, wrapped, still without a duration', () => {
    expect(written('flash')).toBe(
      `<mc:AlternateContent ${MC}><mc:Choice ${P14} Requires="p14">` +
        '<p:transition spd="slow"><p14:flash/></p:transition></mc:Choice>' +
        '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback>' +
        '</mc:AlternateContent>',
    )
  })
})

describe('Origami and Morph', () => {
  it('Origami goes Right as written, Left mirrored, at 3250 ms', () => {
    const right = written('origami')
    expect(right).toBe(
      `<mc:AlternateContent ${MC}><mc:Choice ${P15} Requires="p15">` +
        `<p:transition spd="slow" ${P14} p14:dur="3250"><p15:prstTrans prst="origami"/></p:transition></mc:Choice>` +
        '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback>' +
        '</mc:AlternateContent>',
    )
    expect(readSlideTransitionVariantXml(`</p:cSld>${right}</p:sld>`)).toBe('right')
    const left = written('origami', 'left')
    expect(left).toContain('<p15:prstTrans prst="origami" invX="1"/>')
    expect(readSlideTransitionVariantXml(`</p:cSld>${left}</p:sld>`)).toBe('left')
  })

  it('Morph is in the 2015/09 namespace at 2000 ms', () => {
    const morph = written('morph')
    expect(morph).toBe(
      `<mc:AlternateContent ${MC}><mc:Choice ${P159} Requires="p159">` +
        `<p:transition spd="slow" ${P14} p14:dur="2000"><p159:morph option="byObject"/></p:transition></mc:Choice>` +
        '<mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback>' +
        '</mc:AlternateContent>',
    )
    expect(readSlideTransitionXml(`</p:cSld>${morph}</p:sld>`)).toBe('morph')
  })
})

describe('default durations', () => {
  // every effect PowerPoint writes a p14:dur for, in gallery order
  const POWERPOINT_MS = {
    morph: 2000,
    fade: 700,
    split: 1500,
    reveal: 3400,
    cut: 100,
    shape: 800,
    fallOver: 2000,
    drape: 2000,
    curtains: 6000,
    wind: 2000,
    prestige: 2000,
    fracture: 2000,
    crush: 2000,
    peelOff: 1250,
    pageCurl: 1250,
    airplane: 1250,
    origami: 3250,
    dissolve: 1200,
    checkerboard: 2500,
    blinds: 1600,
    ripple: 1400,
    honeycomb: 4400,
    glitter: 3900,
    vortex: 4000,
    shred: 3000,
    switch: 1250,
    flip: 1250,
    gallery: 1600,
    cube: 1200,
    doors: 1400,
    box: 1600,
    zoom: 900,
    pan: 1300,
    ferrisWheel: 2000,
    conveyor: 1600,
    rotate: 2000,
    window: 1500,
    orbit: 1600,
    flyThrough: 800,
  } as const

  it.each(Object.entries(POWERPOINT_MS))('%s is written and read back at %i ms', (kind, ms) => {
    expect(TRANSITION_DEFAULT_MS[kind as keyof typeof POWERPOINT_MS]).toBe(ms)
    const out = patchSlideTransitionXml(body, kind as keyof typeof POWERPOINT_MS)
    expect(out).toContain(`p14:dur="${ms}"`)
    expect(readSlideTransitionDurationXml(out)).toBe(ms)
  })

  it('a transition already in a file keeps its own duration', () => {
    const file = '</p:cSld><p:transition spd="slow" p14:dur="4321"><p:fade/></p:transition></p:sld>'
    expect(readSlideTransitionDurationXml(file)).toBe(4321)
  })
})
