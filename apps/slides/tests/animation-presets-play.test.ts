import { Transform } from 'konva/lib/Util'
import { describe, expect, it } from 'vitest'
import { parProgram } from '@genoffice/pptx-engine/anim-behaviors'
import { ANIM_PRESET_KINDS } from '@genoffice/pptx-engine/anim-presets'
import {
  drawAnimMask,
  lettersOnly,
  restyleText,
  tintColor,
  tintNode,
  withoutText,
  type PathSink,
} from '../src/renderer/anim-draw'
import {
  ANIM_STRIP,
  animGalleryEntries,
  animGalleryFor,
  animGalleryLabel,
  animGalleryStrip,
  type AnimSelectionText,
} from '../src/renderer/anim-gallery'
import {
  animDefaultDur,
  animSelectionText,
  paintAnimations,
  sequenceItems,
} from '../src/renderer/animation-actions'
import {
  animClassOf,
  buildSteps,
  computeNodeStates,
  animGroupProps,
  resolveAnimState,
  type NodeAnimState,
} from '../src/renderer/animation-play'
import { en } from '../src/renderer/i18n/ribbon/en'
import type { AnimationItem } from '../src/shared/ipc'

const item = (
  o: Partial<AnimationItem> & Pick<AnimationItem, 'sourceId' | 'effect'>,
): AnimationItem => ({
  targetName: 'Shape',
  trigger: 'onClick',
  durationMs: animDefaultDur(o.effect),
  delayMs: 0,
  ...o,
})

type Listed = Array<[string, string[]]>
const names = (cls: 'entr' | 'emph' | 'exit', text: AnimSelectionText): Listed =>
  animGalleryFor(cls, text).map((s) => [
    en[s.title as keyof typeof en],
    s.entries.map((a) => en[a.label as keyof typeof en]),
  ])

// PowerPoint for Mac's expanded galleries with a plain shape selected, heading by heading
const BASIC_IN =
  'Appear|Blinds|Checkerboard|Dissolve In|Fly In|Peek In|Random Bars|Shape|Split|Strips|Wedge|Wheel|Wipe'
const BASIC_OUT =
  'Blinds|Checkerboard|Disappear|Dissolve Out|Fly Out|Peek Out|Random Bars|Shape|Split|Strips|Wedge|Wheel|Wipe'
const PLAIN: Record<'entr' | 'emph' | 'exit', Listed> = {
  entr: [
    ['Basic', BASIC_IN.split('|')],
    ['Subtle', ['Expand', 'Fade', 'Swivel', 'Zoom']],
    [
      'Moderate',
      ['Center Revolve', 'Float In', 'Grow & Turn', 'Rise Up', 'Spinner', 'Basic Zoom', 'Stretch'],
    ],
    [
      'Exciting',
      'Boomerang|Bounce|Credits|Curve Up|Float|Pinwheel|Spiral In|Basic Swivel'.split('|'),
    ],
  ],
  emph: [
    ['Basic', ['Fill Color', 'Grow/Shrink', 'Line Color', 'Spin', 'Transparency']],
    [
      'Subtle',
      'Complementary Color|Complementary Color 2|Contrasting Color|Darken|Desaturate|Lighten|Object Color|Pulse'.split(
        '|',
      ),
    ],
    ['Moderate', ['Color Pulse', 'Teeter']],
    ['Exciting', ['Blink']],
  ],
  exit: [
    ['Basic', BASIC_OUT.split('|')],
    ['Subtle', ['Contract', 'Fade', 'Swivel', 'Zoom']],
    [
      'Moderate',
      'Center Revolve|Collapse|Float Out|Shrink & Turn|Sink Down|Spinner|Basic Zoom|Stretchy'.split(
        '|',
      ),
    ],
    [
      'Exciting',
      'Boomerang|Bounce|Credits|Curve Down|Float|Pinwheel|Spiral Out|Basic Swivel'.split('|'),
    ],
  ],
}
const withExciting = (listed: Listed, exciting: string): Listed => [
  ...listed.slice(0, 3),
  ['Exciting', exciting.split('|')],
]
// the same with a shape that holds text selected: Entrance and Exit gain three, Emphasis none
const WITH_TEXT: typeof PLAIN = {
  entr: withExciting(
    PLAIN.entr,
    'Boomerang|Bounce|Credits|Curve Up|Drop|Flip|Float|Pinwheel|Spiral In|Basic Swivel|Whip',
  ),
  emph: PLAIN.emph,
  exit: withExciting(
    PLAIN.exit,
    'Boomerang|Bounce|Credits|Curve Down|Drop|Flip|Float|Pinwheel|Spiral Out|Basic Swivel|Whip',
  ),
}
// and the Emphasis gallery with a text box selected
const TEXT_BOX_EMPH: Listed = [
  ['Basic', ['Fill Color', 'Font Color', 'Grow/Shrink', 'Line Color', 'Spin', 'Transparency']],
  [
    'Subtle',
    'Bold Flash|Brush Color|Complementary Color|Complementary Color 2|Contrasting Color|Darken|Desaturate|Lighten|Object Color|Pulse|Underline'.split(
      '|',
    ),
  ],
  ['Moderate', ['Color Pulse', 'Grow With Color', 'Shimmer', 'Teeter']],
  ['Exciting', ['Blink', 'Bold Reveal', 'Wave']],
]

describe("the galleries list PowerPoint's effects under its headings and names, in its order", () => {
  it('with a shape that has no text selected', () => {
    for (const cls of ['entr', 'emph', 'exit'] as const) {
      expect(names(cls, 'none'), cls).toEqual(PLAIN[cls])
    }
  })

  it('with a shape that holds text: Drop, Flip and Whip join Entrance and Exit', () => {
    for (const cls of ['entr', 'emph', 'exit'] as const) {
      expect(names(cls, 'text'), cls).toEqual(WITH_TEXT[cls])
    }
  })

  it('with a text box: the eight text effects join Emphasis', () => {
    expect(names('emph', 'textBox')).toEqual(TEXT_BOX_EMPH)
    expect(names('entr', 'textBox')).toEqual(WITH_TEXT.entr)
    expect(names('exit', 'textBox')).toEqual(WITH_TEXT.exit)
  })

  it('the selection is a text box, a shape with text, or neither: every selected object counts', () => {
    const line = (text: string) => ({ runs: [{ text }] })
    const nodes = [
      { sourceId: 'box', type: 'text', text: { lines: [line('Title')] } },
      { sourceId: 'shape', type: 'shape', text: { lines: [line('Label')] } },
      { sourceId: 'bare', type: 'shape' },
      { sourceId: 'blank', type: 'text', text: { lines: [line(' ')] } },
      { sourceId: 'pic', type: 'picture' },
      { sourceId: 'grp', type: 'group', children: [{ sourceId: 'in', type: 'text' }] },
    ]
    const of = (...selectedIds: string[]) =>
      animSelectionText({ slides: [{ nodes }], current: 0, selectedIds } as never)
    expect(of('box')).toBe('textBox')
    expect(of('shape')).toBe('text')
    expect(['bare', 'blank', 'pic', 'grp', 'in'].map((id) => of(id))).toEqual(Array(5).fill('none'))
    expect(of('box', 'shape')).toBe('text')
    expect(of('box', 'pic')).toBe('none')
    expect(of()).toBe('none')
  })

  it('every entry is an effect of its gallery, listed once; every preset has a name', () => {
    for (const cls of ['entr', 'emph', 'exit'] as const) {
      const kinds = animGalleryEntries(cls).map((a) => a.kind)
      expect(new Set(kinds).size).toBe(kinds.length)
      const want = { entr: 'entrance', emph: 'emphasis', exit: 'exit' }[cls]
      expect(kinds.filter((k) => animClassOf(k) !== want)).toEqual([])
    }
    expect(ANIM_PRESET_KINDS.filter((k) => !animGalleryLabel(k))).toEqual([])
  })

  it('the strip is the first few, the effect in use taking the last place', () => {
    expect(animGalleryStrip('entr', null).map((a) => a.kind)).toEqual(
      animGalleryEntries('entr')
        .slice(0, ANIM_STRIP)
        .map((a) => a.kind),
    )
    const strip = animGalleryStrip('entr', 'pinwheel').map((a) => a.kind)
    expect(strip).toHaveLength(ANIM_STRIP)
    expect(strip.at(-1)).toBe('pinwheel')
    expect(animGalleryStrip('exit', 'pinwheel').map((a) => a.kind)).not.toContain('pinwheel')
    // a text effect on the strip only where the selection takes it, or when it is the one in use
    expect(animGalleryStrip('emph', null, 'textBox')[1]!.kind).toBe('fontColor')
    expect(animGalleryStrip('emph', null, 'text').map((a) => a.kind)).not.toContain('fontColor')
    expect(animGalleryStrip('emph', 'wave', 'none').at(-1)!.kind).toBe('wave')
  })
})

describe('playing an effect from its behaviours', () => {
  const box = { x: 100, y: 200, w: 300, h: 100 }
  const at = (items: AnimationItem[], played: number, ms: number | null) =>
    computeNodeStates(buildSteps(items), played, ms, 540, 960)

  it('an entrance is hidden until it starts, runs from its behaviours, then is simply there', () => {
    const items = [item({ sourceId: 'a', effect: 'growTurn' })]
    expect(at(items, 0, null).get('a')!.hidden).toBe(true)
    const mid = at(items, 0, 500).get('a')!
    expect(mid.hidden).toBe(false)
    const drawn = resolveAnimState(mid, box, 960, 540)
    expect(drawn.scaleX).toBeCloseTo(0.5)
    expect(drawn.scaleY).toBeCloseTo(0.5)
    expect(drawn.rotationDeg).toBeCloseTo(45)
    expect(drawn.opacity).toBeCloseTo(0.5)
    const done = at(items, 1, null).get('a')!
    expect(done.fx).toBeUndefined()
    expect(resolveAnimState(done, box, 960, 540)).toMatchObject({ hidden: false, opacity: 1 })
  })

  it('a longer duration stretches the behaviours', () => {
    const items = [item({ sourceId: 'a', effect: 'growTurn', durationMs: 4000 })]
    const drawn = resolveAnimState(at(items, 0, 1000).get('a')!, box, 960, 540)
    expect(drawn.scaleX).toBeCloseTo(0.25)
  })

  it('an exit is gone at its end', () => {
    const items = [item({ sourceId: 'a', effect: 'collapse' })]
    const mid = resolveAnimState(at(items, 0, 250).get('a')!, box, 960, 540)
    expect(mid.hidden).toBe(false)
    expect(mid.scaleX).toBeCloseTo(0.5)
    expect(mid.scaleY).toBeCloseTo(1)
    expect(at(items, 1, null).get('a')!.hidden).toBe(true)
  })

  it('an emphasis holds its last frame, under the effects that follow', () => {
    const items = [
      item({ sourceId: 'a', effect: 'darken' }),
      item({ sourceId: 'a', effect: 'transparency' }),
    ]
    const held = resolveAnimState(at(items, 2, null).get('a')!, box, 960, 540)
    expect(held.colors!.fill![0]!.hsl![2]).toBeCloseTo(-0.25098)
    expect(held.opacity).toBe(0.5)
  })

  it('two colour effects on one shape both show: the second works on what the first left', () => {
    const items = [
      item({ sourceId: 'a', effect: 'complementaryColor' }),
      item({ sourceId: 'a', effect: 'darken' }),
    ]
    const held = resolveAnimState(at(items, 2, null).get('a')!, box, 960, 540)
    expect(held.colors!.fill!.map((t) => t.hsl!.map((v) => Math.round(v * 100) / 100))).toEqual([
      [120, 0, 0],
      [0, -0.13, -0.25],
    ])
    const shape = {
      type: 'shape',
      fill: { kind: 'solid', color: '#ff0000' },
    } as unknown as Parameters<typeof tintNode>[0]
    const drawn = tintNode(shape, held.colors!) as unknown as { fill: { color: string } }
    // red turned to green, then darkened
    expect(drawn.fill.color).not.toBe('#00ff00')
    expect(drawn.fill.color).toBe(tintColor('#00ff00', { hsl: [0, -0.12549, -0.25098] }))
  })

  it('a colour named by the theme is played with the colours the item carries', () => {
    const items = [
      item({ sourceId: 'a', effect: 'fillColor', schemeColors: { accent2: 'ED7D31' } }),
      item({ sourceId: 'b', effect: 'fillColor' }),
    ]
    const states = at(items, 2, null)
    expect(resolveAnimState(states.get('a')!, box, 960, 540).colors!.fill).toEqual([
      { to: { rgb: 'ED7D31', t: 1 } },
    ])
    expect(resolveAnimState(states.get('b')!, box, 960, 540).colors!.fill).toEqual([{}])
  })

  it('an effect kept from the file plays from its own XML', () => {
    const presetXml =
      '<p:par><p:cTn id="5" presetID="4" presetClass="entr" presetSubtype="16" fill="hold" grpId="0" nodeType="clickEffect">' +
      '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>' +
      '<p:animEffect transition="in" filter="box(in)"><p:cBhvr><p:cTn id="6" dur="2000"/><p:tgtEl><p:spTgt spid="2"/></p:tgtEl></p:cBhvr></p:animEffect>' +
      '</p:childTnLst></p:cTn></p:par>'
    const items = [item({ sourceId: 'a', effect: 'fade', durationMs: 2000, presetXml })]
    const drawn = resolveAnimState(at(items, 0, 1000).get('a')!, box, 960, 540)
    expect(drawn.masks).toEqual([{ filter: 'box(in)', t: 0.5, out: false }])
    expect(drawn.opacity).toBe(1)
  })

  it('changing what an effect is drops the XML kept for it', () => {
    const kept = item({ sourceId: 'a', effect: 'blinds', presetXml: '<p:par/>' })
    expect(sequenceItems(kept, 'byParagraph', 2).map((a) => a.presetXml)).toEqual([
      undefined,
      undefined,
    ])
    expect(paintAnimations([], [kept], 'b', 0)[0]).not.toHaveProperty('presetXml')
  })
})

describe('reveal filters and colour changes as drawn', () => {
  const sink = () => {
    const calls: string[] = []
    const ctx: PathSink = {
      rect: (x, y, w, h) => calls.push(`rect ${[x, y, w, h].map((v) => Math.round(v)).join(' ')}`),
      moveTo: () => calls.push('move'),
      lineTo: () => calls.push('line'),
      arc: (_x, _y, r) => calls.push(`arc ${Math.round(r)}`),
      closePath: () => calls.push('close'),
    }
    return { ctx, calls }
  }
  const box = { x: 0, y: 0, w: 120, h: 60 }

  it('a wipe coming in shows the band it has reached; going out, everything but it', () => {
    const a = sink()
    expect(drawAnimMask(a.ctx, [{ filter: 'wipe(up)', t: 0.25, out: false }], box)).toBe('nonzero')
    expect(a.calls).toEqual(['rect 0 45 120 15'])
    const b = sink()
    expect(drawAnimMask(b.ctx, [{ filter: 'wipe(down)', t: 0.25, out: true }], box)).toBe('evenodd')
    expect(b.calls).toEqual(['rect 0 0 120 15', 'rect -180 -180 480 420'])
  })

  it('shapes that close in from the edge leave the middle for last', () => {
    const a = sink()
    expect(drawAnimMask(a.ctx, [{ filter: 'circle(in)', t: 0.5, out: false }], box)).toBe('evenodd')
    expect(a.calls[1]).toBe(`arc ${Math.round(Math.hypot(120, 60) / 4)}`)
    const b = sink()
    expect(drawAnimMask(b.ctx, [{ filter: 'circle(in)', t: 0.5, out: true }], box)).toBe('nonzero')
    const blinds = sink()
    drawAnimMask(blinds.ctx, [{ filter: 'blinds(horizontal)', t: 0.5, out: false }], box)
    expect(blinds.calls).toHaveLength(6)
    expect(blinds.calls[1]).toBe('rect 0 10 120 5')
  })

  it('tints a colour in HSL, then toward a fixed colour, keeping its alpha', () => {
    expect(tintColor('#ff0000', { hsl: [120, 0, 0] })).toBe('#00ff00')
    expect(tintColor('#808080', { hsl: [0, 0, -0.25] }).toLowerCase()).toBe('#404040')
    expect(tintColor('#000000', { to: { rgb: 'FFFFFF', t: 0.5 } })).toBe('#808080')
    expect(tintColor('rgba(255, 0, 0, 0.5)', { hsl: [120, 0, 0] })).toBe('rgba(0, 255, 0, 0.5)')
    expect(tintColor('not-a-colour', { hsl: [120, 0, 0] })).toBe('not-a-colour')
  })

  it('recolours the fill, line and text of a shape, and leaves a picture alone', () => {
    const shape = {
      type: 'shape',
      fill: { kind: 'solid', color: '#ff0000' },
      stroke: { color: '#0000ff', widthPx: 1, widthPt: 1 },
      text: { lines: [{ runs: [{ color: '#ff0000' }] }] },
    } as unknown as Parameters<typeof tintNode>[0]
    const out = tintNode(shape, {
      fill: [{ hsl: [120, 0, 0] }],
      text: [{ hsl: [240, 0, 0] }],
    }) as unknown as {
      fill: { color: string }
      stroke: { color: string }
      text: { lines: Array<{ runs: Array<{ color: string }> }> }
    }
    expect(out.fill.color).toBe('#00ff00')
    expect(out.stroke.color).toBe('#0000ff')
    expect(out.text.lines[0]!.runs[0]!.color).toBe('#0000ff')
    const picture = { type: 'picture' } as unknown as Parameters<typeof tintNode>[0]
    expect(tintNode(picture, { fill: [{ hsl: [120, 0, 0] }] })).toBe(picture)
  })
})

describe('an effect that colours text and fill at once', () => {
  const to = [{ to: { rgb: 'C0504D', t: 1 } }]
  const box = (fill: object, text: boolean) =>
    ({ type: 'shape', fill, ...(text ? { text: { lines: [] } } : {}) }) as never

  it('leaves a text box without a fill unfilled, and still fills one that has no text', () => {
    const none = { kind: 'none' }
    expect((tintNode(box(none, true), { fill: to, text: to }) as { fill: object }).fill).toEqual(
      none,
    )
    // Fill Color alone, or a shape with no text: the fill is the target
    expect((tintNode(box(none, true), { fill: to }) as { fill: { kind: string } }).fill.kind).toBe(
      'solid',
    )
    expect(
      (tintNode(box(none, false), { fill: to, text: to }) as { fill: { kind: string } }).fill.kind,
    ).toBe('solid')
    expect(
      (
        tintNode(box({ kind: 'solid', color: '#4472C4' }, true), { fill: to, text: to }) as {
          fill: { color: string }
        }
      ).fill.color.toLowerCase(),
    ).toBe('#c0504d')
  })
})

describe('the font style an effect gives a text', () => {
  const run = (x: number, baselineY: number, text: string) => ({
    text,
    x,
    baselineY,
    widthPx: 40,
    fontSizePx: 20,
    fontFamily: 'Calibri',
    bold: false,
    italic: false,
    underline: false,
  })
  const shape = {
    type: 'shape',
    text: {
      lines: [
        { top: 0, height: 24, runs: [run(10, 20, 'One')] },
        { top: 24, height: 24, runs: [run(30, 44, 'Two')] },
      ],
    },
  } as never

  it('takes weight, slant, underline and family as they are and leaves the layout alone', () => {
    const out = restyleText(shape, {
      bold: true,
      underline: true,
      font: 'Times New Roman',
    }) as unknown as {
      text: { lines: Array<{ top: number; runs: Array<Record<string, unknown>> }> }
    }
    expect(out.text.lines[0]!.runs[0]).toMatchObject({
      bold: true,
      italic: false,
      underline: true,
      fontFamily: 'Times New Roman',
      x: 10,
      baselineY: 20,
      fontSizePx: 20,
    })
  })

  it('grows the block from the side it is set against, about its middle line', () => {
    const out = restyleText(shape, { size: 1.5 }) as unknown as {
      text: { lines: Array<{ top: number; height: number; runs: Array<Record<string, number>> }> }
    }
    // the block spans x 10..70 and y 0..48: left-aligned, it grows from 10, about the line at 24
    expect(out.text.lines.map((l) => [l.top, l.height])).toEqual([
      [-12, 36],
      [24, 36],
    ])
    expect(out.text.lines[0]!.runs[0]).toMatchObject({ x: 10, baselineY: 18, fontSizePx: 30 })
    expect(out.text.lines[1]!.runs[0]).toMatchObject({ x: 40, baselineY: 54, widthPx: 60 })
  })

  it('grows one paragraph about its own middle and leaves the others where they are', () => {
    const out = restyleText(shape, { size: 1.5, bold: true }, 1) as unknown as {
      text: { lines: Array<{ top: number; height: number; runs: Array<Record<string, unknown>> }> }
    }
    // the other paragraph keeps its place but is not drawn: the grown one's band would show it twice
    expect(out.text.lines[0]).toMatchObject({ top: 0, height: 24, runs: [] })
    const styled = restyleText(shape, { bold: true }, 1) as unknown as typeof out
    expect(styled.text.lines[0]!.runs[0]).toMatchObject({ x: 10, fontSizePx: 20, bold: false })
    // the second paragraph spans x 30..70 and y 24..48: it grows from 30, about the line at 36
    expect(out.text.lines[1]).toMatchObject({ top: 18, height: 36 })
    expect(out.text.lines[1]!.runs[0]).toMatchObject({ x: 30, fontSizePx: 30, bold: true })
    // a paragraph the text does not have: nothing changes
    expect(restyleText(shape, { size: 2 }, 5)).toBe(shape)
  })

  it('two size effects whose factors cancel leave the text at its own size', () => {
    const grow = (to: number) =>
      parProgram(
        `<p:par><p:cTn presetID="4" presetClass="emph" fill="hold"><p:childTnLst><p:anim to="${to}" calcmode="lin" valueType="num"><p:cBhvr><p:cTn dur="500" fill="hold"/><p:attrNameLst><p:attrName>style.fontSize</p:attrName></p:attrNameLst></p:cBhvr></p:anim></p:childTnLst></p:cTn></p:par>`,
      )!
    const base = { hidden: false, opacity: 1, dx: 0, dy: 0, scale: 1, scaleX: 1, rotationDeg: 0 }
    const at = (...tos: number[]) =>
      resolveAnimState(
        { ...base, fx: tos.map((to) => ({ program: grow(to), ms: 500 })) } as never,
        { x: 0, y: 0, w: 100, h: 50 },
        960,
        540,
      ).text
    expect(at(2)).toEqual({ size: 2 })
    expect(at(2, 1.5)).toEqual({ size: 3 })
    expect(at(2, 0.5)).toEqual({})
  })

  it('splits a shape into what is under the text and the letters alone', () => {
    const filled = {
      type: 'shape',
      fill: { kind: 'solid', color: '#4472C4' },
      stroke: { color: '#000000', widthPx: 1 },
      fillOverlay: { kind: 'solid', color: '#00000040' },
      shadePathData: 'M0 0L10 0',
      extrusion: { faces: [] },
      shadow: { color: '#000000' },
      glow: { color: '#FFC000' },
      text: { lines: [{ top: 0, height: 24, runs: [run(10, 20, 'One')] }] },
    } as never
    const under = withoutText(filled) as unknown as {
      fill: object
      text: { lines: Array<{ runs: unknown[] }> }
    }
    expect(under.fill).toEqual({ kind: 'solid', color: '#4472C4' })
    expect(under.text.lines[0]!.runs).toEqual([])
    const letters = lettersOnly(filled) as unknown as {
      fill: object
      stroke?: object
      text: { lines: Array<{ runs: unknown[] }> }
    }
    expect(letters.fill).toEqual({ kind: 'none' })
    expect(letters.stroke).toBeUndefined()
    // what the shape is shaded, deepened and shadowed with is drawn once, under the letters
    for (const part of ['fillOverlay', 'shadePathData', 'extrusion', 'shadow', 'glow'])
      expect(letters).toMatchObject({ [part]: undefined })
    expect(letters.text.lines[0]!.runs).toHaveLength(1)
  })

  it('reaches the texts inside a group and leaves a picture as it is', () => {
    const pic = { type: 'picture' } as never
    const group = { type: 'group', children: [shape, pic] } as never
    const out = restyleText(group, { italic: true }) as unknown as { children: unknown[] }
    expect(out.children[1]).toBe(pic)
    expect(
      (out.children[0] as { text: { lines: Array<{ runs: Array<{ italic: boolean }> }> } }).text
        .lines[1]!.runs[0]!.italic,
    ).toBe(true)
  })
})

describe('a slant an effect gives its target', () => {
  const still: NodeAnimState = {
    hidden: false,
    opacity: 1,
    scale: 1,
    scaleX: 1,
    rotationDeg: 0,
    dx: 0,
    dy: 0,
    clip: null,
  }
  // a group's own transform, composed the way Konva composes it
  const placed = (st: NodeAnimState, cx: number, cy: number) => {
    const p = animGroupProps(st, cx, cy)
    const m = new Transform()
    m.translate(p.x, p.y)
    m.rotate((p.rotation * Math.PI) / 180)
    m.skew(p.skewX, 0)
    m.scale(p.scaleX, p.scaleY)
    m.translate(-p.offsetX, -p.offsetY)
    return (x: number, y: number) => m.point({ x, y })
  }

  it('at -1 puts the top edge a whole height to the right of the bottom one', () => {
    // a 200 x 80 box at 100,100
    const at = placed({ ...still, shearX: -1 }, 200, 140)
    const top = at(100, 100)
    const bottom = at(100, 180)
    expect(top.x - bottom.x).toBeCloseTo(80)
    expect([top.y, bottom.y]).toEqual([100, 180])
    // about the middle: each edge moves half the height, the centre stays
    expect(bottom.x).toBeCloseTo(60)
    expect(at(200, 140)).toEqual({ x: 200, y: 140 })
  })

  it('leaves a target with no slant as it was', () => {
    expect(placed(still, 200, 140)(100, 100)).toEqual({ x: 100, y: 100 })
  })

  it('Light Speed as a file holds it leans at the end of its run and stands up again', () => {
    const b = (inner: string, tag = 'anim', attrs = '') =>
      `<p:${tag}${attrs}><p:cBhvr>${inner}</p:cBhvr></p:${tag}>`
    const ctn = (dur: number, more: string, delay: number) =>
      `<p:cTn dur="${dur}"${more} fill="hold"><p:stCondLst><p:cond delay="${delay}"/></p:stCondLst></p:cTn>`
    const name = (n: string) => `<p:attrNameLst><p:attrName>${n}</p:attrName></p:attrNameLst>`
    const lin = ' calcmode="lin" valueType="num"'
    const par =
      '<p:par><p:cTn presetID="34" presetClass="entr" presetSubtype="0" fill="hold"><p:childTnLst>' +
      b(ctn(600, '', 0) + name('ppt_x'), 'anim', ` from="(-#ppt_w/2)" to="(#ppt_x)"${lin}`) +
      b(
        ctn(200, ' decel="50000" autoRev="1"', 600) + name('xshear'),
        'anim',
        ` from="0" to="-1.0"${lin}`,
      ) +
      '</p:childTnLst></p:cTn></p:par>'
    const program = parProgram(par)!
    const drawn = (ms: number) =>
      resolveAnimState(
        { ...still, fx: [{ program, ms }] },
        { x: 100, y: 100, w: 200, h: 80 },
        960,
        540,
      )
    expect(drawn(300).shearX ?? 0).toBe(0)
    expect(drawn(800).shearX).toBeCloseTo(-1)
    expect(drawn(1000).shearX ?? 0).toBeCloseTo(0)
    const at = placed(drawn(800), 200, 140)
    expect(at(100, 100).x - at(100, 180).x).toBeCloseTo(80)
  })
})
