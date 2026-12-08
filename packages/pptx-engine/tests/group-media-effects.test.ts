import { describe, expect, it } from 'vitest'
import {
  addElement,
  addMedia,
  createBlankPptx,
  elementSpid,
  getSlideAnimations,
  groupElements,
  openPptx,
  savePptx,
  setSlideAnimations,
  ungroupElement,
  type GroupElement,
  type SlideAnimation,
} from '../src/index'

const EMU = 914400
const box = (x: number) => ({ x, y: 0, cx: EMU, cy: EMU })
const effect = (spid: number, more: Partial<SlideAnimation>): SlideAnimation => ({
  spid,
  effect: 'mediaPlay',
  trigger: 'onClick',
  durationMs: 0,
  delayMs: 0,
  ...more,
})

/** a video with the effects PowerPoint gives one it inserts, a second video and a shape with effects */
async function deck(only?: 'a') {
  const opened = await openPptx(await createBlankPptx())
  for (const x of [0, 2 * EMU]) {
    addMedia(opened, 0, {
      kind: 'video',
      bytes: new Uint8Array([1, 2, 3]),
      ext: 'mp4',
      offset: box(x),
    })
  }
  const slide = opened.deck.slides[0]!
  addElement(slide, { kind: 'rect', offset: box(4 * EMU) })
  const [a, b, card] = slide.elements.map((e) => e.id) as [string, string, string]
  const spid = (id: string) => elementSpid(slide.elements.find((e) => e.id === id)!)!
  const ids = { a: spid(a), b: spid(b), card: spid(card) }
  const own = [
    effect(ids.a, { mediaKind: 'video' }),
    effect(ids.a, { effect: 'mediaPause', mediaKind: 'video', triggerSpid: ids.a }),
  ]
  const others = [
    effect(ids.card, { effect: 'fade', durationMs: 500 }),
    effect(ids.b, { mediaKind: 'video', trigger: 'afterPrev' }),
    effect(ids.b, { effect: 'mediaStop', mediaKind: 'video', triggerSpid: ids.card }),
  ]
  setSlideAnimations(slide, only ? own : [own[0]!, ...others.slice(0, 2), own[1]!, others[2]!])
  return { opened, a, b, card, ids }
}

type Opened = Awaited<ReturnType<typeof deck>>['opened']
const timing = (opened: Opened) => opened.deck.slides[0]!.bodySuffix
const left = (opened: Opened) =>
  getSlideAnimations(opened.deck.slides[0]!).map((x) => [x.spid, x.effect])
/** the media a click calls, by the shape clicked: sequences the model keeps as bytes */
const calls = (opened: Opened) =>
  [
    ...timing(opened).matchAll(
      /nodeType="interactiveSeq".*?<p:spTgt spid="(\d+)".*?cmd="(\w+).*?<p:spTgt spid="(\d+)"/g,
    ),
  ].map((m) => [Number(m[1]), m[2], Number(m[3])])
const node = (spid: number) => new RegExp(`<p:video>(?:(?!</p:video>).)*<p:spTgt spid="${spid}"/>`)

describe('grouping a video', () => {
  it('takes its Play, Pause and Stop effects off the slide and leaves its media node', async () => {
    const { opened, a, card, ids } = await deck()
    expect(left(opened)).toHaveLength(3)
    expect(calls(opened)).toEqual([
      [ids.a, 'togglePause', ids.a],
      [ids.card, 'stop', ids.b],
    ])
    expect(groupElements(opened, 0, [a, card])).toBeTruthy()
    const kept = [
      [ids.card, 'fade'],
      [ids.b, 'mediaPlay'],
    ]
    const check = (deck: Opened) => {
      expect(left(deck)).toEqual(kept)
      expect(calls(deck)).toEqual([[ids.card, 'stop', ids.b]])
      expect(timing(deck)).toMatch(node(ids.a))
      expect(timing(deck)).toMatch(node(ids.b))
    }
    check(opened)
    const again = await openPptx(await savePptx(opened))
    check(again)
    const group = again.deck.slides[0]!.elements.find((e) => e.type === 'group') as GroupElement
    expect(group.children.map((c) => c.type).sort()).toEqual(['picture', 'shape'])

    // PowerPoint does not give them back to a video taken out of its group
    expect(ungroupElement(again, 0, group.id)).toBeTruthy()
    check(again)
  })

  it('leaves only the media node when those were all the slide had', async () => {
    const { opened, a, card, ids } = await deck('a')
    expect(left(opened)).toHaveLength(1)
    expect(calls(opened)).toHaveLength(1)
    groupElements(opened, 0, [a, card])
    expect(left(opened)).toEqual([])
    expect(calls(opened)).toEqual([])
    expect(timing(opened)).toMatch(node(ids.a))
    const again = await openPptx(await savePptx(opened))
    expect(timing(again)).toMatch(node(ids.a))
    expect(timing(again)).not.toContain('mediacall')
  })

  it("takes the Play another shape's click starts, and leaves every other effect its bytes", async () => {
    const { opened, a, b, card, ids } = await deck()
    const slide = opened.deck.slides[0]!
    const other = addElement(slide, { kind: 'rect', offset: box(6 * EMU) })
    const all = getSlideAnimations(slide)
    setSlideAnimations(slide, [
      ...all,
      effect(ids.a, { mediaKind: 'video', triggerSpid: ids.card }),
    ])
    expect(calls(opened)).toContainEqual([ids.card, 'playFrom', ids.a])
    const kept = (xml: string) =>
      [...xml.matchAll(/<p:par><p:cTn id="\d+" presetID.*?<\/p:par>/g)]
        .map((m) => m[0])
        .filter((par) => !par.includes(`<p:spTgt spid="${ids.a}"/>`))
    const before = kept(timing(opened))
    expect(before).toHaveLength(3)

    expect(groupElements(opened, 0, [a, other.id])).toBeTruthy()
    expect(kept(timing(opened))).toEqual(before)
    expect(timing(opened)).not.toMatch(
      new RegExp(`<p:cmd\\b[^>]*>(?:(?!</p:cmd>).)*spid="${ids.a}"`),
    )
    expect(calls(opened)).toEqual([[ids.card, 'stop', ids.b]])
    expect(timing(opened)).toMatch(node(ids.a))
    void [b, card]
  })

  it('takes them off an audio clip as well', async () => {
    const opened = await openPptx(await createBlankPptx())
    addMedia(opened, 0, {
      kind: 'audio',
      bytes: new Uint8Array([1, 2, 3]),
      ext: 'mp3',
      offset: box(0),
    })
    const slide = opened.deck.slides[0]!
    const card = addElement(slide, { kind: 'rect', offset: box(2 * EMU) })
    const clip = slide.elements.find((e) => e.type === 'picture')!
    const spid = elementSpid(clip)!
    setSlideAnimations(slide, [
      effect(spid, { mediaKind: 'audio' }),
      effect(spid, { effect: 'mediaPause', mediaKind: 'audio', triggerSpid: spid }),
    ])
    expect(groupElements(opened, 0, [clip.id, card.id])).toBeTruthy()
    expect(left(opened)).toEqual([])
    expect(timing(opened)).not.toContain('mediacall')
    expect(timing(opened)).toMatch(/<p:audio>(?:(?!<\/p:audio>).)*<p:spTgt spid="\d+"\/>/)
    expect(timing(opened)).not.toContain('<p:seq')
  })

  it('leaves the effects of a video that is not grouped, and the timing bytes with them', async () => {
    const { opened, card } = await deck()
    const slide = opened.deck.slides[0]!
    const other = addElement(slide, { kind: 'rect', offset: box(6 * EMU) }).id
    const before = /<p:timing>.*<\/p:timing>/s.exec(slide.bodySuffix)![0]
    expect(groupElements(opened, 0, [card, other])).toBeTruthy()
    expect(timing(opened)).toContain(before)
  })
})
