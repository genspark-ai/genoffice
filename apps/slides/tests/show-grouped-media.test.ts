import type { GroupRenderNode, RenderNode, RenderSlide } from '@genoffice/pptx-render'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { MediaCommand } from '../src/renderer/animation-play'
import { ShowMediaLayer } from '../src/renderer/components/ShowMediaLayer'
import { dblClickActionFor } from '../src/renderer/dblclick-action'
import { mediaOnSlide } from '../src/renderer/group-members'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

const box = (x: number, y: number, w: number, h: number, turn: object = {}) => ({
  x,
  y,
  w,
  h,
  rotationDeg: 0,
  ...turn,
})
const node = (id: string, b: ReturnType<typeof box>, more: object) =>
  ({ id: `r_${id}`, sourceId: id, box: b, ...more }) as unknown as RenderNode
const group = (id: string, b: ReturnType<typeof box>, children: RenderNode[], more: object = {}) =>
  node(id, b, { type: 'group', children, ...more }) as GroupRenderNode

// outer 200x100 at (100,100); inner 100x100 in its right half, turned a quarter and mirrored
const clip = node('clip', box(0, 0, 50, 100), { type: 'picture', media: 'video' })
const sound = node('sound', box(60, 30, 40, 40), { type: 'picture', media: 'audio' })
const inner = group('inner', box(100, 0, 100, 100, { rotationDeg: 90, flipH: true }), [clip])
const outer = group('outer', box(100, 100, 200, 100), [
  node('card', box(0, 0, 100, 100), { type: 'shape' }),
  sound,
  inner,
])
const own = node('own', box(10, 20, 80, 45, { rotationDeg: 30 }), {
  type: 'picture',
  media: 'video',
})
const nodes: RenderNode[] = [
  node('photo', box(0, 0, 10, 10), { type: 'picture' }),
  own,
  outer,
  group('diagram', box(0, 300, 100, 100), [clip], { smartArt: {} }),
  group('master', box(0, 400, 100, 100), [clip], { decoration: true }),
]
const slide = { widthPx: 960, heightPx: 540, nodes } as unknown as RenderSlide

describe('the videos and sounds of a slide', () => {
  it('are its own and those inside its groups, each where its groups carry it', () => {
    const found = mediaOnSlide(nodes)
    expect(found.map((n) => n.sourceId)).toEqual(['own', 'sound', 'clip'])
    expect(found[0]).toBe(own)
    expect(found[1]!.box).toMatchObject({ x: 160, y: 130, w: 40, h: 40, rotationDeg: 0 })
    // mirrored, then turned a quarter: the clip, the left half of its group, is its lower half
    const { x, y, w, h, rotationDeg, flipH } = found[2]!.box
    expect([x + w / 2, y + h / 2].map(Math.round)).toEqual([250, 175])
    expect(Math.round(rotationDeg)).toBe(90)
    expect(flipH).toBe(true)
  })

  it('play from a double-click in the editor inside a group as outside one', () => {
    const ctx = { editable: false, insideGroup: true, canEnterGroup: true, canPlayMedia: true }
    expect(dblClickActionFor(clip, ctx)).toEqual({ kind: 'playMedia' })
    expect(dblClickActionFor(clip, { ...ctx, canPlayMedia: false })).toMatchObject({
      kind: 'openTab',
    })
  })
})

describe('the show playing a video and a sound inside a group', () => {
  let root: Root
  let host: HTMLDivElement
  const play = vi.fn(function (this: HTMLMediaElement) {
    Object.defineProperty(this, 'paused', { value: false, configurable: true })
    this.dispatchEvent(new Event('play'))
    return Promise.resolve()
  })
  const pause = vi.fn(function (this: HTMLMediaElement) {
    Object.defineProperty(this, 'paused', { value: true, configurable: true })
    this.dispatchEvent(new Event('pause'))
  })
  const asked: string[] = []

  beforeEach(() => {
    play.mockClear()
    pause.mockClear()
    asked.length = 0
    HTMLMediaElement.prototype.play = play as unknown as HTMLMediaElement['play']
    HTMLMediaElement.prototype.pause = pause as unknown as HTMLMediaElement['pause']
    ;(window as unknown as { slidesApi: object }).slidesApi = {
      getMediaData: async (_slide: number, id: string) => {
        asked.push(id)
        return { kind: id === 'sound' ? 'audio' : 'video', dataUrl: `data:,${id}` }
      },
    }
    host = document.createElement('div')
    document.body.append(host)
    root = createRoot(host)
  })
  afterEach(() => {
    act(() => root.unmount())
    host.remove()
  })

  const show = async (commands: MediaCommand[], interactive = true, called = ['clip', 'sound']) => {
    await act(async () => {
      root.render(
        createElement(ShowMediaLayer, {
          slide,
          slideIndex: 0,
          width: 480,
          commands,
          epoch: 1,
          mediaBase: 0,
          interactive,
          calledIds: new Set(called),
        }),
      )
    })
  }
  const videos = () => [...host.querySelectorAll('video')]
  const playedBy = () => play.mock.contexts.map((el) => (el as HTMLMediaElement).src)

  it('stands each one on the slide with the turn and the mirroring of its groups', async () => {
    await show([])
    expect(asked).toEqual(['own', 'sound', 'clip'])
    const [top, member] = videos()
    expect(top!.style.transform).toBe('rotate(30deg)')
    expect(member!.style).toMatchObject({ width: '25px', height: '50px' })
    expect(member!.style.transform).toMatch(/^rotate\(90(\.0+)?deg\) scale\(-1, 1\)$/)
    const badge = host.querySelector('audio')!.parentElement!
    expect(badge.style).toMatchObject({ left: '80px', top: '65px', width: '20px', height: '20px' })
  })

  it('runs Play, Pause and Stop effects that name a member', async () => {
    await show([{ sourceId: 'clip', effect: 'mediaPlay' }])
    expect(playedBy()).toEqual(['data:,clip'])
    await show([
      { sourceId: 'clip', effect: 'mediaPlay' },
      { sourceId: 'sound', effect: 'mediaPlay' },
      { sourceId: 'clip', effect: 'mediaStop' },
    ])
    expect(playedBy()).toEqual(['data:,clip', 'data:,sound'])
    expect(pause.mock.contexts.map((el) => (el as HTMLMediaElement).src)).toEqual(['data:,clip'])
    // PowerPoint shows no control on media inside a group
    expect(host.querySelector('span')).toBeNull()
  })

  it('starts a member on a click and leaves it playing on the next, and keeps the click from turning the page', async () => {
    const turned = vi.fn()
    document.body.addEventListener('click', turned)
    await show([])
    const [top, member] = videos()
    act(() => member!.click())
    expect(playedBy()).toEqual(['data:,clip'])
    act(() => member!.click())
    expect(pause).not.toHaveBeenCalled()
    // a video of the slide itself pauses on its second click
    act(() => top!.click())
    act(() => top!.click())
    expect(pause).toHaveBeenCalledTimes(1)
    play.mockClear()
    act(() => host.querySelector('audio')!.parentElement!.click())
    expect(playedBy()).toEqual(['data:,sound'])
    expect(turned).not.toHaveBeenCalled()
    document.body.removeEventListener('click', turned)
  })

  it('leaves the click to the slide on a member the timing has no media effect for', async () => {
    await show([], true, ['sound'])
    const [top, member] = videos()
    expect([top!.style.pointerEvents, member!.style.pointerEvents]).toEqual(['', 'none'])
    expect(member!.style.cursor).toBe('')
    expect(host.querySelector('audio')!.parentElement!.style.cursor).toBe('pointer')
    await show([], true, [])
    expect(host.querySelector('audio')!.parentElement!.style.pointerEvents).toBe('none')
    // an effect in the click sequence still starts it
    await show([{ sourceId: 'clip', effect: 'mediaPlay' }], true, [])
    expect(playedBy()).toEqual(['data:,clip'])
  })

  it('lets the click through where the view does not take clicks on media', async () => {
    await show([], false)
    expect(videos().map((v) => v.style.pointerEvents)).toEqual(['none', 'none'])
  })
})
