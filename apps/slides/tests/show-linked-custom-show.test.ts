import { describe, expect, it } from 'vitest'
import {
  computePlayOrder,
  customShowSeq,
  enterCustomShow,
  framePos,
  frameVisited,
  leaveCustomShow,
  resumeShowSeq,
  type ShowSeqState,
} from '../src/renderer/slideshow-utils'

// six slides, the fourth hidden
const slides = [{}, {}, {}, { hidden: true }, {}, {}]
const main: ShowSeqState = { seq: { startAt: 0 }, frames: [] }
const orderOf = (state: ShowSeqState, revealed?: ReadonlySet<number>) =>
  computePlayOrder(slides, state.seq.startAt, state.seq.customOrder, revealed)
const from = (pos: number, slide: number, back: boolean, visited: number[] = []) => ({
  pos,
  slide,
  visited,
  back,
})

describe('a link to a custom show', () => {
  it('plays the show from its first slide, in its order, without its hidden slides', () => {
    expect(customShowSeq(slides, [4, 3, 1])).toEqual({ startAt: 4, customOrder: [4, 3, 1] })
    const inShow = enterCustomShow(main, slides, [4, 3, 1], from(2, 2, true))!
    expect(orderOf(inShow)).toEqual([4, 1])
    // a show that opens on a hidden slide still starts there, as a custom show played by itself does
    expect(customShowSeq(slides, [3])).toEqual({ startAt: 3, customOrder: [3] })
  })

  it('does nothing for a show that is gone or has no slide left in the deck', () => {
    expect(enterCustomShow(main, slides, undefined, from(0, 0, true))).toBeNull()
    expect(enterCustomShow(main, slides, [], from(0, 0, true))).toBeNull()
    expect(enterCustomShow(main, slides, [9, -1], from(0, 0, true))).toBeNull()
  })

  it('comes back to the slide of the link, with its Last Slide Viewed history', () => {
    const inShow = enterCustomShow(main, slides, [5, 4], from(2, 2, true, [0, 1]))!
    const left = leaveCustomShow(inShow)!
    expect(left.state).toEqual(main)
    expect(left.frame).toMatchObject({ pos: 2, slide: 2, visited: [0, 1], back: true })
    expect(frameVisited(orderOf(left.state), left.frame)).toEqual([0, 1])
    expect(framePos(orderOf(left.state), left.frame)).toBe(2)
    expect(leaveCustomShow(main)).toBeNull()
  })

  it('finds the slide of the link and its history again after H revealed a hidden slide before them', () => {
    // the history is kept as slides: 4 and 5 sat at positions 3 and 4 before slide 3 was revealed
    const inShow = enterCustomShow(main, slides, [1], from(3, 4, true, [0, 5]))!
    const left = leaveCustomShow(inShow)!
    const order = orderOf(left.state, new Set([3]))
    expect(framePos(order, left.frame)).toBe(4)
    expect(frameVisited(order, left.frame)).toEqual([0, 5])
  })

  it('handed to another view it goes on from the slide on screen and still comes back to the link', () => {
    const inShow = enterCustomShow(main, slides, [4, 3, 1], from(2, 2, true, [0]))!
    // H had revealed the hidden slide and the show was on it
    const resumed = resumeShowSeq(inShow, 3, undefined)
    expect(orderOf(resumed)).toEqual([4, 3, 1])
    const left = leaveCustomShow(resumed)!
    expect(left.state).toEqual(main)
    expect(left.frame).toMatchObject({ pos: 2, slide: 2, visited: [0], back: true })
    // a link on a slide H revealed: the slides revealed come along, so the way back finds it
    const fromHidden = enterCustomShow(main, slides, [1], from(3, 3, true))!
    const back = leaveCustomShow(resumeShowSeq({ ...fromHidden, revealed: [3] }, 1, undefined))!
    expect(framePos(orderOf(back.state, new Set([3])), back.frame)).toBe(3)
    // nothing handed over: the view's own start and order
    expect(resumeShowSeq(undefined, 1, [1, 2])).toEqual({
      seq: { startAt: 1, customOrder: [1, 2] },
      frames: [],
    })
  })

  it('a show linked from inside a linked show returns one level at a time', () => {
    const first = enterCustomShow(main, slides, [4, 5], from(1, 1, true))!
    const second = enterCustomShow(first, slides, [0, 2], from(1, 5, false))!
    expect(second.frames.map((f) => f.back)).toEqual([true, false])
    expect(orderOf(second)).toEqual([0, 2])
    const back = leaveCustomShow(second)!
    expect(back.state.seq).toEqual(first.seq)
    expect(back.frame.slide).toBe(5)
    expect(leaveCustomShow(back.state)!.state).toEqual(main)
  })

  it('a link that keeps leading into its own show does not pile up without end', () => {
    let state = main
    for (let i = 0; i < 80; i++) state = enterCustomShow(state, slides, [0, 1], from(0, 0, true))!
    expect(state.frames).toHaveLength(50)
  })
})
