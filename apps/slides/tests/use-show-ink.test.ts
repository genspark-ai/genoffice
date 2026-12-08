import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import type { ShowInkEvent } from '../src/shared/ipc'
import { hasInk, isStroke } from '../src/renderer/show-ink'
import { showMayMove, slideClickDoes } from '../src/renderer/show-keys'
import { useShowInk, type ShowInkTools } from '../src/renderer/use-show-ink'

;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true

let root: Root | null = null
afterEach(() => {
  act(() => root?.unmount())
  root = null
})

/** the hook on a slide, with what it sends to the audience window */
function mount(slide: number) {
  const sent: ShowInkEvent[] = []
  const emit = vi.fn((event: ShowInkEvent) => void sent.push(event))
  let tools!: ShowInkTools
  function Probe({ at }: { at: number }) {
    tools = useShowInk(at, 0.5625, emit)
    return null
  }
  root = createRoot(document.createElement('div'))
  const show = (at: number) => act(() => root!.render(createElement(Probe, { at })))
  show(slide)
  return { show, sent, tools: () => tools }
}
const lastSet = (sent: ShowInkEvent[]) =>
  [...sent].reverse().find((e): e is Extract<ShowInkEvent, { type: 'set' }> => e.type === 'set')

describe('a press that never moved is a dot of ink, whichever way it ends', () => {
  // each stroke also carries when it began
  const dot = { tool: 'pen', color: '#ff0000', points: [0.5, 0.5], at: expect.any(Number) }

  it('is ink as soon as the pointer is down, and the audience is sent it', () => {
    const { tools, sent } = mount(0)
    act(() => tools().press('pen', 0.5, 0.5))
    expect(tools().strokes).toEqual([dot])
    expect(hasInk(tools().ink)).toBe(true)
    expect(sent.at(-1)).toMatchObject({ type: 'stroke-start', x: 0.5, y: 0.5, tool: 'pen' })
  })

  it('stays on its slide when the slide changes under it, and does not grow there', () => {
    const { tools, show, sent } = mount(0)
    act(() => tools().press('pen', 0.5, 0.5))
    show(1)
    expect(tools().strokes).toEqual([])
    expect(lastSet(sent)?.strokes).toEqual([])
    // the stroke ended with the slide change
    act(() => tools().drag('pen', 0.6, 0.6))
    show(0)
    expect(tools().strokes).toEqual([dot])
    expect(lastSet(sent)?.strokes).toEqual([dot])
    expect(hasInk(tools().ink)).toBe(true)
  })

  it('stays when the press is taken away (pointercancel ends the stroke as a release does)', () => {
    const { tools } = mount(0)
    act(() => tools().press('pen', 0.5, 0.5))
    act(() => tools().release())
    act(() => tools().drag('pen', 0.6, 0.6))
    expect(tools().strokes).toEqual([dot])
    expect(hasInk(tools().ink)).toBe(true)
  })

  it('a stroke that moved stays through a slide change too', () => {
    const { tools, show, sent } = mount(0)
    act(() => tools().press('pen', 0.1, 0.1))
    act(() => tools().drag('pen', 0.2, 0.2))
    show(1)
    show(0)
    expect(tools().strokes).toHaveLength(1)
    expect(tools().strokes.every(isStroke)).toBe(true)
    expect(lastSet(sent)?.strokes).toHaveLength(1)
  })

  it('the eraser takes a dot', () => {
    const { tools, sent } = mount(0)
    act(() => tools().press('pen', 0.5, 0.5))
    act(() => tools().release())
    act(() => tools().press('eraser', 0.5, 0.5))
    expect(tools().strokes).toEqual([])
    expect(hasInk(tools().ink)).toBe(false)
    expect(lastSet(sent)?.strokes).toEqual([])
  })
})

describe('while the keep-ink question is up', () => {
  it('the show may not move, and a click on the slide does nothing wherever it comes from', () => {
    expect(showMayMove(true)).toBe(false)
    expect(showMayMove(false)).toBe(true)
    expect(slideClickDoes(false, 'none', true)).toBe('nothing')
    expect(slideClickDoes(false, 'black', true)).toBe('nothing')
    expect(slideClickDoes(false, 'none', false)).toBe('act')
  })
})
