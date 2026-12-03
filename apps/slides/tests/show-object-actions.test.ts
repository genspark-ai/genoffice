import { describe, it, expect } from 'vitest'
import type { ObjectActions } from '../src/shared/ipc'
import { actionAt, linkMove, type SlideActionMap } from '../src/renderer/show-object-actions'

const node = (sourceId: string, x: number, y: number, w: number, h: number, children?: unknown[]) =>
  ({ sourceId, type: children ? 'group' : 'shape', box: { x, y, w, h }, children }) as never

const next: ObjectActions = { click: { link: { kind: 'action', action: 'nextslide' } } }
const ding: ObjectActions = { hover: { link: null, sound: { name: 'ding.wav', rId: 'rId3' } } }

describe('actionAt', () => {
  const actions: SlideActionMap = new Map([
    ['button', next],
    ['bell', ding],
    ['member', next],
  ])
  const nodes = [
    node('button', 0, 0, 100, 100),
    node('cover', 50, 50, 100, 100),
    node('bell', 200, 0, 50, 50),
    node('group', 300, 300, 200, 100, [node('member', 100, 0, 100, 100)]),
  ]

  it('finds the object for the event, through objects that have no action', () => {
    expect(actionAt(nodes, 60, 60, actions, 'click')?.sourceId).toBe('button')
    expect(actionAt(nodes, 60, 60, actions, 'hover')).toBeNull()
    expect(actionAt(nodes, 210, 10, actions, 'hover')?.action.sound?.name).toBe('ding.wav')
    expect(actionAt(nodes, 210, 10, actions, 'click')).toBeNull()
    expect(actionAt(nodes, 170, 170, actions, 'click')).toBeNull()
  })

  it('reaches a group member and reports its box on the slide', () => {
    expect(actionAt(nodes, 450, 350, actions, 'click')).toMatchObject({
      sourceId: 'member',
      box: { x: 400, y: 300, w: 100, h: 100 },
    })
    expect(actionAt(nodes, 350, 350, actions, 'click')).toBeNull()
  })

  it('skips an object an animation has not brought in yet', () => {
    const states = new Map([['button', { hidden: true }]])
    expect(actionAt(nodes, 10, 10, actions, 'click', states)).toBeNull()
  })
})

describe('linkMove', () => {
  // slide 2 is hidden: the show plays 0, 1, 3
  const order = [0, 1, 3]

  it('moves by the play order and stops at either end', () => {
    expect(linkMove({ kind: 'action', action: 'nextslide' }, order, 1)).toEqual({
      type: 'goto',
      pos: 2,
    })
    expect(linkMove({ kind: 'action', action: 'nextslide' }, order, 2)).toBeNull()
    expect(linkMove({ kind: 'action', action: 'previousslide' }, order, 0)).toBeNull()
    expect(linkMove({ kind: 'action', action: 'firstslide' }, order, 2)).toEqual({
      type: 'goto',
      pos: 0,
    })
    expect(linkMove({ kind: 'action', action: 'lastslide' }, order, 0)).toEqual({
      type: 'goto',
      pos: 2,
    })
  })

  it('jumps to a slide by its place in the order, not to a hidden one', () => {
    expect(linkMove({ kind: 'slide', slideIndex: 3 }, order, 0)).toEqual({ type: 'goto', pos: 2 })
    expect(linkMove({ kind: 'slide', slideIndex: 2 }, order, 0)).toBeNull()
  })

  it('names the moves the show carries out itself', () => {
    expect(linkMove({ kind: 'action', action: 'endshow' }, order, 0)).toEqual({ type: 'end' })
    expect(linkMove({ kind: 'action', action: 'lastslideviewed' }, order, 0)).toEqual({
      type: 'lastViewed',
    })
    expect(linkMove({ kind: 'url', url: 'https://example.com/' }, order, 0)).toEqual({
      type: 'url',
      url: 'https://example.com/',
    })
  })
})
