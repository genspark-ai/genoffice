import { afterEach, describe, expect, it, vi } from 'vitest'
import { Schema } from '@tiptap/pm/model'
import { TextSelection } from '@tiptap/pm/state'
import {
  paragraphDragSelection,
  pressedParagraph,
  startMultipageDrag,
  type MultipageDrag,
  type MultipageDragHost,
} from '../src/renderer/editor/multipage-drag'

const PAGE_W = 500

function host(over: Partial<MultipageDragHost> = {}) {
  const calls = { active: [] as number[], extend: 0, end: 0 }
  const rendered = { page: 0 }
  const h: MultipageDragHost = {
    pane: document.createElement('div'),
    pageAt: (x) => Math.floor(x / PAGE_W),
    activePage: () => rendered.page,
    setActivePage: (page) => calls.active.push(page),
    selecting: () => true,
    extend: () => calls.extend++,
    onEnd: () => calls.end++,
    ...over,
  }
  return { h, calls, rendered }
}

const move = (x: number, buttons = 1) =>
  window.dispatchEvent(new MouseEvent('mousemove', { clientX: x, clientY: 300, buttons }))

describe('startMultipageDrag', () => {
  let drag: MultipageDrag | null = null
  afterEach(() => drag?.end())

  it('asks for the page under the pointer on every move, so a turn still pending is taken back', () => {
    const { h, calls } = host()
    drag = startMultipageDrag(h, 100, 300, false)
    move(600)
    move(120)
    expect(calls.active).toEqual([1, 0])
    expect(calls.extend).toBe(0)
  })

  it('extends a drag that began on a painted page, but only on the page the editor is on', () => {
    const { h, calls, rendered } = host()
    drag = startMultipageDrag(h, 100, 300, true)
    drag.anchor = 5
    move(200)
    expect(calls.extend).toBe(1)
    move(700)
    expect(calls.extend).toBe(1)
    rendered.page = 1
    move(710)
    expect(calls.extend).toBe(2)
    expect([drag.x, drag.y]).toEqual([710, 300])
  })

  it('holds the page of a press on a painted page until its caret is placed', () => {
    const { h, calls } = host()
    drag = startMultipageDrag(h, 600, 300, true)
    move(100)
    expect(calls.active).toEqual([])
    expect(calls.extend).toBe(0)
    drag.anchor = 5
    move(110)
    expect(calls.active).toEqual([0])
  })

  it('leaves the page alone while the press has not changed the selection', () => {
    let selecting = false
    const { h, calls } = host({ selecting: () => selecting })
    drag = startMultipageDrag(h, 100, 300, false)
    move(600)
    expect(calls.active).toEqual([])
    selecting = true
    move(610)
    expect(calls.active).toEqual([1])
  })

  it('follows a paragraph drag from the press on: the triple click has already selected', () => {
    const { h, calls } = host({ selecting: () => false })
    drag = startMultipageDrag(h, 100, 300, false, { from: 1, to: 4 })
    move(600)
    expect(calls.active).toEqual([1])
    expect(calls.extend).toBe(0)
  })

  it('follows the page that scrolls under a pointer held still', () => {
    let page = 0
    const { h, calls } = host({ pageAt: () => page })
    drag = startMultipageDrag(h, 100, 300, false)
    page = 2
    h.pane.dispatchEvent(new Event('scroll'))
    expect(calls.active).toEqual([2])
  })

  it.each([
    ['the release', () => window.dispatchEvent(new MouseEvent('mouseup'))],
    ['a move without the button', () => move(600, 0)],
    ['a drag-and-drop taking over the press', () => window.dispatchEvent(new Event('dragstart'))],
    ['the window losing focus', () => window.dispatchEvent(new Event('blur'))],
  ])('ends on %s and stops following', (_name, fire) => {
    const { h, calls } = host()
    drag = startMultipageDrag(h, 100, 300, false)
    fire()
    expect(calls.end).toBe(1)
    move(600)
    h.pane.dispatchEvent(new Event('scroll'))
    expect(calls.active).toEqual([])
    drag.end()
    expect(calls.end).toBe(1)
  })

  it('leaves the page alone where the pointer is over none', () => {
    const { h, calls } = host({ pageAt: vi.fn(() => null) })
    drag = startMultipageDrag(h, 100, 300, true)
    move(600)
    expect(calls.active).toEqual([])
    expect(calls.extend).toBe(0)
  })
})

const schema = new Schema({
  nodes: {
    doc: { content: 'block+' },
    paragraph: { group: 'block', content: 'text*' },
    table: { group: 'block', content: 'paragraph+' },
    text: {},
  },
})
const p = (text: string) => schema.node('paragraph', null, text ? [schema.text(text)] : [])
// one 1..4, two 6..9, a cell 12..15, last 18..22
const doc = schema.node('doc', null, [
  p('one'),
  p('two'),
  schema.node('table', null, [p('cel')]),
  p('last'),
])

describe('paragraphDragSelection', () => {
  const ends = (block: { from: number; to: number }, pos: number) => {
    const sel = paragraphDragSelection(doc, block, pos)
    return [sel.anchor, sel.head]
  }

  it('takes the whole paragraph under the pointer, after the one the drag began on', () => {
    expect(ends({ from: 1, to: 4 }, 7)).toEqual([1, 9])
    expect(ends({ from: 1, to: 4 }, 20)).toEqual([1, 22])
    expect(ends({ from: 1, to: 4 }, 13)).toEqual([1, 15])
  })

  it('turns round before the paragraph it began on, which stays selected', () => {
    expect(ends({ from: 18, to: 22 }, 8)).toEqual([22, 6])
    expect(ends({ from: 6, to: 9 }, 2)).toEqual([9, 1])
  })

  it('keeps to the paragraph it began on while the pointer is still in it', () => {
    expect(ends({ from: 6, to: 9 }, 6)).toEqual([6, 9])
    expect(ends({ from: 6, to: 9 }, 9)).toEqual([6, 9])
  })

  it('takes the nearest paragraph from a place between blocks', () => {
    expect(ends({ from: 1, to: 4 }, 11)).toEqual([1, 15])
  })
})

describe('pressedParagraph', () => {
  const empty = schema.node('doc', null, [p('one'), p(''), p('two')])
  const block = (d: typeof doc, from: number, to: number) =>
    pressedParagraph(TextSelection.create(d, from, to))

  it('is the paragraph selected from end to end', () => {
    expect(block(doc, 6, 9)).toEqual({ from: 6, to: 9 })
  })

  it('is an empty paragraph, where the whole of it is a caret', () => {
    expect(block(empty, 6, 6)).toEqual({ from: 6, to: 6 })
  })

  it('is not a caret in text, part of a paragraph, or more than one', () => {
    expect(block(doc, 7, 7)).toBeNull()
    expect(block(doc, 6, 8)).toBeNull()
    expect(block(doc, 1, 9)).toBeNull()
  })
})
