import { describe, expect, it } from 'vitest'
import type { Board, Shape } from '../src/shared/board'
import { changeFits } from '../src/renderer/change-fits'

const note = (id: string, text = ''): Shape => ({
  id,
  type: 'note',
  x: 0,
  y: 0,
  width: 120,
  height: 80,
  color: '#253247',
  text,
})
const board = (...pages: Shape[][]): Board => ({
  format: 'genoffice-whiteboard',
  version: 2,
  title: 'Board',
  pages: pages.map((shapes, at) => ({ id: `page-${at + 1}`, shapes })),
})

describe('changeFits', () => {
  it('takes a change whose objects are ones a board holds', () => {
    const before = board([note('a')])
    const next = { ...before, pages: [{ ...before.pages[0], shapes: [note('a', 'typed')] }] }
    expect(changeFits(before, next)).toBe(true)
  })

  it('refuses a text longer than an object holds, on whichever page', () => {
    const before = board([note('a')], [note('b')])
    const long = note('b', 'x'.repeat(20_001))
    const next = { ...before, pages: [before.pages[0], { ...before.pages[1], shapes: [long] }] }
    expect(changeFits(before, next)).toBe(false)
  })

  it('refuses an object on a page the change adds', () => {
    const before = board([note('a')])
    const wide = { ...note('b'), width: -1 }
    const next = { ...before, pages: [...before.pages, { id: 'page-2', shapes: [wide] }] }
    expect(changeFits(before, next)).toBe(false)
  })

  it('does not look again at what the board already had', () => {
    // a board opened with an object outside the format stays editable around it
    const old = note('a', 'x'.repeat(20_001))
    const before = board([old])
    const next = { ...before, pages: [{ ...before.pages[0], shapes: [old, note('b')] }] }
    expect(changeFits(before, next)).toBe(true)
  })
})
