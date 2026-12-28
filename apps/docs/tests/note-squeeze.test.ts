// @vitest-environment jsdom
import { describe, expect, it, vi } from 'vitest'
import { settleNoteSqueezes } from '../src/renderer/editor/note-squeeze'
import type { NoteSqueeze } from '../src/renderer/pagination-types'

const measured = vi.hoisted(() => ({ next: (): number => 0 }))
vi.mock('../src/renderer/editor/justify-shrink', async (original) => ({
  ...(await original<typeof import('../src/renderer/editor/justify-shrink')>()),
  measureLineShrinks: () => {
    const perChar = measured.next()
    return perChar > 0 ? [{ from: 3, to: 4, perChar }] : []
  },
}))

/** settles a one-paragraph note whose lines ask for `asks(round)`; what each round drew */
function settle(asks: (round: number) => number) {
  let round = 0
  measured.next = () => asks(++round)
  const drawn: Array<NoteSqueeze[][] | undefined> = []
  const el = document.createElement('div')
  el.style.textAlign = 'justify'
  el.textContent = 'one two three'
  document.body.replaceChildren(el)
  const result = settleNoteSqueezes([{ runs: [{ text: 'one two three' }] }], (squeezes) => {
    drawn.push(squeezes)
    return [el]
  })
  return { result, drawn }
}

describe('settleNoteSqueezes', () => {
  it('draws once more with what the lines asked for, and stops when they ask for the same', () => {
    const { result, drawn } = settle(() => 0.5)
    expect(result).toEqual([[{ from: 3, to: 4, px: 0.5 }]])
    expect(drawn).toEqual([undefined, result])
  })

  it('returns what it drew last when the lines never settle', () => {
    const { result, drawn } = settle((round) => round / 10)
    expect(drawn).toHaveLength(10)
    expect(result).toEqual([[{ from: 3, to: 4, px: 0.9 }]])
    expect(drawn[9]).toEqual(result)
  })
})
