import { describe, expect, it } from 'vitest'

import { glidePosition, isNewQuery, streamTailRoom } from '../src/ai-stream-scroll'

describe('streamTailRoom', () => {
  it('leaves what the newest turn is short of filling the content box', () => {
    // 600 tall, 32 kept above the query and 32 padding below: 536 to fill; the turn takes 100
    expect(streamTailRoom(600, 32, 32, 100, false)).toBe(436)
  })

  it('shrinks by what the reply grows, so the scroll height stays put', () => {
    const before = streamTailRoom(600, 32, 32, 100, true)
    const after = streamTailRoom(600, 32, 32, 250, true)
    expect(before - after).toBe(150)
  })

  it('is gone once the turn fills the panel', () => {
    expect(streamTailRoom(600, 32, 32, 536, true)).toBe(0)
    expect(streamTailRoom(600, 32, 32, 2000, false)).toBe(0)
  })

  it('leaves more when the query rests closer to the top edge', () => {
    expect(streamTailRoom(600, 16, 32, 100, true)).toBe(452)
  })

  it('rounds down for a first turn, so a stream that fits does not start to scroll', () => {
    expect(streamTailRoom(600, 32, 32, 100.4, false)).toBe(435)
  })

  it('rounds up under earlier turns, so the resting place stays in reach', () => {
    expect(streamTailRoom(600, 32, 32, 100.4, true)).toBe(436)
  })
})

describe('isNewQuery', () => {
  const a = {}
  const b = {}

  it('is a send when one query is added at the end', () => {
    expect(isNewQuery({ count: 2, last: a }, { count: 3, last: b })).toBe(true)
    expect(isNewQuery({ count: 0, last: null }, { count: 1, last: a })).toBe(true)
  })

  it('is not a send when the reply streams under the same query', () => {
    expect(isNewQuery({ count: 3, last: a }, { count: 3, last: a })).toBe(false)
  })

  it('is not a send when a whole conversation appears or is cleared', () => {
    expect(isNewQuery({ count: 0, last: null }, { count: 4, last: a })).toBe(false)
    expect(isNewQuery({ count: 4, last: a }, { count: 0, last: null })).toBe(false)
  })

  describe('in a transcript kept to a fixed length', () => {
    const before = { count: 5, last: a, lastText: 'second to newest' }

    it('is a send when the oldest query went as the new one came: the count does not rise', () => {
      const now = { count: 5, last: b, lastText: 'newest', prevText: 'second to newest' }
      expect(isNewQuery(before, now)).toBe(true)
    })

    it('is a send when the new query is drawn in the element the last one had', () => {
      const now = { count: 5, last: a, lastText: 'newest', prevText: 'second to newest' }
      expect(isNewQuery(before, now)).toBe(true)
    })

    it('is not a send when the same queries are redrawn in other elements', () => {
      // an entry dropped under the reply: every query moves up one element
      const now = { count: 4, last: b, lastText: 'second to newest', prevText: 'third' }
      expect(isNewQuery(before, now)).toBe(false)
    })

    it('is not a send when the last two queries read the same and are redrawn under the reply', () => {
      const twice = { count: 5, last: a, lastText: 'again' }
      const now = { count: 4, last: b, lastText: 'again', prevText: 'again' }
      expect(isNewQuery(twice, now)).toBe(false)
    })

    it('is not a send when another conversation of the same length is shown', () => {
      const now = { count: 5, last: b, lastText: 'other', prevText: 'another' }
      expect(isNewQuery(before, now)).toBe(false)
    })
  })
})

describe('glidePosition', () => {
  it('starts at the start and ends at the target', () => {
    expect(glidePosition(100, 500, 0)).toBe(100)
    expect(glidePosition(100, 500, 280)).toBe(500)
    expect(glidePosition(100, 500, 9999)).toBe(500)
  })

  it('eases out: most of the way is covered in the first half', () => {
    expect(glidePosition(0, 400, 140)).toBe(350)
  })
})
