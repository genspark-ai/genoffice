import { describe, expect, it } from 'vitest'

import {
  HOVER_CARD_DELAY_MS,
  HOVER_CARD_EDGE,
  HOVER_CARD_GAP,
  HOVER_CARD_ICON_DELAY_MS,
  HOVER_CARD_NAME_LINES,
  cardNameTail,
  fitCardName,
  hoverCardBounds,
  parseHoverCardRequest,
  parseHoverCardSize,
  type HoverCardSize,
} from '../src/shared/tab-hover-card'

/**
 * What the strip, the main process and the card's page agree on for a tab's
 * hover card (src/shared/tab-hover-card.ts): which requests are requests, how
 * a name too long for the card is cut, and where the card's window goes.
 */

describe('parseHoverCardRequest', () => {
  it('takes a tab id and its two edges', () => {
    expect(parseHoverCardRequest({ id: 'tab-3', left: 120, right: 264 })).toEqual({
      id: 'tab-3',
      left: 120,
      right: 264,
    })
  })

  it('carries nothing but the tab and its place — the card says the name, not a state', () => {
    expect(parseHoverCardRequest({ id: 'a', left: 0, right: 36, note: 'Sleeping' })).toEqual({
      id: 'a',
      left: 0,
      right: 36,
    })
  })

  it('reads "take it down" and anything malformed as no request', () => {
    expect(parseHoverCardRequest(null)).toBeNull()
    expect(parseHoverCardRequest(undefined)).toBeNull()
    expect(parseHoverCardRequest('tab-3')).toBeNull()
    expect(parseHoverCardRequest({ id: '', left: 0, right: 10 })).toBeNull()
    expect(parseHoverCardRequest({ id: 3, left: 0, right: 10 })).toBeNull()
    expect(parseHoverCardRequest({ id: 'a', left: '0', right: 10 })).toBeNull()
    expect(parseHoverCardRequest({ id: 'a', left: 0, right: Infinity })).toBeNull()
    expect(parseHoverCardRequest({ id: 'a', left: NaN, right: 10 })).toBeNull()
    expect(parseHoverCardRequest({ id: 'a', left: 40, right: 10 })).toBeNull()
  })
})

describe('parseHoverCardSize', () => {
  it('takes the page answer', () => {
    const size = { width: 228, height: 74, insetLeft: 14, insetTop: 4, insetRight: 14 }
    expect(parseHoverCardSize(size)).toEqual(size)
  })

  it('refuses a size that could not place a window', () => {
    expect(parseHoverCardSize(undefined)).toBeNull()
    expect(
      parseHoverCardSize({ width: 0, height: 74, insetLeft: 0, insetTop: 0, insetRight: 0 }),
    ).toBeNull()
    expect(
      parseHoverCardSize({ width: 200, height: NaN, insetLeft: 0, insetTop: 0, insetRight: 0 }),
    ).toBeNull()
    expect(
      parseHoverCardSize({ width: 20, height: 40, insetLeft: 14, insetTop: 4, insetRight: 14 }),
    ).toBeNull()
    expect(
      parseHoverCardSize({ width: 200, height: 40, insetLeft: -1, insetTop: 4, insetRight: 14 }),
    ).toBeNull()
  })
})

describe('the name on the card', () => {
  // the card lays the text out to see whether it fits its three lines; here a
  // line holds 24 characters, near enough to the card at its widest
  const fits = (text: string): boolean => [...text].length <= 24 * HOVER_CARD_NAME_LINES
  // CJK names are written as \u escapes: one escape is one full-width character

  it('is the whole name whenever that fits', () => {
    const name =
      '2026 \u5e74\u7b2c\u56db\u5b63\u5ea6\u4ea7\u54c1\u89c4\u5212\u4e0e\u8def\u7ebf\u56fe\u8bc4\u5ba1\u7eaa\u8981\uff08\u7ec8\u7a3f\uff09.docx'
    expect(fitCardName(name, fits)).toBe(name)
    expect(HOVER_CARD_NAME_LINES).toBe(3)
  })

  it('is cut in the middle when it does not, keeping the end and the extension', () => {
    const name = `${'\u5f88\u957f\u7684\u540d\u5b57'.repeat(20)}\uff08\u7ec8\u7a3f\uff09v3.docx`
    const cut = fitCardName(name, fits)
    expect(fits(cut)).toBe(true)
    expect(cut.startsWith('\u5f88\u957f\u7684\u540d\u5b57\u5f88\u957f\u7684\u540d\u5b57')).toBe(
      true,
    )
    expect(cut.endsWith('\uff08\u7ec8\u7a3f\uff09v3.docx')).toBe(true)
    expect(cut.match(/…/g)).toHaveLength(1)
    // as much of the start as fits: one more character would not
    expect([...cut].length).toBe(24 * HOVER_CARD_NAME_LINES)
  })

  it('keeps the extension and six characters ahead of it', () => {
    expect(cardNameTail('Q4 Product Roadmap Review - Final Draft v3.docx')).toBe('aft v3.docx')
    expect(
      cardNameTail(
        '\u5e74\u5ea6\u9884\u7b97\u4e0e\u4eba\u5458\u7f16\u5236\u8ba1\u5212\uff08\u7b2c\u4e8c\u7248\uff09.xlsx',
      ),
    ).toBe('\u5212\uff08\u7b2c\u4e8c\u7248\uff09.xlsx')
    // no extension: the last six characters
    expect(
      cardNameTail(
        '\u672a\u547d\u540d\u6587\u6863\u7684\u4e00\u4e2a\u5f88\u957f\u7684\u6807\u9898',
      ),
    ).toBe('\u4e2a\u5f88\u957f\u7684\u6807\u9898')
    // a dot far from the end is part of the name
    expect(cardNameTail('v2.final draft of the long report')).toBe('report')
    expect(cardNameTail('.gitignore')).toBe('ignore')
  })

  it('never cuts through an emoji', () => {
    const name = `${'👨‍👩‍👧'.repeat(40)}.md`
    const cut = fitCardName(name, (text) => text.length <= 200)
    expect(cut.endsWith('👨‍👩‍👧.md')).toBe(true)
    expect(cut.replace(/👨‍👩‍👧/g, '')).toBe('….md')
  })

  it('still shows the start and the end of a name that no cut makes fit', () => {
    expect(fitCardName('\u62a5\u544a\u6c47\u603b\u6750\u6599.docx', () => false)).toBe(
      '…\u62a5\u544a\u6c47\u603b\u6750\u6599.docx'.replace('…', '…'),
    )
    expect(fitCardName(`${'\u957f'.repeat(30)}.docx`, () => false)).toBe(
      `\u957f…${'\u957f'.repeat(6)}.docx`,
    )
  })
})

describe('how long the pointer rests before the card comes', () => {
  it('is shorter on a tab that is its icon alone: the card is the only name it has', () => {
    expect(HOVER_CARD_ICON_DELAY_MS).toBe(200)
    expect(HOVER_CARD_DELAY_MS).toBe(500)
  })
})

describe('hoverCardBounds', () => {
  const content = { x: 200, y: 100, width: 1360, height: 900 }
  const size: HoverCardSize = { width: 228, height: 74, insetLeft: 14, insetTop: 4, insetRight: 14 }
  const STRIP = 40

  it('puts the card under the tab, its left edge on the tab left edge', () => {
    const bounds = hoverCardBounds(content, STRIP, { left: 300, right: 444 }, size)
    // the card itself starts insetLeft into its window
    expect(bounds.x + size.insetLeft).toBe(content.x + 300)
    expect(bounds.y + size.insetTop).toBe(content.y + STRIP + HOVER_CARD_GAP)
    expect(bounds.width).toBe(228)
    expect(bounds.height).toBe(74)
  })

  it('pulls a card near the right edge back inside the window', () => {
    const bounds = hoverCardBounds(content, STRIP, { left: 1300, right: 1336 }, size)
    const cardRight = bounds.x + size.width - size.insetRight
    expect(cardRight).toBe(content.x + content.width - HOVER_CARD_EDGE)
  })

  it('keeps clear of the left edge too', () => {
    const bounds = hoverCardBounds(content, STRIP, { left: 0, right: 36 }, size)
    expect(bounds.x + size.insetLeft).toBe(content.x + HOVER_CARD_EDGE)
  })

  it('starts a card wider than the window at its left edge', () => {
    const narrow = { x: 0, y: 0, width: 180, height: 600 }
    const bounds = hoverCardBounds(narrow, STRIP, { left: 90, right: 126 }, size)
    expect(bounds.x + size.insetLeft).toBe(HOVER_CARD_EDGE)
  })

  it('follows a strip made taller by the interface scale', () => {
    const bounds = hoverCardBounds(content, 60, { left: 300, right: 444 }, size)
    expect(bounds.y + size.insetTop).toBe(content.y + 60 + HOVER_CARD_GAP)
  })

  it('gives the window whole pixels', () => {
    const bounds = hoverCardBounds(
      content,
      STRIP,
      { left: 300.4, right: 444.4 },
      { width: 227.6, height: 73.2, insetLeft: 14, insetTop: 4, insetRight: 14 },
    )
    for (const value of Object.values(bounds)) expect(Number.isInteger(value)).toBe(true)
    expect(bounds.width).toBe(228)
    expect(bounds.height).toBe(74)
  })
})
