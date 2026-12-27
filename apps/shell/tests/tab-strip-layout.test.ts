import { describe, expect, it } from 'vitest'

import {
  TAB_ACTIVE_FLOOR,
  TAB_ACTIVE_MIN_WIDTH,
  TAB_CLOSE_MIN_WIDTH,
  TAB_COMFORT_WIDTH,
  TAB_ELLIPSIS_ROOM,
  TAB_GAP,
  TAB_ICON_WIDTH,
  TAB_MAX_WIDTH,
  TAB_MIN_TEXT_WIDTH,
  TAB_ONE_CHAR,
  TAB_TIGHT_CHROME,
  TAB_TWO_CHARS,
  TAB_TWO_CHAR_WIDTH,
  fitTabName,
  holdAfterClose,
  layoutTabStrip,
  levelCap,
  stripIndexForSlot,
  tabNameRoom,
  tabTightness,
  type StripInput,
  type StripLayout,
  type StripTab,
} from '../src/shared/tab-strip-layout'

/**
 * The width and collapse rules of the tab strip (src/shared/tab-strip-layout.ts):
 * what gives way first as room runs out, how far a name is cut before the tab
 * is an icon, what the current tab always keeps, which tabs go to the tab list,
 * and how the strip holds still after a tab is closed with the mouse.
 */

const HOME_FULL = 108
const HOME_ICON = 36

/** document tabs t1..tn with the given natural widths; `active` is 1-based, 0 = Home is current */
function tabs(naturals: readonly number[], active = 1): StripTab[] {
  return naturals.map((natural, i) => ({ id: `t${i + 1}`, natural, active: active === i + 1 }))
}

function layout(naturals: readonly number[], available: number, active = 1, lastPlaceId?: string) {
  const input: StripInput = {
    available,
    homeFull: HOME_FULL,
    homeIcon: HOME_ICON,
    tabs: tabs(naturals, active),
    lastPlaceId,
  }
  return layoutTabStrip(input)
}

const widths = (result: ReturnType<typeof layout>) => result.shown.map((tab) => tab.width)
const ids = (result: ReturnType<typeof layout>) => result.shown.map((tab) => tab.id)

describe('levelCap', () => {
  it('cuts only the long widths, to one common size', () => {
    // 100 stays whole; the two long ones share what is left
    expect(levelCap([100, 240, 240], 400)).toBe(150)
  })

  it('cuts every width once the room is below the shortest share', () => {
    expect(levelCap([100, 240, 240], 240)).toBe(80)
  })

  it('has no cap when everything fits', () => {
    expect(levelCap([100, 120], 300)).toBe(Infinity)
    expect(levelCap([], 10)).toBe(Infinity)
  })
})

describe('layoutTabStrip — while there is room', () => {
  it('gives every tab the width of its own name and Home its label', () => {
    const result = layout([120, 240, 150], 1000)
    expect(result.homeCollapsed).toBe(false)
    expect(result.homeWidth).toBe(HOME_FULL)
    expect(widths(result)).toEqual([120, 240, 150])
    expect(result.hidden).toEqual([])
    expect(result.lastPlaceId).toBeNull()
  })

  it('never lets a name stretch a tab past the maximum', () => {
    expect(widths(layout([900], 2000))).toEqual([TAB_MAX_WIDTH])
  })

  it('does not change any width when another tab becomes the current one', () => {
    const naturals = [120, 240, 150]
    expect(widths(layout(naturals, 1000, 1))).toEqual(widths(layout(naturals, 1000, 3)))
  })
})

describe('layoutTabStrip — what gives way, in order', () => {
  it('1. Home drops its label before any name is cut', () => {
    // 120 + 240 + 150 + 3 gaps = 519; with the Home label 627, with the icon 555
    const result = layout([120, 240, 150], 600)
    expect(result.homeCollapsed).toBe(true)
    expect(result.homeWidth).toBe(HOME_ICON)
    expect(widths(result)).toEqual([120, 240, 150])
  })

  it('2. long names shorten first and short ones stay whole', () => {
    // current tab t1 keeps 120; 500 - 36 - 12 - 120 = 332 for t2..t4
    const result = layout([120, 240, 100, 240], 500)
    expect(widths(result)).toEqual([120, 116, 100, 116])
    expect(result.shown.every((tab) => tab.mode === 'full')).toBe(true)
  })

  it('2. then background tabs narrow together', () => {
    const result = layout([120, 240, 100, 240], 420)
    // 420 - 36 - 12 - 120 = 252 over three background tabs
    expect(widths(result)).toEqual([120, 84, 84, 84])
  })

  it('2. the current tab keeps its whole name while the others are cut', () => {
    const result = layout([240, 240, 240, 240], 600, 3)
    expect(result.shown[2]!.width).toBe(TAB_MAX_WIDTH)
    for (const tab of result.shown.filter((t) => t.id !== 't3'))
      expect(tab.width).toBeLessThan(TAB_MAX_WIDTH)
  })

  it('3. the current tab shortens only once the others are down to a name that still reads', () => {
    // five background tabs at 96 = 480; 734 - 36 - 18 = 680 leaves 200 for the current one
    const result = layout([240, 240, 240, 240, 240, 240], 734, 1)
    expect(widths(result)).toEqual([200, 96, 96, 96, 96, 96])
    expect(TAB_COMFORT_WIDTH).toBe(96)
  })

  it('3. the current tab stops at its floor', () => {
    // 678 - 36 - 18 = 624 = 5 × 96 + 144
    expect(widths(layout([240, 240, 240, 240, 240, 240], 678, 1))).toEqual([
      TAB_ACTIVE_MIN_WIDTH,
      96,
      96,
      96,
      96,
      96,
    ])
  })

  it('4. then the others narrow together again, down to two whole characters', () => {
    // one pixel less: the current tab holds about six characters, the others give
    // (whole pixels: the four left over go to the leading tabs, so the strip stays full)
    expect(widths(layout([240, 240, 240, 240, 240, 240], 677, 1))).toEqual([
      144, 96, 96, 96, 96, 95,
    ])
    // 493 - 36 - 18 = 439 = 144 + 5 × 59: icon and two characters
    const twoChars = layout([240, 240, 240, 240, 240, 240], 493, 1)
    expect(widths(twoChars)).toEqual([144, 59, 59, 59, 59, 59])
    expect(TAB_TWO_CHAR_WIDTH).toBe(59)
    for (const tab of twoChars.shown.slice(1)) {
      expect(tab.mode).toBe('full')
      expect(tab.nameRoom).toBeGreaterThanOrEqual(TAB_TWO_CHARS)
    }
  })

  it('5. then the current tab gives a little more, so the others keep two characters', () => {
    // one pixel less than the last case: it comes off the current tab, not off the two characters
    expect(widths(layout([240, 240, 240, 240, 240, 240], 492, 1))).toEqual([
      143, 59, 59, 59, 59, 59,
    ])
    // … down to its floor: 465 - 36 - 18 = 411 = 116 + 5 × 59
    expect(widths(layout([240, 240, 240, 240, 240, 240], 465, 1))).toEqual([
      TAB_ACTIVE_FLOOR,
      59,
      59,
      59,
      59,
      59,
    ])
    expect(TAB_ACTIVE_FLOOR).toBe(116)
  })

  it('6. then the others go down to one whole character', () => {
    expect(widths(layout([240, 240, 240, 240, 240, 240], 464, 1))).toEqual([
      116, 59, 59, 59, 59, 58,
    ])
    // 400 - 36 - 18 = 346 = 116 + 5 × 46: the narrowest name
    const narrowest = layout([240, 240, 240, 240, 240, 240], 400, 1)
    expect(widths(narrowest)).toEqual([116, 46, 46, 46, 46, 46])
    expect(narrowest.shown.every((tab) => tab.mode === 'full')).toBe(true)
    for (const tab of narrowest.shown.slice(1))
      expect(tab.nameRoom).toBeGreaterThanOrEqual(TAB_ONE_CHAR)
    // and one pixel less turns them into icons
    const icons = layout([240, 240, 240, 240, 240, 240], 399, 1)
    expect(icons.shown[0]!.width).toBe(TAB_ACTIVE_FLOOR)
    expect(icons.shown.slice(1).every((tab) => tab.mode === 'icon')).toBe(true)
  })

  it('keeps names on twelve tabs in a window 1100 wide, where they used to be icons', () => {
    // the strip of a 1100px window has about 851px for its tabs; the rule this
    // replaced took a name off every tab under 64px, which here was all of them
    const result = layout(Array(12).fill(200), 851, 5)
    const background = result.shown.filter((tab) => tab.id !== 't5')
    expect(background.every((tab) => tab.mode === 'full')).toBe(true)
    expect(background.every((tab) => tab.width >= TAB_TWO_CHAR_WIDTH && tab.width < 64)).toBe(true)
    expect(background.every((tab) => tab.nameRoom >= TAB_TWO_CHARS)).toBe(true)
    expect(result.hidden).toEqual([])
  })

  it('a current tab with a short name is never widened to the floor', () => {
    const result = layout([90, 240, 240, 240, 240, 240, 240, 240], 420, 1)
    expect(result.shown[0]!.width).toBe(90)
  })

  it('7. a tab that cannot show one whole character is its icon alone', () => {
    const result = layout(Array(12).fill(200), 640, 4)
    const background = result.shown.filter((tab) => tab.id !== 't4')
    expect(background.every((tab) => tab.mode === 'icon' && tab.nameRoom === 0)).toBe(true)
    // still narrowing together (whole pixels, so at most one apart), between
    // the icon size and the narrowest name
    const each = Math.min(...background.map((tab) => tab.width))
    expect(background.every((tab) => tab.width - each <= 1)).toBe(true)
    expect(each).toBeGreaterThanOrEqual(TAB_ICON_WIDTH)
    expect(each).toBeLessThan(TAB_MIN_TEXT_WIDTH)
    expect(result.shown[3]!.width).toBe(TAB_ACTIVE_FLOOR)
    expect(result.hidden).toEqual([])
  })

  it('never shows a name in less room than one whole character', () => {
    for (let available = 200; available <= 2400; available += 7) {
      for (const active of [0, 1, 9]) {
        const result = layout(
          [130, 240, 110, 240, 240, 95, 180, 240, 240, 150, 240, 120],
          available,
          active,
        )
        for (const tab of result.shown) {
          if (tab.mode === 'full') expect(tab.nameRoom).toBeGreaterThanOrEqual(TAB_ONE_CHAR)
          else expect(tab.nameRoom).toBe(0)
        }
      }
    }
  })

  it('with Home current there is no wide tab: the documents share the room evenly', () => {
    const named = layout(Array(12).fill(200), 700, 0)
    expect(Math.max(...widths(named)) - Math.min(...widths(named))).toBeLessThanOrEqual(1)
    expect(named.shown.every((tab) => tab.mode === 'full')).toBe(true)
    const result = layout(Array(12).fill(200), 560, 0)
    const each = Math.min(...widths(result))
    expect(result.shown.every((tab) => tab.width - each <= 1 && tab.mode === 'icon')).toBe(true)
    expect(result.hidden).toEqual([])
  })
})

describe('a narrow tab draws its insets in', () => {
  it('not at all while the tab has its own width or a name that still reads', () => {
    expect(tabTightness(240, 240)).toBe(0)
    expect(tabTightness(TAB_COMFORT_WIDTH, 240)).toBe(0)
    // a short name at its own width is roomy, however narrow that is
    expect(tabTightness(80, 80)).toBe(0)
  })

  it('all the way at two characters, and evenly on the way there', () => {
    expect(tabTightness(TAB_TWO_CHAR_WIDTH, 240)).toBe(1)
    expect(tabTightness(40, 240)).toBe(1)
    let last = 0
    for (let width = TAB_COMFORT_WIDTH; width >= TAB_TWO_CHAR_WIDTH; width--) {
      const tight = tabTightness(width, 240)
      expect(tight).toBeGreaterThanOrEqual(last)
      // no step the eye could catch: under a tenth of the way per pixel
      expect(tight - last).toBeLessThan(0.1)
      last = tight
    }
    expect(tabTightness(70, 80)).toBeGreaterThan(0)
    expect(tabTightness(TAB_TWO_CHAR_WIDTH, 80)).toBe(1)
  })

  it('so the name keeps growing with the tab, never the other way', () => {
    let last = -1
    for (let width = TAB_MIN_TEXT_WIDTH; width <= TAB_MAX_WIDTH; width++) {
      const room = tabNameRoom(width, false, tabTightness(width, 240))
      expect(room).toBeGreaterThan(last)
      last = room
    }
    expect(tabNameRoom(TAB_TWO_CHAR_WIDTH, false, 1)).toBe(TAB_TWO_CHAR_WIDTH - TAB_TIGHT_CHROME)
  })

  it('the layout reports it for background tabs only', () => {
    const result = layout([240, 240, 240, 240, 240, 240], 465, 1)
    expect(result.shown[0]!.tight).toBe(0)
    expect(result.shown.slice(1).every((tab) => tab.tight === 1)).toBe(true)
    expect(layout([120, 240, 150], 1000).shown.every((tab) => tab.tight === 0)).toBe(true)
  })
})

describe('fitTabName — a name is cut at a whole character', () => {
  // the strip's 13px type, near enough: full-width characters 13, emoji 17, the rest 7
  const measure = (text: string): number =>
    Array.from(new Intl.Segmenter(undefined, { granularity: 'grapheme' }).segment(text)).reduce(
      (total, { segment }) =>
        total +
        (/\p{Extended_Pictographic}/u.test(segment)
          ? 17
          : /[\u2e80-\uffef]/.test(segment)
            ? 13
            : 7),
      0,
    )
  // CJK names are written as \u escapes: one escape is one full-width character

  it('leaves a name that fits alone', () => {
    expect(fitTabName('\u5468\u62a5.docx', 200, measure)).toBe('\u5468\u62a5.docx')
  })

  it('keeps two Chinese characters in two characters of room, and about four letters', () => {
    expect(fitTabName('\u5468\u62a5\u6c47\u603b.docx', TAB_TWO_CHARS, measure)).toBe('\u5468\u62a5')
    expect(fitTabName('Annual Budget.xlsx', TAB_TWO_CHARS + 1, measure)).toBe('Annu')
    expect(fitTabName('README.md', TAB_TWO_CHARS, measure)).toBe('REA')
  })

  it('keeps one whole character in one character of room', () => {
    expect(fitTabName('\u5468\u62a5\u6c47\u603b.docx', TAB_ONE_CHAR, measure)).toBe('\u5468')
    expect(fitTabName('Notes.docx', TAB_ONE_CHAR, measure)).toBe('No')
  })

  it('has nothing to show when not even the first character fits', () => {
    expect(fitTabName('\u5468\u62a5\u6c47\u603b.docx', 12, measure)).toBe('')
    // an emoji is wider than a character of room: the tab shows its icon alone
    expect(fitTabName('🎉 \u53d1\u5e03\u4f1a.pptx', TAB_ONE_CHAR, measure)).toBe('')
  })

  it('never cuts through an emoji or a character with marks', () => {
    // a family is seven code points and one character
    expect(fitTabName('👨‍👩‍👧 \u76f8\u518c.md', 20, measure)).toBe('👨‍👩‍👧')
    expect(fitTabName('é́tude.docx', 10, measure)).toBe('é́')
  })

  it('drops the space a cut leaves at the end', () => {
    expect(fitTabName('Q4 Product Roadmap.docx', 21, measure)).toBe('Q4')
    expect(fitTabName('2026 \u5e74\u7b2c\u56db\u5b63\u5ea6\u89c4\u5212.docx', 36, measure)).toBe(
      '2026',
    )
  })

  it('always answers with a whole start of the name that fits', () => {
    const names = [
      'Annual Budget Forecast FY2027.xlsx',
      '2026 \u5e74\u7b2c\u56db\u5b63\u5ea6\u4ea7\u54c1\u89c4\u5212\uff08\u7ec8\u7a3f\uff09.docx',
      '👨‍👩‍👧 \u76f8\u518c.md',
    ]
    for (const name of names)
      for (let room = 0; room <= 300; room += 3) {
        const cut = fitTabName(name, room, measure)
        expect(name.startsWith(cut)).toBe(true)
        if (cut !== name) expect(measure(cut)).toBeLessThanOrEqual(room)
      }
  })

  it('drops the extension first, and whole: never "budget.xls" for "budget.xlsx"', () => {
    expect(fitTabName('\u9884\u7b97\u8868.xlsx', 45, measure)).toBe('\u9884\u7b97\u8868')
    expect(fitTabName('README.md', 45, measure)).toBe('README')
    expect(fitTabName('\u53d1\u5e03\u4f1a.pptx', 60, measure)).toBe('\u53d1\u5e03\u4f1a')
    // only the last extension is one; a dot at the start is not
    expect(fitTabName('archive.tar.gz', 80, measure)).toBe('archive.tar')
    expect(fitTabName('.gitignore-backup-of-the-old-settings', 49, measure)).toBe('.gitign')
    // nor is something too long, or with a space, an extension
    expect(fitTabName('v2. final draft of the report', 28, measure)).toBe('v2')
  })

  it('leaves no dot, dash or open bracket dangling where it cuts', () => {
    expect(fitTabName('Report - final.docx', 58, measure)).toBe('Report')
    expect(fitTabName('\u7eaa\u8981\uff08\u7ec8\u7a3f\uff09.docx', 40, measure)).toBe(
      '\u7eaa\u8981',
    )
    expect(fitTabName('a.b.c.d.e.f.g.h.docx', 31, measure)).toBe('a.b')
  })

  it('ends a cut name in "…" only when asked to, and only where a character still fits before it', () => {
    expect(
      fitTabName(
        '2026 \u5e74\u7b2c\u56db\u5b63\u5ea6\u4ea7\u54c1\u89c4\u5212.docx',
        70,
        measure,
        true,
      ),
    ).toBe('2026 \u5e74\u7b2c…')
    expect(
      fitTabName('2026 \u5e74\u7b2c\u56db\u5b63\u5ea6\u4ea7\u54c1\u89c4\u5212.docx', 70, measure),
    ).toBe('2026 \u5e74\u7b2c')
    // the whole name without its extension needs no mark
    expect(fitTabName('\u9884\u7b97\u8868.xlsx', 45, measure, true)).toBe('\u9884\u7b97\u8868')
    // one character of room: the character, not the mark
    expect(fitTabName('\u5468\u62a5\u6c47\u603b.docx', 14, measure, true)).toBe('\u5468')
    expect(TAB_ELLIPSIS_ROOM).toBe(5 * 13)
  })
})

describe('layoutTabStrip — a tab being renamed', () => {
  const renaming = (naturals: number[], active: number, renamed: string, available: number) =>
    layoutTabStrip({
      available,
      homeFull: HOME_FULL,
      homeIcon: HOME_ICON,
      tabs: tabs(naturals, active).map((tab) => ({ ...tab, wide: tab.id === renamed })),
    })

  it('holds its full width while the current tab is at its floor, so the box has room', () => {
    // 860 - 36 - 36 = 788: the renamed tab 240, the current one 116, ten icons share 432
    const result = renaming(Array(12).fill(240), 4, 't9', 860)
    expect(result.shown[8]!.width).toBe(TAB_MAX_WIDTH)
    expect(result.shown[8]!.mode).toBe('full')
    expect(result.shown[3]!.width).toBe(TAB_ACTIVE_FLOOR)
    expect(result.shown[0]!.mode).toBe('icon')
    expect(result.hidden).toEqual([])
  })

  it('holds its full width on a strip collapsed into the list — a rename switches to its tab first', () => {
    // the strip with the least room: the box still gets its 240
    for (const available of [469, 320, 300]) {
      const result = renaming(Array(25).fill(240), 20, 't20', available)
      const renamed = result.shown.find((tab) => tab.id === 't20')!
      expect(renamed.width).toBe(TAB_MAX_WIDTH)
      expect(renamed.mode).toBe('full')
    }
  })

  it('holds its full width when it is the current tab too', () => {
    const result = renaming(Array(12).fill(240), 4, 't4', 800)
    expect(result.shown[3]!.width).toBe(TAB_MAX_WIDTH)
  })

  it('in the background with no room even for icons, it is an icon like the rest', () => {
    // the strip then closes the box: see TabBar
    const result = renaming(Array(25).fill(240), 2, 't5', 469)
    expect(result.shown[4]!.mode).toBe('icon')
  })
})

describe('layoutTabStrip — the close button', () => {
  it('is offered on hover only where the icon, one character with "…" and the button all fit', () => {
    // 420 - 36 - 12 - 144 = 228 → 76 each: a name, but no room for the button beside it
    const result = layout([240, 240, 240, 240], 420, 1)
    expect(result.shown.slice(1).every((tab) => tab.mode === 'full' && !tab.closeOnHover)).toBe(
      true,
    )
    const roomy = layout([240, 240, 240, 240], 700, 1)
    expect(roomy.shown[1]!.width).toBeGreaterThanOrEqual(TAB_CLOSE_MIN_WIDTH)
    expect(roomy.shown[1]!.closeOnHover).toBe(true)
    // with the button over its end, the name box still holds a character and the "…"
    const least = TAB_CLOSE_MIN_WIDTH
    expect(tabNameRoom(least, false, tabTightness(least, 240)) - 23.5).toBeGreaterThanOrEqual(26)
  })

  it('is not a hover matter for the current tab, which always shows it', () => {
    expect(layout([240, 240], 2000, 1).shown[0]!.closeOnHover).toBe(false)
  })
})

describe('layoutTabStrip — collapsing into the tab list', () => {
  const many = Array(25).fill(200) as number[]
  const leading = (count: number) => Array.from({ length: count }, (_, i) => `t${i + 1}`)

  it('keeps the leading tabs and reports the rest, in strip order', () => {
    // 469 - 36 = 433: the current tab at 116 plus eight icons (8 × 36 + 9 gaps = 315)
    const result = layout(many, 469, 2)
    expect(ids(result)).toEqual(leading(9))
    expect(result.hidden).toEqual(Array.from({ length: 16 }, (_, i) => `t${i + 10}`))
    expect(result.lastPlaceId).toBeNull()
    expect(result.shown[1]!.width).toBe(TAB_ACTIVE_FLOOR)
  })

  it('puts a tab picked from the list in the last place and moves no other tab', () => {
    const before = layout(many, 469, 2)
    const after = layout(many, 469, 20)
    expect(ids(after)).toEqual([...leading(8), 't20'])
    expect(ids(after).slice(0, 8)).toEqual(ids(before).slice(0, 8))
    expect(after.lastPlaceId).toBe('t20')
    expect(after.hidden).toContain('t9')
    expect(after.hidden).not.toContain('t20')
    expect(after.hidden).toHaveLength(16)
  })

  it('leaves that tab in the last place when a visible tab becomes current', () => {
    const result = layout(many, 469, 3, 't20')
    expect(ids(result)).toEqual([...leading(8), 't20'])
    expect(result.lastPlaceId).toBe('t20')
  })

  it('replaces it when another collapsed tab is picked', () => {
    const result = layout(many, 469, 15, 't20')
    expect(ids(result)).toEqual([...leading(8), 't15'])
    expect(result.lastPlaceId).toBe('t15')
    expect(result.hidden).toContain('t20')
  })

  it('gives the place back when the tab whose place it is becomes current', () => {
    // t9 owns the ninth place; it is current, so it must be on the strip
    const result = layout(many, 469, 9, 't20')
    expect(ids(result)).toEqual(leading(9))
    expect(result.lastPlaceId).toBeNull()
  })

  it('forgets a last-place tab that fits in its own place again', () => {
    const result = layout(many, 2000, 3, 't20')
    expect(result.hidden).toEqual([])
    expect(result.lastPlaceId).toBeNull()
    expect(ids(result)[19]).toBe('t20')
  })

  it('always keeps the current tab on the strip, however little room there is', () => {
    for (let available = 60; available <= 1200; available += 13) {
      for (const active of [1, 13, 25]) {
        const result = layout(many, available, active)
        expect(ids(result)).toContain(`t${active}`)
        expect(result.shown.length + result.hidden.length).toBe(25)
      }
    }
  })

  it('shows more tabs with Home current, since no tab needs the wide place', () => {
    expect(layout(many, 469, 0).shown.length).toBeGreaterThan(layout(many, 469, 2).shown.length)
  })

  it('keeps every tab it can as an icon, and collapses only the ones that do not fit as one', () => {
    // 25 tabs in a 1100px window: 874 - 36 = 838 for the current tab and the icons
    const result = layout(many, 874, 15)
    expect(result.shown.filter((tab) => tab.mode === 'icon').length).toBe(result.shown.length - 1)
    expect(result.hidden.length).toBeGreaterThan(0)
    // one more icon would not have fitted beside the current tab
    expect(result.used + TAB_GAP + TAB_ICON_WIDTH).toBeGreaterThan(874)
  })
})

describe('layoutTabStrip — squeezed', () => {
  it('fills the room to the pixel while names are being cut, so "+" does not wander', () => {
    for (let available = 500; available <= 1500; available += 7) {
      const result = layout(Array(12).fill(200), available, 3)
      if (result.squeezed && result.shown.every((tab) => tab.mode === 'full'))
        expect(available - result.used).toBeLessThan(1)
    }
  })

  it('is off while every tab has the width of its name, and on from the first cut', () => {
    expect(layout([120, 240, 150], 1000).squeezed).toBe(false)
    // Home without its label is not a cut tab
    expect(layout([120, 240, 150], 600).squeezed).toBe(false)
    expect(layout([120, 240, 100, 240], 500).squeezed).toBe(true)
    expect(layout(Array(25).fill(200), 469, 2).squeezed).toBe(true)
  })

  it('fills the room to the pixel once tabs are icons, so "+" does not wander', () => {
    let checked = 0
    for (let available = 700; available <= 1500; available += 7) {
      const result = layout(Array(25).fill(200), available, 3)
      const icons = result.shown.filter((tab) => tab.mode === 'icon')
      if (icons.length === 0 || result.hidden.length > 0) continue
      checked++
      // an icon at its widest cannot take the spare pixels without becoming a
      // name: there the blank is under a pixel a tab, everywhere else nothing
      const widest = icons.every((tab) => tab.width === TAB_MIN_TEXT_WIDTH - 1)
      expect(available - result.used).toBeLessThan(widest ? icons.length : 1)
    }
    expect(checked).toBeGreaterThan(10)
  })
})

describe('layoutTabStrip — the strip never overflows', () => {
  it('uses no more than the room it has, at any width, so "+" and the drag blank stay', () => {
    const naturals = [130, 240, 110, 240, 240, 95, 180, 240, 240, 150, 240, 120, 240, 100, 240]
    for (let available = 200; available <= 3000; available += 11) {
      for (const active of [0, 1, 8, 15]) {
        const result = layout(naturals, available, active)
        expect(result.used).toBeLessThanOrEqual(available)
        expect(result.used).toBe(
          result.homeWidth +
            result.shown.reduce((total, tab) => total + tab.width, 0) +
            result.shown.length * TAB_GAP,
        )
      }
    }
  })

  it('never collapses a tab that would fit: fewer are hidden as the room grows', () => {
    const naturals = Array(25).fill(180) as number[]
    let hidden = Infinity
    for (let available = 200; available <= 3000; available += 9) {
      const count = layout(naturals, available, 1).hidden.length
      expect(count).toBeLessThanOrEqual(hidden)
      hidden = count
    }
    expect(hidden).toBe(0)
  })
})

describe('stripIndexForSlot', () => {
  it('is the slot itself while every drawn tab is in its own place', () => {
    expect(stripIndexForSlot(3, 9, false)).toBe(3)
    expect(stripIndexForSlot(9, 9, false)).toBe(9)
  })

  it('lands ahead of the collapsed tabs when the last place holds a picked tab', () => {
    // Home + seven tabs in place + the picked one: slots 8 and 9 both mean index 8
    expect(stripIndexForSlot(8, 9, true)).toBe(8)
    expect(stripIndexForSlot(9, 9, true)).toBe(8)
    expect(stripIndexForSlot(2, 9, true)).toBe(2)
  })
})

describe('holdAfterClose — the strip holds still after a close with the mouse', () => {
  /** x of every drawn tab's right edge, Home first (the close button sits at a tab's right end) */
  const rightEdges = (held: StripLayout): Map<string, number> => {
    const edges = new Map<string, number>()
    let x = held.homeWidth + TAB_GAP
    for (const tab of held.shown) {
      edges.set(tab.id, x + tab.width)
      x += tab.width + TAB_GAP
    }
    return edges
  }
  /** the tabs left once `closed` is gone, `active` (an id, or null for Home) being current */
  const without = (
    naturals: readonly number[],
    closed: string,
    active: string | null,
  ): StripTab[] =>
    naturals
      .map((natural, i) => ({ id: `t${i + 1}`, natural, active: `t${i + 1}` === active }))
      .filter((tab) => tab.id !== closed)

  const six = [240, 240, 240, 240, 240, 240]

  it('slides the next tab into the closed one’s place, its × where the last one was', () => {
    // [200, 96, 96, 96, 96, 96] with t1 current; the pointer is on t3's ×
    const before = layout(six, 734, 1)
    const held = holdAfterClose(before, 't3', true, false, without(six, 't3', 't1'))!
    expect(ids(held)).toEqual(['t1', 't2', 't4', 't5', 't6'])
    expect(rightEdges(held).get('t4')).toBe(rightEdges(before).get('t3'))
    // nothing to the left moved, nothing was re-measured
    expect(widths(held)).toEqual([200, 96, 96, 96, 96])
    expect(held.shown[2]!.closeOnHover).toBe(true)
    // five in a row: each next × is under the same spot
    let strip = held
    let left = without(six, 't3', 't1')
    for (const next of ['t4', 't5']) {
      left = left.filter((tab) => tab.id !== next)
      const again = holdAfterClose(strip, next, true, false, left)!
      const follower = again.shown[2]!.id
      expect(rightEdges(again).get(follower)).toBe(rightEdges(before).get('t3'))
      strip = again
    }
  })

  it('gives the tab that slides in the closed tab’s width when they differ', () => {
    // [120, 116, 100, 116] with t1 current: t3 has a short name
    const naturals = [120, 240, 100, 240]
    const before = layout(naturals, 500)
    const held = holdAfterClose(before, 't2', true, false, without(naturals, 't2', 't1'))!
    expect(widths(held)).toEqual([120, 116, 116])
    expect(rightEdges(held).get('t3')).toBe(rightEdges(before).get('t2'))
    // and narrower, when the closed one was: its × still lands in place
    const narrower = holdAfterClose(before, 't3', true, false, without(naturals, 't3', 't1'))!
    expect(widths(narrower)).toEqual([120, 116, 100])
    expect(narrower.shown[2]!.closeOnHover).toBe(true)
  })

  it('after a middle click only makes sure a tab is under the pointer: no tab is narrowed', () => {
    const naturals = [120, 240, 100, 240]
    const before = layout(naturals, 500)
    const held = holdAfterClose(before, 't3', false, false, without(naturals, 't3', 't1'))!
    expect(widths(held)).toEqual([120, 116, 116])
    // the current tab that slides under a middle click on an icon stays whole
    const icons = layout(Array(12).fill(200), 640, 5)
    const after = holdAfterClose(
      icons,
      't4',
      false,
      false,
      without(Array(12).fill(200), 't4', 't5'),
    )!
    expect(after.shown.find((tab) => tab.id === 't5')!.width).toBe(TAB_ACTIVE_FLOOR)
  })

  it('closing the current tab: the tab on its left takes over, grown to the same right edge', () => {
    // [96, 96, 200, 96, 96, 96] with t3 current; the shell makes t2 current
    const before = layout(six, 734, 3)
    expect(widths(before)).toEqual([96, 96, 200, 96, 96, 96])
    const held = holdAfterClose(before, 't3', true, true, without(six, 't3', 't2'))!
    expect(rightEdges(held).get('t2')).toBe(rightEdges(before).get('t3'))
    expect(held.shown[1]!.width).toBe(96 + TAB_GAP + 200)
    // no other tab moved
    for (const id of ['t1', 't4', 't5', 't6'])
      expect(rightEdges(held).get(id)).toBe(rightEdges(before).get(id))
    // five in a row from the right-hand end of a full strip
    let strip = before
    let left = [...six.keys()].map((i) => `t${i + 1}`)
    for (const closing of ['t3', 't2']) {
      left = left.filter((id) => id !== closing)
      const current = `t${Number(closing.slice(1)) - 1}`
      const tabsNow = left.map((id) => ({ id, natural: 240, active: id === current }))
      const again = holdAfterClose(strip, closing, true, true, tabsNow)!
      expect(rightEdges(again).get(current)).toBe(rightEdges(before).get('t3'))
      strip = again
    }
  })

  it('closing the first tab while current: Home takes over and the next tab slides in', () => {
    const before = layout(six, 734, 1)
    const held = holdAfterClose(before, 't1', true, true, without(six, 't1', null))!
    expect(rightEdges(held).get('t2')).toBe(rightEdges(before).get('t1'))
    expect(held.shown[0]!.closeOnHover).toBe(true)
  })

  it('keeps the collapsed tabs collapsed and the room it took as it was', () => {
    const many = Array(25).fill(200) as number[]
    const before = layout(many, 469, 2)
    const held = holdAfterClose(before, 't2', true, true, without(many, 't2', 't1'))!
    expect(held.hidden).toEqual(before.hidden)
    expect(held.homeCollapsed).toBe(before.homeCollapsed)
    expect(held.squeezed).toBe(true)
    expect(held.used).toBeLessThanOrEqual(before.used)
    expect(held.shown.length + held.hidden.length).toBe(24)
  })

  it('has nothing to hold when the last tab on the strip was closed', () => {
    // the strip re-fills to the same right edge by itself
    const before = layout(six, 734, 1)
    expect(holdAfterClose(before, 't6', true, false, without(six, 't6', 't1'))).toBeNull()
    const refilled = layout([240, 240, 240, 240, 240], 734, 1)
    expect(refilled.used).toBe(before.used)
  })

  it('lets go when the tabs changed in any other way', () => {
    const before = layout(six, 734, 3)
    // a tab was opened meanwhile
    expect(
      holdAfterClose(before, 't4', true, false, [
        ...without(six, 't4', 't3'),
        { id: 't7', natural: 240, active: false },
      ]),
    ).toBeNull()
    // two are gone
    expect(holdAfterClose(before, 't4', true, false, without(six, 't4', 't3').slice(1))).toBeNull()
    // the shell made some other tab current than the one on the left
    expect(holdAfterClose(before, 't3', true, true, without(six, 't3', 't6'))).toBeNull()
    // the closed tab was not on the strip
    expect(holdAfterClose(before, 't9', true, false, without(six, 't9', 't3'))).toBeNull()
  })
})
