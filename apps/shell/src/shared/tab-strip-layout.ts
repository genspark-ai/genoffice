/**
 * How wide every tab in the strip is, and which tabs do not fit at all.
 *
 * The strip never scrolls. As room runs out it gives ground in a fixed order,
 * each step complete before the next begins:
 *
 *   1. Home drops its "GenOffice" label and keeps the icon.
 *   2. Long names shorten first: background tabs are levelled down to a common
 *      cap, so a short name stays whole while a long one is cut to its size.
 *      Then they all narrow together, as far as a name that still reads.
 *   3. The current tab gives up the tail of its own name, down to about six
 *      characters beside its icon and close button.
 *   4. Background tabs go on narrowing together, to two whole characters. On
 *      the way they draw their insets in, so the room goes to the name.
 *   5. The current tab gives a little more, to about three characters.
 *   6. Background tabs narrow to one whole character, then to their icon
 *      alone — centered, never a clipped glyph — and only what does not fit
 *      as an icon is collapsed into the tab list. The strip keeps the leading
 *      tabs, and a tab picked from the list takes the last place.
 *
 * A name is always cut at a whole character (`fitTabName`), never through one,
 * and its extension is dropped whole before anything else is.
 *
 * Pure numbers in, pure numbers out: the renderer measures the names and
 * applies the widths, and the rules are unit-tested without a DOM.
 */

/** space between neighbouring tabs (tabbar.css `.tab-strip { gap }`) */
export const TAB_GAP = 3
/** no tab grows past this, however long its name */
export const TAB_MAX_WIDTH = 240
/** inset + icon + gap ahead of the name, and the inset after it, in a background tab with room */
export const TAB_TEXT_CHROME = 38
/** the same once the tab has drawn its insets in: 6px either side and 4px after the icon */
export const TAB_TIGHT_CHROME = 32
/** the roomy chrome plus the close button and its gap: what a tab needs around its whole name */
export const TAB_NATURAL_CHROME = 61.5
/** one whole full-width character at the strip's 13px, with a pixel to spare */
export const TAB_ONE_CHAR = 14
/** two of them */
export const TAB_TWO_CHARS = 27
/** narrowest tab that still shows a name — one whole character; below it the tab is its icon alone */
export const TAB_MIN_TEXT_WIDTH = TAB_TIGHT_CHROME + TAB_ONE_CHAR
/** a background tab with its icon and two whole characters, insets drawn in */
export const TAB_TWO_CHAR_WIDTH = TAB_TIGHT_CHROME + TAB_TWO_CHARS
/**
 * A background name that still reads: about four characters. Background tabs
 * narrow this far before the current tab gives up any of its own name, and
 * only go below once the current tab is down to about six.
 */
export const TAB_COMFORT_WIDTH = 96
/** an icon-only tab: the 16px icon with 10px either side */
export const TAB_ICON_WIDTH = 36
/** the current tab with about six characters: it holds this while the others still have more than two */
export const TAB_ACTIVE_MIN_WIDTH = 144
/** the current tab never goes below this: icon, about three characters, close button */
export const TAB_ACTIVE_FLOOR = 116
/** narrowest background tab that offers its close button on hover: icon, one whole character and "…", the button */
export const TAB_CLOSE_MIN_WIDTH = 88
/** a cut background name ends in "…" only where the name has at least this much room (four characters and the mark) */
export const TAB_ELLIPSIS_ROOM = 65
/** the "+" button after the last tab: its gap, its 1px margin and its 28px */
export const TAB_NEW_BUTTON_SPACE = TAB_GAP + 1 + 28

export interface StripTab {
  id: string
  /** width that shows the whole name with the close button beside it */
  natural: number
  active: boolean
  /** being renamed: holds its full width, so the box has room to type in */
  wide?: boolean
}

export interface StripInput {
  /** room for Home, the document tabs and the gaps between them ("+" already taken out) */
  available: number
  /** Home with its label, and as the icon alone */
  homeFull: number
  homeIcon: number
  /** document tabs in strip order (Home is not one of them) */
  tabs: readonly StripTab[]
  /** the tab that took the last place when it was last picked from the list */
  lastPlaceId?: string | null
}

export interface ShownTab {
  id: string
  width: number
  /** `icon`: no room for one whole character, so the icon stands alone */
  mode: 'full' | 'icon'
  /** a background tab wide enough to offer its close button on hover */
  closeOnHover: boolean
  /** how far a background tab has drawn its insets in: 0 roomy, 1 fully (tabbar.css `--tab-tight`) */
  tight: number
  /** width of the name box, 0 for an icon */
  nameRoom: number
}

export interface StripLayout {
  /** Home shows its icon alone */
  homeCollapsed: boolean
  homeWidth: number
  /** the document tabs on the strip, in the order they are drawn */
  shown: ShownTab[]
  /** ids collapsed into the tab list, in strip order */
  hidden: string[]
  /**
   * The tab drawn in the last place although it belongs further along — the
   * one picked from the list. Null while every shown tab is in its own place.
   */
  lastPlaceId: string | null
  /** width Home, the shown tabs and their gaps take up */
  used: number
  /** some tab is narrower than its name: the strip has no blank of its own left */
  squeezed: boolean
}

const sum = (values: readonly number[]): number => values.reduce((total, v) => total + v, 0)

const clampNatural = (natural: number): number =>
  Math.min(Math.max(natural, TAB_MIN_TEXT_WIDTH), TAB_MAX_WIDTH)

/**
 * The largest cap such that the widths, each cut down to it, fit in `room`.
 * Cutting to a common cap is what makes long names give way before short ones.
 */
export function levelCap(naturals: readonly number[], room: number): number {
  if (naturals.length === 0) return Infinity
  const sorted = [...naturals].sort((a, b) => a - b)
  let left = room
  for (let i = 0; i < sorted.length; i++) {
    const share = left / (sorted.length - i)
    // every remaining width is at least this one: if it fits its share, so does the cap
    if (sorted[i]! >= share) return share
    left -= sorted[i]!
  }
  return Infinity
}

/**
 * `count` equal widths that fill `room`, none above `most`: whole pixels, the
 * leftover ones going to the leading tabs so the strip ends where the room does.
 */
function evenWidths(room: number, count: number, most: number): number[] {
  if (count === 0) return []
  const each = Math.min(most, Math.floor(room / count))
  const extra = each < most ? Math.max(0, Math.floor(room - each * count)) : 0
  return Array.from({ length: count }, (_, i) => each + (i < extra ? 1 : 0))
}

/**
 * How far a background tab of this width has drawn its insets in. It starts
 * where the tab is first cut (its own width, or the comfortable one for a long
 * name) and is complete at two characters, so nothing jumps on the way.
 */
export function tabTightness(width: number, natural: number): number {
  const from = Math.min(natural, TAB_COMFORT_WIDTH)
  if (width >= from || from <= TAB_TWO_CHAR_WIDTH) return 0
  if (width <= TAB_TWO_CHAR_WIDTH) return 1
  return (from - width) / (from - TAB_TWO_CHAR_WIDTH)
}

/** width of the name box in a tab this wide (the pointer not on it) */
export function tabNameRoom(width: number, active: boolean, tight: number): number {
  const chrome = active
    ? TAB_NATURAL_CHROME
    : TAB_TEXT_CHROME - (TAB_TEXT_CHROME - TAB_TIGHT_CHROME) * tight
  return Math.max(0, width - chrome)
}

function shownTab(tab: StripTab, width: number): ShownTab {
  const lead = tab.active || tab.wide === true
  const mode = width >= TAB_MIN_TEXT_WIDTH ? 'full' : 'icon'
  const tight = lead ? 0 : tabTightness(width, tab.natural)
  return {
    id: tab.id,
    width,
    mode,
    closeOnHover: !tab.active && mode === 'full' && width >= TAB_CLOSE_MIN_WIDTH,
    tight,
    nameRoom: mode === 'full' ? tabNameRoom(width, lead, tight) : 0,
  }
}

export function layoutTabStrip(input: StripInput): StripLayout {
  const tabs = input.tabs.map((tab) => ({ ...tab, natural: clampNatural(tab.natural) }))
  const count = tabs.length
  const done = (
    homeCollapsed: boolean,
    shown: ShownTab[],
    squeezed = false,
    hidden: string[] = [],
    lastPlaceId: string | null = null,
  ): StripLayout => {
    const homeWidth = homeCollapsed ? input.homeIcon : input.homeFull
    return {
      homeCollapsed,
      homeWidth,
      shown,
      hidden,
      lastPlaceId,
      used: homeWidth + sum(shown.map((tab) => tab.width)) + shown.length * TAB_GAP,
      squeezed,
    }
  }

  // everything at its own width, Home with its label
  const naturalSum = sum(tabs.map((tab) => tab.natural))
  if (input.homeFull + naturalSum + count * TAB_GAP <= input.available)
    return done(
      false,
      tabs.map((tab) => shownTab(tab, tab.natural)),
    )

  // 1. Home gives up its label first
  const room = input.available - input.homeIcon - count * TAB_GAP
  if (naturalSum <= room)
    return done(
      true,
      tabs.map((tab) => shownTab(tab, tab.natural)),
    )

  // the current tab, and a tab being renamed, keep the room for their name;
  // the current one gives some of it up under pressure, the renamed one none
  const isLead = (tab: StripTab): boolean => tab.active || tab.wide === true
  const floorAt =
    (floor: number) =>
    (tab: StripTab): number =>
      tab.wide ? tab.natural : Math.min(tab.natural, floor)
  const comfortable = floorAt(TAB_ACTIVE_MIN_WIDTH)
  const least = floorAt(TAB_ACTIVE_FLOOR)
  const leads = tabs.filter(isLead)
  const others = tabs.filter((tab) => !isLead(tab))
  const otherNaturals = others.map((tab) => tab.natural)
  const leadNatural = sum(leads.map((tab) => tab.natural))
  const leadComfortable = sum(leads.map(comfortable))
  const leadLeast = sum(leads.map(least))

  /** the leads share `leadRoom`, none above `most(tab)`, while the others hold `held(tab)` */
  const leadsGive = (
    most: (tab: StripTab) => number,
    held: (tab: StripTab) => number,
    leadRoom: number,
  ): StripLayout => {
    const cap = levelCap(leads.map(most), leadRoom)
    return done(
      true,
      tabs.map((tab) =>
        shownTab(tab, isLead(tab) ? Math.floor(Math.min(most(tab), cap)) : held(tab)),
      ),
      true,
    )
  }
  /** the others level down to a common cap in `othersRoom` while the leads hold `held(tab)` */
  const othersGive = (
    held: (tab: StripTab) => number,
    othersRoom: number,
    atLeast: number,
  ): StripLayout | null => {
    const cap = Math.floor(levelCap(otherNaturals, othersRoom))
    if (cap < atLeast) return null
    // whole pixels: the ones left over go to the leading cut tabs, so the strip
    // ends where the room does and "+" stays put as tabs open and close
    let spare = Math.max(
      0,
      Math.floor(othersRoom - sum(otherNaturals.map((natural) => Math.min(natural, cap)))),
    )
    return done(
      true,
      tabs.map((tab) => {
        if (isLead(tab)) return shownTab(tab, held(tab))
        if (tab.natural <= cap) return shownTab(tab, tab.natural)
        const width = Math.min(tab.natural, cap + (spare > 0 ? 1 : 0))
        spare -= width - cap
        return shownTab(tab, width)
      }),
      true,
    )
  }

  // 2. background tabs level down to a common cap, as far as a name that still
  //    reads; the current tab keeps its whole name
  const levelled = othersGive((tab) => tab.natural, room - leadNatural, TAB_COMFORT_WIDTH)
  if (levelled) return levelled

  // 3. the current tab shortens to about six characters while the others hold that name
  const comfort = (tab: StripTab): number => Math.min(tab.natural, TAB_COMFORT_WIDTH)
  const othersComfort = sum(others.map(comfort))
  if (leads.length > 0 && othersComfort + leadComfortable <= room)
    return leadsGive((tab) => tab.natural, comfort, room - othersComfort)

  // 4. background tabs narrow together again, to two whole characters
  const narrowed = othersGive(comfortable, room - leadComfortable, TAB_TWO_CHAR_WIDTH)
  if (narrowed) return narrowed

  // 5. the current tab gives a little more while the others hold two characters
  const twoChars = (tab: StripTab): number => Math.min(tab.natural, TAB_TWO_CHAR_WIDTH)
  const othersTwoChars = sum(others.map(twoChars))
  if (leads.length > 0 && othersTwoChars + leadLeast <= room)
    return leadsGive(comfortable, twoChars, room - othersTwoChars)

  // 6. background tabs go on to one whole character …
  const oneChar = othersGive(least, room - leadLeast, TAB_MIN_TEXT_WIDTH)
  if (oneChar) return oneChar

  // … then to icons, still narrowing together …
  if (others.length * TAB_ICON_WIDTH + leadLeast <= room) {
    const icons = evenWidths(room - leadLeast, others.length, TAB_MIN_TEXT_WIDTH - 1)
    let next = 0
    return done(
      true,
      tabs.map((tab) => shownTab(tab, isLead(tab) ? least(tab) : icons[next++]!)),
      true,
    )
  }

  // … and what does not fit even as an icon goes to the tab list: the leading
  //    tabs stay, with the current tab
  const active = tabs.find((tab) => tab.active)
  const activeFloor = active ? least(active) : 0
  const space = input.available - input.homeIcon
  const slot = TAB_ICON_WIDTH + TAB_GAP
  const fits = active
    ? Math.floor((space - activeFloor + TAB_ICON_WIDTH) / slot)
    : Math.floor(space / slot)
  const places = Math.min(Math.max(fits, 1), count)
  const activeIndex = active ? tabs.indexOf(active) : -1
  const kept = input.lastPlaceId ? tabs.findIndex((tab) => tab.id === input.lastPlaceId) : -1
  // the current tab is always on the strip; a tab picked from the list earlier
  // keeps the last place until that would push the current one off
  const outOfPlace =
    activeIndex >= places ? activeIndex : kept >= places && activeIndex !== places - 1 ? kept : -1
  const order =
    outOfPlace >= 0 ? [...tabs.slice(0, places - 1), tabs[outOfPlace]!] : tabs.slice(0, places)
  const shownIds = new Set(order.map((tab) => tab.id))
  const shownOthers = order.filter((tab) => !tab.active)
  const activeShown = order.some((tab) => tab.active)
  const icons = evenWidths(
    space - (activeShown ? activeFloor : 0) - order.length * TAB_GAP,
    shownOthers.length,
    TAB_MIN_TEXT_WIDTH - 1,
  ).map((width) => Math.max(width, TAB_ICON_WIDTH))
  let next = 0
  return done(
    true,
    order.map((tab) => shownTab(tab, tab.active ? activeFloor : icons[next++]!)),
    true,
    tabs.filter((tab) => !shownIds.has(tab.id)).map((tab) => tab.id),
    outOfPlace >= 0 ? tabs[outOfPlace]!.id : null,
  )
}

/**
 * The strip right after a tab was closed with the mouse, held as it was so
 * that the next thing to press is under the pointer (Chrome does the same):
 * no tab is re-measured until the pointer leaves the strip.
 *
 * - A tab to the right slides into the closed tab's place. Closed with its ×,
 *   the tab that slides in takes the closed tab's width, so its own × lands
 *   where the last one was.
 * - Closing the current tab makes the tab on its left the current one (that is
 *   the shell's rule). It grows over the vacated place instead, so its × is
 *   where the closed one's was and no other tab moves.
 *
 * Null when there is nothing to hold — the last tab on the strip was closed
 * (the strip re-fills to the same edge by itself), or the tabs changed in some
 * other way than this one close.
 *
 * @param before   the layout drawn when the tab was closed
 * @param closedId the tab that was closed
 * @param byButton with the tab's × (not a middle click on the tab)
 * @param wasActive the closed tab was the current one
 * @param tabs     the document tabs now, in strip order
 */
export function holdAfterClose(
  before: StripLayout,
  closedId: string,
  byButton: boolean,
  wasActive: boolean,
  tabs: readonly StripTab[],
): StripLayout | null {
  const index = before.shown.findIndex((tab) => tab.id === closedId)
  if (index < 0) return null
  const closed = before.shown[index]!
  const now = new Map(tabs.map((tab) => [tab.id, { ...tab, natural: clampNatural(tab.natural) }]))
  const remaining = before.shown.filter((tab) => tab.id !== closedId)
  const hidden = before.hidden.filter((id) => id !== closedId)
  // only this one tab is gone: the strip and the list still name every tab
  if (remaining.length + hidden.length !== now.size) return null
  if (![...remaining.map((tab) => tab.id), ...hidden].every((id) => now.has(id))) return null

  const widths = new Map(remaining.map((tab) => [tab.id, tab.width]))
  const active = tabs.find((tab) => tab.active)
  const left = index > 0 ? before.shown[index - 1]! : undefined
  const right = before.shown[index + 1]
  if (wasActive && active) {
    // the shell made the left neighbour current: it grows over the vacated place
    if (!left || left.id !== active.id) return null
    widths.set(left.id, left.width + TAB_GAP + closed.width)
  } else {
    // the current tab is where it was (or Home took over): the right neighbour slides in
    if (active && !widths.has(active.id)) return null
    if (!right) return null
    widths.set(right.id, byButton ? closed.width : Math.max(right.width, closed.width))
  }

  const shown = remaining.map((tab) => shownTab(now.get(tab.id)!, widths.get(tab.id)!))
  return {
    homeCollapsed: before.homeCollapsed,
    homeWidth: before.homeWidth,
    shown,
    hidden,
    lastPlaceId: before.lastPlaceId === closedId ? null : before.lastPlaceId,
    used: before.homeWidth + sum(shown.map((tab) => tab.width)) + shown.length * TAB_GAP,
    squeezed: before.squeezed,
  }
}

/** an extension longer than this is part of the name, not an extension */
const EXTENSION_MAX = 10
/** what a cut should not leave dangling at the end of a name */
const DANGLING = /[\s.\-_·,，、(（[【《“"']+$/u

/** the name without its extension ("report.docx" → "report"); a leading dot is not one */
function nameStem(name: string): string {
  const dot = name.lastIndexOf('.')
  const extension = name.slice(dot + 1)
  if (dot <= 0 || extension.length > EXTENSION_MAX || /\s/.test(extension)) return name
  return name.slice(0, dot)
}

/**
 * As much of a name as fits in `room`, cut at a whole character — a letter, a
 * CJK character, an emoji with everything that belongs to it — and never
 * through one. The extension goes first and goes whole: "budget.xlsx" is
 * shown as "budget", not "budget.xls" (the icon says what kind of file it is).
 * Then the name is cut from the end, without leaving a space, a dot or an open
 * bracket dangling. '' when not even the first character fits (the tab then
 * shows its icon alone).
 *
 * @param measure  width of a piece of the name as the strip draws it
 * @param ellipsis end a name cut short of its extension with "…", where that still leaves a character
 */
export function fitTabName(
  name: string,
  room: number,
  measure: (text: string) => number,
  ellipsis = false,
): string {
  if (measure(name) <= room) return name
  const stem = nameStem(name)
  if (stem !== name && measure(stem) <= room) return stem
  const pieces = Array.from(
    new Intl.Segmenter(undefined, { granularity: 'grapheme' }).segment(stem),
    (piece) => piece.segment,
  )
  /** the longest run of whole characters from the start that fits in `limit` */
  const start = (limit: number): string => {
    let low = 0
    let high = pieces.length - 1
    while (low < high) {
      const middle = Math.ceil((low + high) / 2)
      if (measure(pieces.slice(0, middle).join('')) <= limit) low = middle
      else high = middle - 1
    }
    return pieces.slice(0, low).join('').replace(DANGLING, '')
  }
  if (ellipsis) {
    const head = start(room - measure('…'))
    if (head) return `${head}…`
  }
  return start(room)
}

/**
 * The strip index a dock or a drop at draw-order `slot` means. Draw order and
 * strip order agree for every place but the last one when it holds a tab picked
 * from the list; a drop on or after that place lands just ahead of the
 * collapsed tabs.
 *
 * @param slot       index among the drawn tabs, Home being 0
 * @param drawnCount Home plus the shown document tabs
 * @param outOfPlace the last place holds a tab picked from the list
 */
export function stripIndexForSlot(slot: number, drawnCount: number, outOfPlace: boolean): number {
  return Math.min(slot, outOfPlace ? drawnCount - 1 : drawnCount)
}
