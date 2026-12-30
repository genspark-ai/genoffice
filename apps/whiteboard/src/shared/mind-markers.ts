/**
 * The markers a topic of a mind map can carry, by the names XMind gives them, in the groups
 * they are picked from. A topic carries one of a group at most.
 */
const TINTS = ['red', 'orange', 'yellow', 'green', 'blue', 'dark-blue', 'purple', 'gray'] as const
export const MARKER_GROUPS = [
  ['priority', Array.from({ length: 9 }, (_, index) => `priority-${index + 1}`)],
  [
    'task',
    ['start', 'oct', 'quarter', '3oct', 'half', '5oct', '3quar', '7oct', 'done'].map(
      (step) => `task-${step}`,
    ),
  ],
  ['flag', TINTS.map((tint) => `flag-${tint}`)],
  ['star', TINTS.map((tint) => `star-${tint}`)],
  ['people', TINTS.map((tint) => `people-${tint}`)],
  [
    'smiley',
    ['smile', 'laugh', 'angry', 'cry', 'surprise', 'boring', 'embarrass'].map(
      (face) => `smiley-${face}`,
    ),
  ],
  [
    'arrow',
    [
      'up',
      'up-right',
      'right',
      'down-right',
      'down',
      'down-left',
      'left',
      'up-left',
      'refresh',
    ].map((way) => `arrow-${way}`),
  ],
  [
    'symbol',
    ['plus', 'minus', 'question', 'exclam', 'info', 'wrong', 'right', 'attention'].map(
      (sign) => `symbol-${sign}`,
    ),
  ],
] as const satisfies readonly (readonly [string, readonly string[]])[]
export type MarkerGroup = (typeof MARKER_GROUPS)[number][0]

/** The side of the square a marker is drawn in, and the room between two of them. */
export const MARK = 18
export const MARK_GAP = 3
/** How wide the markers of a topic stand before its words. */
export const marksWidth = (count: number): number =>
  count ? count * MARK + (count - 1) * MARK_GAP + 5 : 0

export const MAX_MARKS = 20
export const MAX_LABELS = 20
export const MAX_LABEL = 100
/** A name a marker can go by: one of XMind's, or an icon of FreeMind or Freeplane. */
export const MARKER_NAME = /^[\w-]{1,60}$/

/** The group a marker is one of; a marker of no group is a group of its own. */
export const markerGroup = (name: string): string =>
  MARKER_GROUPS.find(([, names]) => (names as readonly string[]).includes(name))?.[0] ??
  /^(?:priority|task|flag|star|people|smiley|arrow|symbol|month|week)-/.exec(name)?.[0] ??
  name

// the icons of FreeMind and Freeplane that are markers of XMind under another name
const SAME: [RegExp, (found: RegExpExecArray) => string][] = [
  [/^full-(\d)$/, (found) => `priority-${found[1]}`],
  [/^(?:button_ok|checked)$/, () => 'task-done'],
  [/^unchecked$/, () => 'task-start'],
  [/^button_cancel$/, () => 'symbol-wrong'],
  [/^help$/, () => 'symbol-question'],
  [/^yes$/, () => 'symbol-exclam'],
  [/^info$/, () => 'symbol-info'],
  [/^messagebox_warning$/, () => 'symbol-attention'],
  [/^up$/, () => 'arrow-up'],
  [/^down$/, () => 'arrow-down'],
  [/^(?:forward|go)$/, () => 'arrow-right'],
  [/^back$/, () => 'arrow-left'],
  [/^ksmiletris$/, () => 'smiley-smile'],
  [/^smily_bad$/, () => 'smiley-cry'],
]
/** A marker by the name XMind has for it, where it has one. */
export function markerName(name: string): string {
  for (const [like, named] of SAME) {
    const found = like.exec(name)
    if (found) return named(found)
  }
  return name
}

/**
 * The topic's markers with one more, or without it when the topic carries it: it takes the
 * place of another of its group.
 */
export function withMarker(marks: readonly string[] | undefined, name: string): string[] {
  const had = marks ?? []
  if (had.includes(name)) return had.filter((mark) => mark !== name)
  const group = markerGroup(name)
  const at = had.findIndex((mark) => markerGroup(mark) === group)
  const next = at < 0 ? [...had, name] : had.map((mark, index) => (index === at ? name : mark))
  return next.slice(0, MAX_MARKS)
}

/** Labels as they are typed in one line, apart by commas. */
export const labelsOf = (typed: string): string[] =>
  [
    ...new Set(
      typed
        .split(/[,\uFF0C\u3001;\uFF1B\n]/)
        .map((label) => label.replace(/\s+/g, ' ').trim().slice(0, MAX_LABEL))
        .filter(Boolean),
    ),
  ].slice(0, MAX_LABELS)

const KEYCAP = '\uFE0F\u20E3'
const SIGNS: [RegExp, string][] = [
  [/^task-done$/, '\u2705'],
  [/^task-start$/, '\u2B1C'],
  [/^task-/, '\u25D1'],
  [/^flag/, '\u{1F6A9}'],
  [/^(?:star|bookmark)/, '\u2B50'],
  [/^(?:people|male|female)/, '\u{1F464}'],
  [/^(?:group|family)/, '\u{1F465}'],
  [/^tag-/, '\u{1F516}'],
  [/^smiley-(?:smile|laugh)/, '\u{1F642}'],
  [/^smiley-/, '\u{1F641}'],
  [/^arrow-up-right/, '\u2197\uFE0F'],
  [/^arrow-down-right/, '\u2198\uFE0F'],
  [/^arrow-down-left/, '\u2199\uFE0F'],
  [/^arrow-up-left/, '\u2196\uFE0F'],
  [/^arrow-up$/, '\u2B06\uFE0F'],
  [/^arrow-down$/, '\u2B07\uFE0F'],
  [/^arrow-right$/, '\u27A1\uFE0F'],
  [/^arrow-left$/, '\u2B05\uFE0F'],
  [/^arrow-refresh/, '\u{1F504}'],
  [/^symbol-plus/, '\u2795'],
  [/^symbol-minus/, '\u2796'],
  [/^symbol-question/, '\u2753'],
  [/^symbol-exclam/, '\u2757'],
  [/^symbol-info/, '\u2139\uFE0F'],
  [/^symbol-wrong/, '\u274C'],
  [/^symbol-right/, '\u2714\uFE0F'],
  [/^symbol-attention/, '\u26A0\uFE0F'],
  [/^(?:stop|closed)/, '\u{1F6D1}'],
  [/^(?:month-|week-|calendar)/, '\u{1F4C5}'],
  [/^clock/, '\u{1F552}'],
  [/^idea/, '\u{1F4A1}'],
  [/^c_symbol_heart/, '\u2764\uFE0F'],
  [/^c_symbol_like/, '\u{1F44D}'],
  [/^c_symbol_dislike/, '\u{1F44E}'],
  [/^(?:c_symbol_pen|pencil)/, '\u270F\uFE0F'],
  [/^c_symbol_telephone/, '\u{1F4DE}'],
  [/^c_symbol_music/, '\u{1F3B5}'],
  [/^(?:mail|kmail)/i, '\u2709\uFE0F'],
  [/^attach/, '\u{1F4CE}'],
  [/^list/, '\u{1F4CB}'],
  [/^folder/, '\u{1F4C1}'],
  [/^password/, '\u{1F511}'],
  [/^bell/, '\u{1F514}'],
  [/^launch/, '\u{1F680}'],
  [/^xmag/, '\u{1F50D}'],
]
/** A marker as a sign that stands in a line of words; nothing for one with no such sign. */
export function markerSign(name: string): string {
  const rank = /^priority-(\d)$/.exec(name)
  if (rank) return rank[1] + KEYCAP
  return SIGNS.find(([like]) => like.test(name))?.[1] ?? ''
}

/**
 * The words of a topic as they read where its markers and labels cannot be drawn: the signs
 * of its markers before them, its labels on a line of their own.
 */
export function markedWords(
  text: string,
  marks: readonly string[] | undefined,
  labels: readonly string[] | undefined,
): string {
  const signs = (marks ?? []).map(markerSign).join('')
  return (
    (signs && text.trim() ? `${signs} ` : signs) +
    text +
    (labels?.length ? `\n\u{1F3F7} ${labels.join(' \u00B7 ')}` : '')
  )
}
