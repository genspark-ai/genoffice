import { SearchQuery } from '@codemirror/search'
import { EditorState, RangeSetBuilder, StateEffect, StateField, type Text } from '@codemirror/state'
import { Decoration, EditorView, type DecorationSet } from '@codemirror/view'
import type { FindOptions } from '@genoffice/ui'

export interface FindRange {
  from: number
  to: number
}

export const setFindHits = StateEffect.define<{ ranges: FindRange[]; active: number }>()
export const setActiveFindHit = StateEffect.define<{
  ranges: FindRange[]
  prev: number
  active: number
}>()

const hit = Decoration.mark({ class: 'search-hit' })
const activeHit = Decoration.mark({ class: 'search-hit search-hit-active' })

function buildDecorations(ranges: FindRange[], active: number): DecorationSet {
  if (ranges.length === 0) return Decoration.none
  const builder = new RangeSetBuilder<Decoration>()
  for (let i = 0; i < ranges.length; i++) {
    const r = ranges[i]!
    builder.add(r.from, r.to, i === active ? activeHit : hit)
  }
  return builder.finish()
}

/** find hits painted by the app's own panel (CodeMirror's search panel is not used) */
export const findHighlight = StateField.define<DecorationSet>({
  create: () => Decoration.none,
  update(deco, tr) {
    deco = deco.map(tr.changes)
    for (const e of tr.effects) {
      if (e.is(setFindHits)) {
        deco = buildDecorations(e.value.ranges, e.value.active)
      } else if (e.is(setActiveFindHit)) {
        const { ranges, prev, active } = e.value
        if (prev !== active) {
          const prevRange = ranges[prev] ?? null
          const range = ranges[active] ?? null
          if (prevRange) {
            deco = deco.update({
              filterFrom: prevRange.from,
              filterTo: prevRange.to,
              filter: (from, to) => !(from === prevRange.from && to === prevRange.to),
              add: [hit.range(prevRange.from, prevRange.to)],
            })
          }
          if (range) {
            deco = deco.update({
              filterFrom: range.from,
              filterTo: range.to,
              filter: (from, to) => !(from === range.from && to === range.to),
              add: [activeHit.range(range.from, range.to)],
            })
          }
        }
      }
    }
    return deco
  },
  provide: (f) => EditorView.decorations.from(f),
})

// eslint-disable-next-line no-control-regex
const NON_ASCII_RE = /[^\x00-\x7f]/

function isAsciiWordCode(code: number): boolean {
  return (
    (code >= 65 && code <= 90) ||
    (code >= 97 && code <= 122) ||
    (code >= 48 && code <= 57) ||
    code === 95
  )
}

export function collectMatches(doc: Text, query: string, opts: FindOptions): FindRange[] {
  if (!query) return []

  // Fast line-by-line indexOf path when both query and line are ASCII (NFKD and ASCII toLowerCase
  // are exact identities on 0x00..0x7F). Any non-ASCII line falls back to CodeMirror's SearchQuery
  // so NFKD-normalized matches (e.g. cafe -> café, fi -> ﬁ) stay identical.
  if (!query.includes('\n') && !query.includes('\r') && !NON_ASCII_RE.test(query)) {
    const needle = opts.matchCase ? query : query.toLowerCase()
    const qLen = needle.length
    const checkLeft = opts.wholeWord && isAsciiWordCode(needle.charCodeAt(0))
    const checkRight = opts.wholeWord && isAsciiWordCode(needle.charCodeAt(qLen - 1))
    const out: FindRange[] = []
    let lineOffset = 0
    let fallbackQuery: SearchQuery | null = null
    let fallbackState: EditorState | null = null
    let nonAsciiStart = -1
    let nonAsciiEnd = -1

    const flushNonAscii = () => {
      if (nonAsciiStart < 0) return
      if (!fallbackQuery) {
        fallbackQuery = new SearchQuery({
          search: query,
          caseSensitive: opts.matchCase,
          wholeWord: opts.wholeWord,
          literal: true,
        })
        fallbackState = EditorState.create({ doc })
      }
      const cursor = fallbackQuery.getCursor(fallbackState!, nonAsciiStart, nonAsciiEnd)
      for (let m = cursor.next(); !m.done; m = cursor.next()) {
        out.push({ from: m.value.from, to: m.value.to })
      }
      nonAsciiStart = -1
      nonAsciiEnd = -1
    }

    const iter = doc.iterLines()
    while (!iter.next().done) {
      const line = iter.value
      // Check ASCII before line.length >= qLen so 1-char ligatures (e.g. 'ﬁ' matching 'fi') fall back
      if (!NON_ASCII_RE.test(line)) {
        flushNonAscii()
        if (line.length >= qLen) {
          const hay = opts.matchCase ? line : line.toLowerCase()
          let pos = 0
          while (pos <= hay.length - qLen) {
            const idx = hay.indexOf(needle, pos)
            if (idx === -1) break
            const to = idx + qLen
            if (
              (!checkLeft || idx === 0 || !isAsciiWordCode(line.charCodeAt(idx - 1))) &&
              (!checkRight || to === line.length || !isAsciiWordCode(line.charCodeAt(to)))
            ) {
              out.push({ from: lineOffset + idx, to: lineOffset + to })
              pos = to
            } else {
              pos = idx + 1
            }
          }
        }
      } else {
        if (nonAsciiStart < 0) nonAsciiStart = lineOffset
        nonAsciiEnd = lineOffset + line.length
      }
      lineOffset += line.length + 1
    }
    flushNonAscii()
    return out
  }

  const q = new SearchQuery({
    search: query,
    caseSensitive: opts.matchCase,
    wholeWord: opts.wholeWord,
    literal: true,
  })
  const out: FindRange[] = []
  const cursor = q.getCursor(doc)
  for (let m = cursor.next(); !m.done; m = cursor.next()) {
    out.push({ from: m.value.from, to: m.value.to })
  }
  return out
}
