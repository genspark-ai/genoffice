import { decodeEntities } from './parse-xml-text'
import { escapeXmlText } from './xml-utils'

export interface StoryFindReplaceResult {
  /** the input string itself when nothing was replaced */
  xml: string
  /** matches replaced; a text box's mc:Fallback copy is replaced too but not counted again */
  occurrences: number
  paragraphs: number
}

interface TextSlice {
  tagStart: number
  innerEnd: number
  tag: string
  text: string
  struck: boolean
  inserted: boolean
  fallback: boolean
}

const TAG = /<(\/?)([A-Za-z0-9]+:[A-Za-z0-9]+)(?:\s[^>]*)?\/?>/g
const DELETED = new Set(['w:del', 'w:moveFrom'])
const INSERTED = new Set(['w:ins', 'w:moveTo'])
/** run content that is not text: a phrase does not continue across it */
const BREAKS = new Set([
  'w:tab',
  'w:ptab',
  'w:br',
  'w:cr',
  'w:sym',
  'w:noBreakHyphen',
  'w:softHyphen',
  'w:drawing',
  'w:pict',
  'w:object',
  'w:fldChar',
  'w:fldSimple',
  'w:instrText',
  'w:delText',
  'w:delInstrText',
  'w:footnoteReference',
  'w:endnoteReference',
  'w:footnoteRef',
  'w:endnoteRef',
  'w:annotationRef',
  'w:commentReference',
  'w:pgNum',
  'm:oMath',
])

/** one code unit at a time, so the folded text indexes one-to-one into the original */
function foldPerUnit(text: string): string {
  let out = ''
  for (let i = 0; i < text.length; i++) {
    const lo = text[i]!.toLowerCase()
    out += lo.length === 1 ? lo : text[i]
  }
  return out
}

/**
 * findReplace over the raw XML of a story part (header, footer, one comment): only the w:t
 * elements a match covers are rewritten, so every other byte of the part is the input's.
 * A match may span runs inside one paragraph; it lands in the run it starts in. Tracked
 * deletions are never matched, and a match straddling a tracked-insertion boundary is left
 * alone, as in the body. Field instructions are not text; field results are.
 */
export function findReplaceStoryXml(
  xml: string,
  find: string,
  replace: string,
  opts: { matchCase?: boolean } = {},
): StoryFindReplaceResult {
  const matchCase = opts.matchCase !== false
  const needle = matchCase ? find : foldPerUnit(find)
  const none = { xml, occurrences: 0, paragraphs: 0 }
  if (needle === '') return none

  const edits: Array<{ from: number; to: number; text: string }> = []
  let occurrences = 0
  let paragraphs = 0
  let fallbackHits = 0
  /** per open mc:AlternateContent: the counts when it opened */
  const alternates: Array<{ occurrences: number; fallbackHits: number }> = []

  const replaceIn = (slices: TextSlice[]): number => {
    const hay = slices.map((s) => (matchCase ? s.text : foldPerUnit(s.text))).join('')
    const starts: number[] = []
    let offset = 0
    for (const s of slices) {
      starts.push(offset)
      offset += s.text.length
    }
    const hits: number[] = []
    for (let at = hay.indexOf(needle); at !== -1; at = hay.indexOf(needle, at + needle.length))
      hits.push(at)
    const next = slices.map((s) => s.text)
    let counted = 0
    for (const at of hits.reverse()) {
      const end = at + needle.length
      const covered = slices
        .map((_, i) => i)
        .filter((i) => starts[i]! < end && starts[i]! + slices[i]!.text.length > at)
      const spans = covered.map((i) => slices[i]!)
      if (spans.some((s) => s.struck)) continue
      if (spans.some((s) => s.inserted) && spans.some((s) => !s.inserted)) continue
      covered.forEach((i, n) => {
        const text = next[i]!
        const head = text.slice(0, Math.max(0, at - starts[i]!))
        const tail = text.slice(Math.min(slices[i]!.text.length, end - starts[i]!))
        next[i] = head + (n === 0 ? replace : '') + tail
      })
      if (spans[0]!.fallback) fallbackHits++
      else counted++
    }
    slices.forEach((s, i) => {
      const text = next[i]!
      if (text === s.text) return
      const keepSpace = /^\s|\s$/.test(text) && !s.tag.includes('xml:space')
      edits.push({
        from: s.tagStart,
        to: s.innerEnd,
        text: (keepSpace ? '<w:t xml:space="preserve">' : s.tag) + escapeXmlText(text),
      })
    })
    return counted
  }

  /** open paragraphs, innermost last; each holds its text as segments split at the breaks */
  const open: TextSlice[][][] = []
  let deleted = 0
  let inserted = 0
  let fallback = 0
  TAG.lastIndex = 0
  let m: RegExpExecArray | null
  while ((m = TAG.exec(xml)) !== null) {
    const closing = m[1] === '/'
    const selfClosing = m[0].endsWith('/>')
    const name = m[2]!
    const para = open[open.length - 1]
    if (name === 'w:p') {
      if (closing) {
        const segments = open.pop()
        if (!segments) continue
        let counted = 0
        for (const slices of segments) if (slices.length > 0) counted += replaceIn(slices)
        occurrences += counted
        if (counted > 0) paragraphs++
      } else if (!selfClosing) {
        // a text box nested in this paragraph interrupts its text
        para?.push([])
        open.push([[]])
      }
    } else if (name === 'w:t') {
      if (closing || selfClosing) continue
      const innerStart = m.index + m[0].length
      const innerEnd = xml.indexOf('</w:t>', innerStart)
      if (innerEnd === -1) break
      TAG.lastIndex = innerEnd
      para?.[para.length - 1]!.push({
        tagStart: m.index,
        innerEnd,
        tag: m[0],
        text: decodeEntities(xml.slice(innerStart, innerEnd)),
        struck: deleted > 0,
        inserted: inserted > 0,
        fallback: fallback > 0,
      })
    } else if (selfClosing) {
      if (BREAKS.has(name)) para?.push([])
    } else if (DELETED.has(name)) {
      deleted = Math.max(0, deleted + (closing ? -1 : 1))
    } else if (INSERTED.has(name)) {
      inserted = Math.max(0, inserted + (closing ? -1 : 1))
    } else if (name === 'mc:AlternateContent') {
      if (!closing) alternates.push({ occurrences, fallbackHits })
      else {
        const at = alternates.pop()
        // a Fallback whose Choice held no match is the only copy of that text
        if (at && occurrences === at.occurrences && fallbackHits > at.fallbackHits) {
          occurrences += fallbackHits - at.fallbackHits
          paragraphs++
        }
      }
    } else if (name === 'mc:Fallback') {
      fallback = Math.max(0, fallback + (closing ? -1 : 1))
    } else if (BREAKS.has(name)) {
      para?.push([])
    }
  }

  if (edits.length === 0) return none
  let out = xml
  for (const e of edits.sort((a, z) => z.from - a.from))
    out = out.slice(0, e.from) + e.text + out.slice(e.to)
  return { xml: out, occurrences, paragraphs }
}
