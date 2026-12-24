import { decodeEntities } from './parse-xml-text'
import { breakCharOf } from './parse'
import { escapeXmlText } from './xml-utils'

export interface ParagraphTextPiece {
  /** as parse reads it into a run's text */
  text: string
  /** a w:t, whose text can be written again; false for a tab, a break, deleted text */
  editable: boolean
  /**
   * What stands in the file for the text it holds: a wrapper around the run (w:hyperlink, w:ins),
   * a complex field, a comment range, the run's own tracked formatting. One that loses all its
   * text is left as an empty shell.
   */
  scopes: readonly number[]
  /** inside a wrapper a run's properties do not tell of: w:bdo, w:smartTag, an inline w:sdt */
  enclosed: boolean
}

export interface ParagraphTextEdit {
  /** offset in the piece's text */
  at: number
  remove: number
  insert: string
}

export interface ParagraphTextMap {
  /** in document order; joined, they are the text of the paragraph's runs */
  pieces: ParagraphTextPiece[]
  /**
   * The paragraph with the edits made in the given pieces and every other byte kept, the
   * rest of an edited w:t included. null when an edit cuts a character written as one entity.
   */
  rewrite(edits: ReadonlyMap<number, readonly ParagraphTextEdit[]>): string | null
}

const TAG = /<(\/?)([A-Za-z0-9]+:[A-Za-z0-9]+)((?:\s[^>]*?)?)(\/?)>/g
/** markup the walk below cannot place text in, or that a fragment re-emitted as XML would repeat */
const UNMAPPED = /<!--|<\?|<!\[CDATA\[|<w:txbxContent[\s>]|<mc:AlternateContent[\s>]|<w:sym[\s/]/
const FIXED: Record<string, string> = {
  'w:tab': '\t',
  'w:ptab': '\t',
  'w:cr': '\n',
  'w:noBreakHyphen': '\u2011',
  'w:softHyphen': '\u00ad',
}
const BREAK_HOSTS = new Set(['w:r', 'w:p', 'w:ins', 'w:del', 'w:moveTo', 'w:moveFrom'])
const RUN_WRAPPERS = new Set([
  'w:hyperlink',
  'w:fldSimple',
  'w:ins',
  'w:del',
  'w:moveTo',
  'w:moveFrom',
])

function attrsOf(raw: string): Record<string, string> {
  const out: Record<string, string> = {}
  for (const m of raw.matchAll(/([\w:.-]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g))
    out[m[1]!] = m[2] ?? m[3] ?? ''
  return out
}

const TEXT_UNIT = /&(?:#\d+|#x[0-9a-fA-F]+|lt|gt|quot|apos|amp);|[\s\S]/g

/** the source of each UTF-16 unit of a w:t's text; a pair written as one entity keeps it on its first unit */
function sourceUnits(raw: string): { text: string; units: string[] } | null {
  let text = ''
  const units: string[] = []
  for (const [token] of raw.matchAll(TEXT_UNIT)) {
    const decoded = token.length > 1 ? decodeEntities(token) : token
    if (decoded.length < 1 || decoded.length > 2) return null
    text += decoded
    units.push(token)
    if (decoded.length === 2) units.push('')
  }
  return { text, units }
}

/**
 * Where the text of one body paragraph sits in its XML, so an edit that changes text only is
 * written into the w:t elements it touches (genoffice#3311). null when the paragraph holds
 * something this walk does not read the way parse does; the caller then rebuilds the paragraph.
 */
export function mapParagraphText(xml: string): ParagraphTextMap | null {
  if (UNMAPPED.test(xml)) return null
  if ((xml.match(/<w:p[\s>]/g) ?? []).length !== 1) return null

  const pieces: ParagraphTextPiece[] = []
  const slots: Array<{ tagStart: number; innerEnd: number; tag: string; units: string[] } | null> =
    []
  const stack: string[] = []
  const stackScopes: number[] = []
  const fields: number[] = []
  const comments = new Map<string, number>()
  let scopeCount = 0
  let runScope = -1
  const scopesHere = (): { scopes: number[]; enclosed: boolean } => {
    const from = stack.lastIndexOf('w:p') + 1
    const wrappers = stack.slice(from, -1)
    const scopes = [...stackScopes.slice(from, -1), ...fields, ...comments.values()]
    if (runScope !== -1) scopes.push(runScope)
    return { scopes, enclosed: wrappers.some((name) => !RUN_WRAPPERS.has(name)) }
  }
  TAG.lastIndex = 0
  let m: RegExpExecArray | null
  while ((m = TAG.exec(xml)) !== null) {
    const name = m[2]!
    if (m[1] === '/') {
      // a content-control shell around the paragraph may open or close on another block
      if (stack.length > 0 && stack.pop() !== name) return null
      stackScopes.pop()
      continue
    }
    const parent = stack[stack.length - 1]
    const selfClosing = m[4] === '/'
    if (parent === 'w:r' && (name === 'w:t' || name === 'w:delText')) {
      if (selfClosing) continue
      const innerStart = m.index + m[0].length
      const innerEnd = xml.indexOf(`</${name}>`, innerStart)
      if (innerEnd === -1) return null
      const raw = xml.slice(innerStart, innerEnd)
      if (raw.includes('<')) return null
      const source = sourceUnits(raw)
      if (!source) return null
      const { text, units } = source
      // parse folds line ends, and trims a w:t that does not preserve space: not the bytes' text
      if (/[\r\n]/.test(text)) return null
      if (attrsOf(m[3]!)['xml:space'] !== 'preserve' && /^[ \t]|[ \t]$|\t/.test(text)) return null
      pieces.push({ text, editable: name === 'w:t', ...scopesHere() })
      slots.push(name === 'w:t' ? { tagStart: m.index, innerEnd, tag: m[0], units } : null)
      TAG.lastIndex = innerEnd + name.length + 3
      continue
    }
    if (name === 'w:r') runScope = -1
    else if (name === 'w:rPrChange') runScope = scopeCount++
    else if (name === 'w:fldChar') {
      const type = attrsOf(m[3]!)['w:fldCharType']
      if (type === 'begin') fields.push(scopeCount++)
      else if (type === 'end') fields.pop()
    } else if (name === 'w:commentRangeStart')
      comments.set(attrsOf(m[3]!)['w:id'] ?? '', scopeCount++)
    else if (name === 'w:commentRangeEnd') comments.delete(attrsOf(m[3]!)['w:id'] ?? '')
    if (parent === 'w:r' && FIXED[name] !== undefined) {
      pieces.push({ text: FIXED[name]!, editable: false, ...scopesHere() })
      slots.push(null)
    } else if (name === 'w:br' && parent !== undefined && BREAK_HOSTS.has(parent)) {
      const here = parent === 'w:r' ? scopesHere() : { scopes: [], enclosed: false }
      pieces.push({ text: breakCharOf(attrsOf(m[3]!)), editable: false, ...here })
      slots.push(null)
    }
    if (!selfClosing) {
      stack.push(name)
      stackScopes.push(scopeCount++)
    }
  }
  // a range that ends in a later paragraph is the paragraph's own, whatever text it holds here
  const open = new Set(comments.values())
  if (open.size > 0)
    for (const piece of pieces) piece.scopes = piece.scopes.filter((scope) => !open.has(scope))
  return {
    pieces,
    rewrite(edits) {
      let out = xml
      for (const index of [...edits.keys()].sort((a, z) => z - a)) {
        const slot = slots[index]
        if (!slot) throw new Error(`paragraph text piece ${index} is not a w:t`)
        const { units } = slot
        let inner = ''
        let text = ''
        let cursor = 0
        const copy = (to: number) => {
          for (; cursor < to; cursor++) {
            inner += units[cursor]
            text += pieces[index]!.text[cursor]
          }
        }
        // the second half of a pair written as one entity has no source of its own
        const splitsPair = (at: number) => units[at] === ''
        for (const edit of [...edits.get(index)!].sort((a, z) => a.at - z.at)) {
          const end = edit.at + edit.remove
          if (edit.at < cursor || end > units.length) return null
          if (splitsPair(edit.at) || splitsPair(end)) return null
          copy(edit.at)
          inner += escapeXmlText(edit.insert)
          text += edit.insert
          cursor = end
        }
        copy(units.length)
        const keepSpace = /^\s|\s$/.test(text) && attrsOf(slot.tag)['xml:space'] !== 'preserve'
        const tag = keepSpace
          ? slot.tag
              .replace(/\s+xml:space\s*=\s*(?:"[^"]*"|'[^']*')/, '')
              .replace(/^<w:t/, '<w:t xml:space="preserve"')
          : slot.tag
        out = out.slice(0, slot.tagStart) + tag + inner + out.slice(slot.innerEnd)
      }
      return out
    },
  }
}
