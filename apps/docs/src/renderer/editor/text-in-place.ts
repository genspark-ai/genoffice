import { mapParagraphText, type ParagraphTextEdit, type Run } from '@genoffice/docx-engine'

export interface RunIdentity {
  /** everything a save compares about the run except its text */
  key: string
  /** a field, a note mark, a picture: one unit that never merges with the run beside it */
  atomic: boolean
  /** an atomic run whose text is the model's own and not the file's: a note mark's number */
  display?: boolean
}

interface Token {
  id: number
  /** -1 for what is not a character of text: the start of an atomic run, or one the XML has no text for */
  key: number
  pos: number
  text: string
}

interface Hunk {
  i0: number
  i1: number
  j0: number
  j1: number
}

/** characters a w:t does not hold as they are: the writer turns them into w:tab, w:br and the like */
function plainText(text: string): boolean {
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i)
    if (code < 0x20 || code === 0xad || code === 0x2011) return false
  }
  return true
}

const MAX_EDIT_DISTANCE = 600

function hunksOf(a: number[], b: number[]): Hunk[] {
  let pre = 0
  while (pre < a.length && pre < b.length && a[pre] === b[pre]) pre++
  let endA = a.length
  let endB = b.length
  while (endA > pre && endB > pre && a[endA - 1] === b[endB - 1]) {
    endA--
    endB--
  }
  const n = endA - pre
  const m = endB - pre
  if (n === 0 && m === 0) return []
  const whole = [{ i0: pre, i1: endA, j0: pre, j1: endB }]
  if (n === 0 || m === 0) return whole

  const max = Math.min(n + m, MAX_EDIT_DISTANCE)
  const off = max + 1
  const v = new Int32Array(2 * max + 3)
  const trace: Int32Array[] = []
  let found = -1
  for (let d = 0; d <= max && found === -1; d++) {
    trace.push(v.slice())
    for (let k = -d; k <= d; k += 2) {
      let x =
        k === -d || (k !== d && v[k - 1 + off]! < v[k + 1 + off]!)
          ? v[k + 1 + off]!
          : v[k - 1 + off]! + 1
      let y = x - k
      while (x < n && y < m && a[pre + x] === b[pre + y]) {
        x++
        y++
      }
      v[k + off] = x
      if (x >= n && y >= m) {
        found = d
        break
      }
    }
  }
  if (found === -1) return whole

  const removed = new Uint8Array(n)
  const added = new Uint8Array(m)
  let x = n
  let y = m
  for (let d = found; d > 0; d--) {
    const before = trace[d]!
    const k = x - y
    const down = k === -d || (k !== d && before[k - 1 + off]! < before[k + 1 + off]!)
    const prevK = down ? k + 1 : k - 1
    x = before[prevK + off]!
    y = x - prevK
    if (down) added[y] = 1
    else removed[x] = 1
  }
  const hunks: Hunk[] = []
  let i = 0
  let j = 0
  while (i < n || j < m) {
    if (!(i < n && removed[i]) && !(j < m && added[j])) {
      i++
      j++
      continue
    }
    const hunk = { i0: pre + i, i1: 0, j0: pre + j, j1: 0 }
    while ((i < n && removed[i]) || (j < m && added[j])) {
      while (i < n && removed[i]) i++
      while (j < m && added[j]) j++
    }
    hunk.i1 = pre + i
    hunk.j1 = pre + j
    hunks.push(hunk)
  }
  return hunks
}

/**
 * A paragraph whose edit changed text only, written as its own XML with that text put into the
 * w:t elements it sits in (genoffice#3311): run properties, comment and bookmark anchors,
 * revision records and run boundaries are the file's own bytes. The XML itself when no text
 * changed; null when the edit is more than text in runs that are already there (new formatting,
 * a tracked change, a tab or break, a field or picture touched), or when the XML does not read
 * the way the model does.
 */
export function textEditedInPlace(
  xml: string,
  before: Run[],
  after: Run[],
  identify: (run: Run) => RunIdentity,
): string | null {
  const map = mapParagraphText(xml)
  if (!map) return null

  const ids = new Map<string, number>()
  const intern = (s: string): number => {
    let id = ids.get(s)
    if (id === undefined) ids.set(s, (id = ids.size))
    return id
  }
  const source = map.pieces.map((p) => p.text).join('')
  /** atomic runs that hold no characters of the XML: compared whole, never edited */
  const absent = new Set<string>()
  const read = (runs: Run[], aligned: boolean): { tokens: Token[]; text: string } | null => {
    const tokens: Token[] = []
    let text = ''
    for (const run of runs) {
      const { key, atomic, display } = identify(run)
      const held = aligned ? source.startsWith(run.text, text.length) : !absent.has(key)
      if (atomic && (display || run.text === '' || !held)) {
        if (aligned) absent.add(key)
        const id = intern(display ? `x${key}` : `x${key}\0${run.text}`)
        tokens.push({ id, key: -1, pos: text.length, text: '' })
        continue
      }
      if (aligned && !source.startsWith(run.text, text.length)) return null
      if (atomic) tokens.push({ id: intern(`a${key}`), key: -1, pos: text.length, text: '' })
      const keyId = intern(`k${key}`)
      // by code point: a diff over UTF-16 units can keep half of one character and half of the next
      let c = 0
      for (const char of run.text) {
        tokens.push({
          id: intern(`c${keyId}\0${char}`),
          key: keyId,
          pos: text.length + c,
          text: char,
        })
        c += char.length
      }
      text += run.text
    }
    return { tokens, text }
  }

  const was = read(before, true)
  if (!was || was.text !== source) return null
  const now = read(after, false)!

  const pieceAt = new Int32Array(was.text.length)
  const pieceStart: number[] = []
  let offset = 0
  map.pieces.forEach((piece, index) => {
    pieceStart.push(offset)
    pieceAt.fill(index, offset, offset + piece.text.length)
    offset += piece.text.length
  })
  // the one identity every character of a piece has; -1 = none, the piece is not edited
  const pieceKey = new Map<number, number>()
  for (const token of was.tokens) {
    if (token.text.length > 1 && pieceAt[token.pos] !== pieceAt[token.pos + 1]) return null
    for (let c = token.pos; c < token.pos + token.text.length; c++) {
      const piece = pieceAt[c]!
      const known = pieceKey.get(piece)
      pieceKey.set(piece, known === undefined || known === token.key ? token.key : -1)
    }
  }
  const hosts = (c: number, key: number): boolean =>
    c >= 0 &&
    c < was.text.length &&
    map.pieces[pieceAt[c]!]!.editable &&
    pieceKey.get(pieceAt[c]!) === key
  // Text in a wrapper the model does not know reads like the text beside it, so only an edit
  // with kept characters of that one run on both sides is known to belong inside the wrapper.
  const within = (hunk: Hunk): boolean => {
    const prev = was.tokens[hunk.i0 - 1]
    const next = was.tokens[hunk.i1]
    const pieces = new Set<number>()
    for (const token of [prev, ...was.tokens.slice(hunk.i0, hunk.i1), next])
      pieces.add(token && token.key !== -1 ? pieceAt[token.pos]! : -1)
    if (pieces.size === 1) return true
    for (const piece of pieces) if (piece !== -1 && map.pieces[piece]!.enclosed) return false
    return true
  }

  const hunks = hunksOf(
    was.tokens.map((t) => t.id),
    now.tokens.map((t) => t.id),
  )
  // nothing the file holds differs: the runs were only split or labelled another way
  if (hunks.length === 0) return xml

  const dropped = new Set<number>()
  const putBefore = new Map<number, string>()
  const putAfter = new Map<number, string>()
  for (const hunk of hunks) {
    if (!within(hunk)) return null
    const removed = was.tokens.slice(hunk.i0, hunk.i1)
    const added = now.tokens.slice(hunk.j0, hunk.j1)
    for (const token of removed) {
      if (token.key === -1 || !hosts(token.pos, token.key)) return null
      for (let u = 0; u < token.text.length; u++) dropped.add(token.pos + u)
    }
    if (added.length === 0) continue
    const key = added[0]!.key
    if (key === -1 || added.some((t) => t.key !== key)) return null
    const text = added.map((t) => t.text).join('')
    if (!plainText(text)) return null
    // new text goes where Word puts it: the run the replaced text starts in, else the run before.
    // Only a character right beside the edit can take it: a picture or a note mark may sit between.
    const prev = was.tokens[hunk.i0 - 1]
    const next = was.tokens[hunk.i1]
    const inside = removed.find((t) => hosts(t.pos, key))
    if (removed.length > 0 && hosts(removed[0]!.pos, key)) putBefore.set(removed[0]!.pos, text)
    else if (prev?.key === key && hosts(prev.pos, key))
      putAfter.set(prev.pos + prev.text.length - 1, text)
    else if (next?.key === key && hosts(next.pos, key)) putBefore.set(next.pos, text)
    else if (inside) putBefore.set(inside.pos, text)
    else return null
  }

  const edits = new Map<number, ParagraphTextEdit[]>()
  let result = ''
  const held = new Set<number>()
  const holds = new Set<number>()
  map.pieces.forEach((piece, index) => {
    const list: ParagraphTextEdit[] = []
    let left = ''
    for (let at = 0; at < piece.text.length; at++) {
      const c = pieceStart[index]! + at
      const lead = putBefore.get(c)
      const trail = putAfter.get(c)
      if (lead !== undefined) list.push({ at, remove: 0, insert: lead })
      if (dropped.has(c)) list.push({ at, remove: 1, insert: '' })
      if (trail !== undefined) list.push({ at: at + 1, remove: 0, insert: trail })
      left += (lead ?? '') + (dropped.has(c) ? '' : piece.text[at]) + (trail ?? '')
    }
    if (list.length > 0) edits.set(index, list)
    for (const scope of piece.scopes) {
      if (piece.text !== '') held.add(scope)
      if (left !== '') holds.add(scope)
    }
    result += left
  })
  // a field, a link, a comment range or a revision whose text is all gone is not there in the
  // model, and text that left for another paragraph took it along: the rebuild writes that
  for (const scope of held) if (!holds.has(scope)) return null
  if (result !== now.text) return null
  return map.rewrite(edits)
}
