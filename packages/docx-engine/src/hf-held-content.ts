/**
 * A paragraph of a header or footer that shares its line with something the
 * strip's text does not hold: an anchored picture or shape, a text box, a VML
 * picture, an embedded object. The strip shows and edits the text of such a
 * paragraph, and the save writes that text back beside what the paragraph
 * holds, in the one paragraph, where it used to keep the whole paragraph and
 * write its text a second time.
 */
import { splitXmlChildren } from './generate'

const DRAWING_RE = /<w:drawing[\s>]/
const LEGACY_RE = /<w:pict[\s>]|<w:object[\s>]/
/** a text element with something in it */
const TEXT_RE = /<w:t(?:\s[^>]*)?>[^<]/
const HELD_NAMES = new Set(['w:drawing', 'w:pict', 'w:object', 'mc:AlternateContent'])

const openOf = (xml: string) => /^<[^>]*>/.exec(xml)?.[0] ?? ''
const closeOf = (xml: string) => /<\/[^>]*>$/.exec(xml)?.[0] ?? ''
const innerOf = (xml: string) => xml.slice(openOf(xml).length, xml.length - closeOf(xml).length)

/** a picture in the line of text that the strip keeps on a run of its paragraph */
const onARun = (drawing: string) => drawing.includes('<wp:inline') && drawing.includes('<a:blip')

/** `xml` has a drawing, a picture or an object that the strip's text does not hold */
function holds(xml: string): boolean {
  if (LEGACY_RE.test(xml)) return true
  if (!DRAWING_RE.test(xml)) return false
  // an opening tag starts each drawing; what follows it up to the next tells its kind
  return xml.split(/(?=<w:drawing[\s>])/).some((piece) => DRAWING_RE.test(piece) && !onARun(piece))
}

interface Walk {
  textBefore: boolean
  textAfter: boolean
  seen: boolean
  /** the characters of text met so far */
  chars: number
}

const TEXT_ALL_RE = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g
/** the characters `raw` text stands for: a character reference counts as one */
const charsOf = (raw: string) => raw.replace(/&[^;]*;/g, 'x').length
/** the characters of text `xml` holds */
const textLength = (xml: string) => {
  let n = 0
  for (const m of xml.matchAll(TEXT_ALL_RE)) n += charsOf(m[1])
  return n
}

/** one thing a paragraph holds beside its text */
export interface HfHeldPiece {
  /** byte for byte, the text beside it taken out */
  xml: string
  /** how many characters of the paragraph's text stood before it */
  at: number
}

/**
 * What `child` holds, with the text beside it taken out: one piece for each
 * place among the text. Things with no text between them stay in one piece;
 * text between two of them makes two, each in a copy of what wraps them (a run
 * with its own properties, a hyperlink), so each keeps its own place.
 */
function heldOfChild(child: { name: string; xml: string }, walk: Walk): HfHeldPiece[] {
  if (child.name === 'w:pPr') return []
  if (!holds(child.xml)) {
    if (TEXT_RE.test(child.xml)) {
      if (walk.seen) walk.textAfter = true
      else walk.textBefore = true
    }
    walk.chars += textLength(child.xml)
    return []
  }
  if (HELD_NAMES.has(child.name)) {
    walk.seen = true
    return [{ xml: child.xml, at: walk.chars }]
  }
  const kids = splitXmlChildren(innerOf(child.xml))
  const rPr = child.name === 'w:r' ? (kids.find((c) => c.name === 'w:rPr')?.xml ?? '') : ''
  const groups: HfHeldPiece[] = []
  for (const kid of kids) {
    for (const piece of heldOfChild(kid, walk)) {
      const open = groups[groups.length - 1]
      if (open && open.at === piece.at) open.xml += piece.xml
      else groups.push({ ...piece })
    }
  }
  return groups.map((group) => ({
    xml: `${openOf(child.xml)}${rPr}${group.xml}${closeOf(child.xml)}`,
    at: group.at,
  }))
}

export interface HfHeldContent {
  /** the paragraph's own properties, as they stand in the file */
  pPr: string
  /** what the paragraph holds beside its text, byte for byte, the text taken out */
  xml: string
  /** the same piece by piece, each with its place among the text */
  pieces: HfHeldPiece[]
  /** how many characters of text the paragraph has */
  chars: number
}

/**
 * What a paragraph (`<w:p>` with its content) holds beside text of its own;
 * null for a paragraph that holds nothing of the kind, or holds it alone.
 * `alone` counts it with no text beside too (a field without a result is no text).
 */
export function hfHeldContent(paraXml: string, alone = false): HfHeldContent | null {
  if (!holds(paraXml)) return null
  const inner = innerOf(paraXml)
  const walk: Walk = { textBefore: false, textAfter: false, seen: false, chars: 0 }
  const pieces = splitXmlChildren(inner).flatMap((child) => heldOfChild(child, walk))
  const xml = pieces.map((piece) => piece.xml).join('')
  if (!xml || !(alone || walk.textBefore || walk.textAfter)) return null
  const pPr = splitXmlChildren(inner).find((c) => c.name === 'w:pPr')?.xml ?? ''
  return { pPr, xml, pieces, chars: walk.chars }
}

/** `run` cut after `n` characters of its text: two runs with its properties */
function splitRunAt(run: string, n: number): [string, string] {
  const kids = splitXmlChildren(innerOf(run))
  const rPr = kids.find((c) => c.name === 'w:rPr')?.xml ?? ''
  let head = ''
  let tail = ''
  let left = n
  for (const kid of kids) {
    if (kid.name === 'w:rPr') continue
    if (left <= 0) tail += kid.xml
    else if (kid.name !== 'w:t') head += kid.xml
    else {
      const raw = innerOf(kid.xml)
      const len = charsOf(raw)
      if (len <= left) head += kid.xml
      else {
        // where `left` characters end in the text as it is written; never inside
        // a character reference or between the halves of a surrogate pair
        let i = 0
        for (let c = 0; c < left; c++) i = raw[i] === '&' ? raw.indexOf(';', i) + 1 : i + 1
        if (/[\uDC00-\uDFFF]/.test(raw[i] ?? '') && /[\uD800-\uDBFF]/.test(raw[i - 1] ?? '')) i++
        head += `<w:t xml:space="preserve">${raw.slice(0, i)}</w:t>`
        tail += `<w:t xml:space="preserve">${raw.slice(i)}</w:t>`
      }
      left -= len
    }
  }
  const open = openOf(run)
  const close = closeOf(run)
  return [`${open}${rPr}${head}${close}`, `${open}${rPr}${tail}${close}`]
}

/**
 * A hyperlink cut after `n` characters of its text: two hyperlinks to the same
 * target, the run the place falls in cut between them. What is not a run and
 * holds the place is not cut: it stays whole before the cut, and the third
 * value tells how many characters the first hyperlink took with it.
 */
function splitHyperlinkAt(link: string, n: number): [string, string, number] {
  let head = ''
  let tail = ''
  let taken = 0
  for (const kid of splitXmlChildren(innerOf(link))) {
    if (taken >= n) {
      tail += kid.xml
      continue
    }
    const len = textLength(kid.xml)
    if (taken + len <= n || kid.name !== 'w:r') {
      head += kid.xml
      taken += len
    } else {
      const [before, after] = splitRunAt(kid.xml, n - taken)
      head += before
      tail += after
      taken = n
    }
  }
  const open = openOf(link)
  const close = closeOf(link)
  // no hyperlink with nothing in it
  return [head ? `${open}${head}${close}` : '', tail ? `${open}${tail}${close}` : '', taken]
}

/** a child of a paragraph that can be cut at a place inside its text: a run, or a hyperlink without a field */
const canCut = (child: { name: string; xml: string }) =>
  child.name === 'w:r' || (child.name === 'w:hyperlink' && !child.xml.includes('<w:fldChar'))

/** how many fields `xml` opens, less those it closes */
const fieldsOpened = (xml: string) =>
  (xml.match(/w:fldCharType="begin"/g)?.length ?? 0) -
  (xml.match(/w:fldCharType="end"/g)?.length ?? 0)

/**
 * The runs of a paragraph as they are written now (`runs`), with what the
 * paragraph holds put back among them: a piece that stood before all the text
 * goes first, one that stood after it goes last, and one that stood between
 * goes after as many characters as stood before it, never inside a field. A
 * place inside a run cuts the run, and one inside the text of a hyperlink cuts
 * the hyperlink in two, so a piece that stood in the middle of link text stays
 * there; a place inside anything else that is not cut (a tracked change, a
 * hyperlink that holds a field) is taken as the end of it. The text may have
 * been edited; a piece the text no longer reaches goes last.
 */
export function hfWithHeld(runs: string, held: HfHeldContent): string {
  const first = held.pieces.filter((piece) => piece.at <= 0)
  const last = held.pieces.filter((piece) => piece.at > 0 && piece.at >= held.chars)
  const between = held.pieces.filter((piece) => piece.at > 0 && piece.at < held.chars)
  let out = ''
  if (between.length === 0) out = runs
  else {
    let chars = 0
    let fields = 0
    let next = 0
    for (const child of splitXmlChildren(runs)) {
      const len = textLength(child.xml)
      const due = () => next < between.length && fields === 0
      // the pieces whose place is reached stand before this child
      while (due() && between[next].at <= chars) out += between[next++].xml
      let rest = child.xml
      let done = chars
      // a place inside this run or this hyperlink: it is cut there. `done` is
      // how much of the text is written before the cut: more than asked for when
      // the place fell in something of a hyperlink that is not cut
      while (due() && canCut(child) && between[next].at < chars + len) {
        const cut = between[next].at - done
        const [head, tail, taken] =
          child.name === 'w:r' ? [...splitRunAt(rest, cut), cut] : splitHyperlinkAt(rest, cut)
        done += taken
        out += head
        while (next < between.length && between[next].at <= done) out += between[next++].xml
        rest = tail
      }
      out += rest
      chars += len
      fields += fieldsOpened(child.xml)
    }
    while (next < between.length) out += between[next++].xml
  }
  return `${first.map((piece) => piece.xml).join('')}${out}${last.map((piece) => piece.xml).join('')}`
}

/** a part's own paragraphs: those directly under its root, in order */
export function hfOwnParagraphs(partXml: string): string[] {
  const open = /<w:(?:hdr|ftr)\b[^>]*>/.exec(partXml)
  if (!open) return []
  const root = open[0].startsWith('<w:hdr') ? 'w:hdr' : 'w:ftr'
  const end = partXml.lastIndexOf(`</${root}>`)
  if (end < 0) return []
  return splitXmlChildren(partXml.slice(open.index + open[0].length, end))
    .filter((child) => child.name === 'w:p')
    .map((child) => child.xml)
}

/**
 * Which of a part's own paragraphs (hfOwnParagraphs) share their line that way:
 * index among those paragraphs -> what each holds.
 */
export function hfHeldParagraphs(partXml: string): Map<number, HfHeldContent> {
  const out = new Map<number, HfHeldContent>()
  hfOwnParagraphs(partXml).forEach((xml, index) => {
    const held = hfHeldContent(xml)
    if (held) out.set(index, held)
  })
  return out
}
