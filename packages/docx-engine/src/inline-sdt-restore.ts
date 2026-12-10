/**
 * Run-level (inline) content controls of an edited paragraph.
 *
 * The editor does not model a w:sdt that sits inside a paragraph (a dropdown,
 * a date picker, a plain-text field of a form template, Google Docs' empty
 * goog_rdk tags): parse only reports them, and their bytes live on in the
 * paragraph's original xml. When the user edits that paragraph it is written
 * again from the model, and the controls used to vanish — their text stayed,
 * but a dropdown became plain text. After assembly, each control the
 * rewritten paragraph lost is put back around the same text, at the
 * occurrence nearest to where it stood (controls alike in text and neighbours
 * keep their order, and none comes back when fewer occurrences are left than
 * controls). An occurrence counts only when the
 * characters on both sides of it are the ones that stood beside the control
 * (or the paragraph's edge, if the control sat there), and when no control
 * already put back holds any of it. So a control whose text the user changed
 * (`Bob` typed on to `Bobby`), one holding no text (a picture), and a
 * paragraph the edit split in two are left alone: wrapping part of a value,
 * or another control, would be worse than losing the control.
 */
import { sdtRanges } from './parse-sdt'

interface LostControl {
  /** <w:sdtPr>…</w:sdtPr> (and w:sdtEndPr) bytes of the original control */
  props: string
  /** plain text inside the control */
  text: string
  /** plain-text offset of the control's start in the original paragraph */
  offset: number
  /** w:id of the control, '' when it has none */
  id: string
  /** the character just before / after the control's text, '' at the paragraph's edge */
  before: string
  after: string
}

interface Child {
  start: number
  end: number
  /** text offset range inside the paragraph */
  textStart: number
  textEnd: number
  /** a w:r holding only (w:rPr and) one w:t: can be cut at any character */
  simpleRun: boolean
  /** an inline content control (w:sdt) */
  sdt: boolean
}

const ENTITIES: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }

function unescapeXml(s: string): string {
  return s.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/g, (_m, e: string) =>
    e.startsWith('#x')
      ? String.fromCodePoint(parseInt(e.slice(2), 16))
      : e.startsWith('#')
        ? String.fromCodePoint(parseInt(e.slice(1), 10))
        : ENTITIES[e]!,
  )
}

function escapeXml(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

/** visible text of a fragment: w:t only (deleted text sits in w:delText) */
function textOf(xml: string): string {
  let out = ''
  const re = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) out += unescapeXml(m[1]!)
  return out
}

/** the inline controls of an original paragraph, with their text offsets */
function inlineControls(pXml: string): LostControl[] {
  const out: LostControl[] = []
  const ranges = sdtRanges(pXml)
  const all = textOf(pXml)
  for (const r of ranges) {
    // nested inside another inline control: the outer one carries it
    if (ranges.some((o) => o !== r && o.openStart < r.openStart && o.closeEnd > r.closeEnd))
      continue
    const content = pXml.slice(r.openEnd, r.closeStart)
    if (/<w:p[\s/>]|<w:tbl[\s>]/.test(content)) continue
    const shell = pXml.slice(r.openStart, r.openEnd)
    const props = (shell.match(/<w:sdtPr\b[\s\S]*?<\/w:sdtPr>|<w:sdtPr\s*\/>/) ?? [''])[0]
    const endProps = (shell.match(/<w:sdtEndPr\b[\s\S]*?<\/w:sdtEndPr>|<w:sdtEndPr\s*\/>/) ?? [
      '',
    ])[0]
    const text = textOf(content)
    // a picture or other text-less content cannot be found again by its text
    if (text === '' && /<w:r[\s>]/.test(content)) continue
    const offset = textOf(pXml.slice(0, r.openStart)).length
    out.push({
      props: props + endProps,
      text,
      offset,
      id: (props.match(/<w:id\s+w:val="(-?\d+)"/) ?? ['', ''])[1]!,
      before: all.charAt(offset - 1),
      after: all.charAt(offset + text.length),
    })
  }
  return out
}

/** direct children of a <w:p> (pPr excluded) with their text ranges */
function children(pXml: string): Child[] {
  const out: Child[] = []
  const open = pXml.indexOf('>') + 1
  const close = pXml.lastIndexOf('</w:p>')
  const tagRe = /<(\/?)([A-Za-z0-9:._-]+)((?:"[^"]*"|'[^']*'|[^"'>])*)>/g
  tagRe.lastIndex = open
  let depth = 0
  let childStart = -1
  let childName = ''
  let text = 0
  let m: RegExpExecArray | null
  while ((m = tagRe.exec(pXml)) !== null && m.index < close) {
    const closing = m[1] === '/'
    const selfClosing = m[3]!.endsWith('/')
    if (depth === 0 && !closing) {
      childStart = m.index
      childName = m[2]!
      if (selfClosing) {
        out.push({
          start: m.index,
          end: m.index + m[0].length,
          textStart: text,
          textEnd: text,
          simpleRun: false,
          sdt: childName === 'w:sdt',
        })
        continue
      }
      depth = 1
      continue
    }
    if (!closing && !selfClosing) depth++
    else if (closing) depth--
    if (depth === 0) {
      const end = m.index + m[0].length
      const xml = pXml.slice(childStart, end)
      const t = textOf(xml).length
      if (childName !== 'w:pPr') {
        const simpleRun =
          childName === 'w:r' &&
          /^<w:r(?:\s[^>]*)?>(?:<w:rPr>[\s\S]*?<\/w:rPr>)?<w:t(?:\s[^>]*)?>[^<]*<\/w:t><\/w:r>$/.test(
            xml,
          )
        out.push({
          start: childStart,
          end,
          textStart: text,
          textEnd: text + t,
          simpleRun,
          sdt: childName === 'w:sdt',
        })
      }
      text += t
    }
  }
  return out
}

/** cut a simple run at a text offset into two runs with the same properties */
function splitRun(runXml: string, at: number): string {
  const m =
    /^(<w:r(?:\s[^>]*)?>)(<w:rPr>[\s\S]*?<\/w:rPr>)?<w:t(?:\s[^>]*)?>([^<]*)<\/w:t><\/w:r>$/.exec(
      runXml,
    )!
  const text = unescapeXml(m[3]!)
  const run = (t: string) =>
    `${m[1]}${m[2] ?? ''}<w:t xml:space="preserve">${escapeXml(t)}</w:t></w:r>`
  return run(text.slice(0, at)) + run(text.slice(at))
}

/** make a text offset fall on a child boundary; null when it would cut a non-run */
function boundary(pXml: string, offset: number): { xml: string; index: number } | null {
  const kids = children(pXml)
  for (const k of kids) {
    if (offset === k.textStart) return { xml: pXml, index: k.start }
    if (offset > k.textStart && offset < k.textEnd) {
      if (!k.simpleRun) return null
      const cut = splitRun(pXml.slice(k.start, k.end), offset - k.textStart)
      const xml = pXml.slice(0, k.start) + cut + pXml.slice(k.end)
      return boundary(xml, offset)
    }
  }
  // past the last child: before </w:p>
  const close = pXml.lastIndexOf('</w:p>')
  return { xml: pXml, index: close }
}

/** put one control back around [from, to) of the paragraph text; null when it cannot */
function wrap(pXml: string, ctl: LostControl, from: number, to: number): string | null {
  const left = boundary(pXml, from)
  if (!left) return null
  // the right cut is taken on the already cut xml; its index never precedes the left one
  const right = boundary(left.xml, to)
  if (!right) return null
  const xml = right.xml
  let startIdx = boundary(xml, from)!.index
  // an empty control already standing at `from` stays outside this one
  for (const k of children(xml)) {
    if (k.start === startIdx && k.sdt && k.textStart === from && k.textEnd === from)
      startIdx = k.end
  }
  const endIdx = from === to ? startIdx : right.index
  const inner = xml.slice(startIdx, endIdx)
  const shell = `<w:sdt>${ctl.props}<w:sdtContent>${inner}</w:sdtContent></w:sdt>`
  return (
    xml.slice(0, startIdx) +
    (inner ? shell : `<w:sdt>${ctl.props}<w:sdtContent/></w:sdt>`) +
    xml.slice(endIdx)
  )
}

/**
 * where `ctl`'s text can stand in the rewritten paragraph: every occurrence
 * whose neighbours are the old ones and which no control in the paragraph
 * already holds
 */
function candidates(xml: string, ctl: LostControl): number[] {
  const text = textOf(xml)
  const len = ctl.text.length
  const held = children(xml).filter((k) => k.sdt)
  // [i, i + len) takes text of a control, or has an empty one strictly inside it
  const taken = (i: number) =>
    held.some((k) =>
      k.textStart === k.textEnd
        ? i < k.textStart && k.textStart < i + len
        : i < k.textEnd && i + len > k.textStart,
    )
  const out: number[] = []
  for (let i = text.indexOf(ctl.text); i !== -1; i = text.indexOf(ctl.text, i + 1)) {
    if (text.charAt(i - 1) !== ctl.before || text.charAt(i + len) !== ctl.after) continue
    if (!taken(i)) out.push(i)
  }
  return out
}

/**
 * Places of the controls that share their text and both neighbours with
 * another lost one: in document order when every one of them has its
 * occurrence, -1 for all when fewer occurrences are left than controls
 * (nothing tells which control the user deleted).
 */
function twinPlaces(xml: string, lost: LostControl[]): Map<LostControl, number> {
  const places = new Map<LostControl, number>()
  for (const ctl of lost) {
    if (ctl.text === '' || places.has(ctl)) continue
    const twins = lost.filter(
      (o) => o.text === ctl.text && o.before === ctl.before && o.after === ctl.after,
    )
    if (twins.length < 2) continue
    const at = candidates(xml, ctl)
    if (at.length > twins.length) continue
    twins.forEach((t, i) => places.set(t, at.length === twins.length ? at[i]! : -1))
  }
  return places
}

/** the candidate nearest `ctl`'s old offset, or its twin place; -1 when there is none */
function findText(xml: string, ctl: LostControl, twinPlace: number | undefined): number {
  const at = candidates(xml, ctl)
  if (twinPlace !== undefined) return at.includes(twinPlace) ? twinPlace : -1
  let from = -1
  let best = Infinity
  for (const i of at) {
    const d = Math.abs(i - ctl.offset)
    if (d < best) {
      best = d
      from = i
    }
  }
  return from
}

/** restore the inline controls one rewritten paragraph lost */
export function restoreParagraphControls(originalXml: string, newXml: string): string {
  if (!originalXml.includes('<w:sdt') || newXml === originalXml) return newXml
  let xml = newXml
  const present = (ctl: LostControl) => ctl.id !== '' && xml.includes(`<w:id w:val="${ctl.id}"/>`)
  const controls = inlineControls(originalXml)
  const places = twinPlaces(
    xml,
    controls.filter((ctl) => !present(ctl)),
  )
  for (const ctl of controls) {
    if (present(ctl)) continue
    const from =
      ctl.text === ''
        ? Math.min(ctl.offset, textOf(xml).length)
        : findText(xml, ctl, places.get(ctl))
    if (from === -1) continue
    const next = wrap(xml, ctl, from, from + ctl.text.length)
    if (next) xml = next
  }
  return xml
}

/**
 * Every top-level paragraph written again from the model gets back the inline
 * controls its original xml held. Only a paragraph that maps to exactly one
 * written paragraph is touched (an edit that split it leaves no single home).
 */
export function restoreLostInlineControls(
  parts: string[],
  placed: ReadonlyArray<{ part: number; docxIndex: number | undefined }>,
  elements: ReadonlyArray<{ name: string; start: number; end: number }>,
  documentXml: string,
): void {
  const byIndex = new Map<number, number[]>()
  for (const p of placed) {
    if (p.docxIndex === undefined) continue
    byIndex.set(p.docxIndex, [...(byIndex.get(p.docxIndex) ?? []), p.part])
  }
  for (const [index, homes] of byIndex) {
    if (homes.length !== 1) continue
    const el = elements[index]
    if (!el || el.name !== 'w:p') continue
    const part = homes[0]!
    const xml = parts[part]!
    if (!/^<w:p[\s>]/.test(xml) || !xml.endsWith('</w:p>')) continue
    const original = documentXml.slice(el.start, el.end)
    parts[part] = restoreParagraphControls(original, xml)
  }
}
