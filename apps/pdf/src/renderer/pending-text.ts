import { foldCase } from '@genoffice/ui'
import type { TextEditInput } from '../shared/ipc'
import { rangeRects } from './search'
import type { IndexedItem, PageEntry } from './search'
import type { TextBlock } from './text-block'
import { blockRectKey, editFontCss, editLineBaselines } from './text-edit-preview'
import type { LocalTextEdit, LocalTextInsert } from './text-edit-preview'
import { blockText, measurePt, spliceBlockText } from './text-wrap'

export interface PendingSpan {
  start: number
  end: number
  edit?: LocalTextEdit
  insert?: LocalTextInsert
}

export interface LivePageEntry extends PageEntry {
  pending: PendingSpan[]
}

type Range = [number, number]

/** Slack (PDF pt) between an edit's rect and the item boxes it was cut from */
const CLAIM_TOL = 0.5

const centerIn = (r: readonly number[], of: readonly number[], tol = 0): boolean => {
  const cx = (r[0]! + r[2]!) / 2
  const cy = (r[1]! + r[3]!) / 2
  return cx >= of[0]! - tol && cx <= of[2]! + tol && cy >= of[1]! - tol && cy <= of[3]! + tol
}

function textRange(entry: PageEntry, input: TextEditInput): Range | null {
  const needle = input.oldText
  if (!needle) return null
  const mid = [(input.rect[0] + input.rect[2]) / 2, (input.rect[1] + input.rect[3]) / 2]
  let best: Range | null = null
  let bestDist = Infinity
  for (let at = entry.text.indexOf(needle); at >= 0; at = entry.text.indexOf(needle, at + 1)) {
    const rects = rangeRects(entry.items, at, at + needle.length)
    if (rects.length === 0) continue
    const box = [
      Math.min(...rects.map((r) => r[0])),
      Math.min(...rects.map((r) => r[1])),
      Math.max(...rects.map((r) => r[2])),
      Math.max(...rects.map((r) => r[3])),
    ]
    if (!centerIn(box, input.rect, CLAIM_TOL)) continue
    const dist =
      Math.abs((box[0]! + box[2]!) / 2 - mid[0]!) + Math.abs((box[1]! + box[3]!) / 2 - mid[1]!)
    if (dist < bestDist) {
      best = [at, at + needle.length]
      bestDist = dist
    }
  }
  return best
}

/** A box edit's oldText is the joined paragraph, never spelled so in the page text */
function rectRanges(entry: PageEntry, rect: readonly number[]): Range[] {
  const claimed = new Uint8Array(entry.text.length)
  for (const it of entry.items) {
    if (it.rot) continue
    const cy = it.y + it.h / 2
    if (cy < rect[1]! - CLAIM_TOL || cy > rect[3]! + CLAIM_TOL) continue
    const len = it.end - it.start
    for (let i = 0; i < len; i++) {
      const cx = it.x + (it.w * (i + 0.5)) / len
      if (cx >= rect[0]! - CLAIM_TOL && cx <= rect[2]! + CLAIM_TOL) claimed[it.start + i] = 1
    }
  }
  const runs: Range[] = []
  for (let i = 0; i < claimed.length;) {
    if (!claimed[i]) {
      i++
      continue
    }
    let end = i + 1
    for (let j = end; j < claimed.length; j++) {
      if (claimed[j]) end = j + 1
      else if (!/\s/.test(entry.text[j]!)) break
    }
    runs.push([i, end])
    i = end
  }
  return runs
}

const claimedRanges = (entry: PageEntry, input: TextEditInput): Range[] => {
  const exact = textRange(entry, input)
  return exact ? [exact] : rectRanges(entry, input.rect)
}

export function livePageEntry(
  entry: PageEntry,
  pageIndex: number,
  edits: readonly LocalTextEdit[],
  inserts: readonly LocalTextInsert[],
): LivePageEntry {
  const pageEdits = edits.filter((e) => e.input.pageIndex === pageIndex)
  const pageInserts = inserts.filter((i) => i.input.pageIndex === pageIndex)
  if (pageEdits.length === 0 && pageInserts.length === 0) return { ...entry, pending: [] }

  const pieces: { start: number; end: number; edit: LocalTextEdit; lead: boolean }[] = []
  // Latest first: an edit queued over text an older one still claims wins it
  for (const edit of [...pageEdits].reverse()) {
    const runs = claimedRanges(entry, edit.input)
    if (runs.some(([s, e]) => pieces.some((p) => s < p.end && e > p.start))) continue
    runs.forEach(([start, end], i) => pieces.push({ start, end, edit, lead: i === 0 }))
  }
  pieces.sort((a, b) => a.start - b.start)

  let text = ''
  const items: IndexedItem[] = []
  const pending: PendingSpan[] = []
  const copy = (from: number, to: number, by: readonly [number, number] = [0, 0]) => {
    const shift = text.length - from
    for (const it of entry.items) {
      if (it.end <= from || it.start >= to) continue
      const len = it.end - it.start
      const lo = (Math.max(from, it.start) - it.start) / len
      const hi = (Math.min(to, it.end) - it.start) / len
      items.push({
        ...it,
        start: Math.max(from, it.start) + shift,
        end: Math.min(to, it.end) + shift,
        x: it.x + it.w * lo + by[0],
        y: it.y + by[1],
        w: it.w * (hi - lo),
      })
    }
    text += entry.text.slice(from, to)
  }
  const draw = (
    lines: string[],
    size: number,
    font: string | undefined,
    at: (i: number, width: number) => [number, number],
    widthScale = 1,
  ) => {
    const family = editFontCss(font) ?? 'sans-serif'
    lines.forEach((line, i) => {
      if (i > 0) text += '\n'
      if (line) {
        const w = measurePt(line, size, family) * widthScale
        const [x, y] = at(i, w)
        items.push({ start: text.length, end: text.length + line.length, x, y, w, h: size })
      }
      text += line
    })
  }

  let pos = 0
  for (const p of pieces) {
    copy(pos, p.start)
    pos = p.end
    const { input } = p.edit
    const at = text.length
    if (input.translate) {
      copy(p.start, p.end, input.translate)
    } else if (p.lead && input.newText) {
      const size = input.newFontSize ?? input.fontSize
      const lead = input.lineLeading ?? size * 1.2
      const lines = input.newText.split('\n')
      if (input.origin) {
        const [ox, oy] = input.origin
        const ys = editLineBaselines(input)
        draw(lines, size, input.newFont, (i) => [
          ox + (input.lineXOffsets?.[i] ?? 0),
          ys?.[i] ?? oy - i * lead,
        ])
      } else {
        const family = editFontCss(input.newFont) ?? 'sans-serif'
        const old = measurePt(input.oldText, input.fontSize, family)
        const scale = old > 0 ? (input.rect[2] - input.rect[0]) / old : 1
        draw(lines, size, input.newFont, (i) => [input.rect[0], input.rect[1] - i * lead], scale)
      }
    }
    if (text.length > at) pending.push({ start: at, end: text.length, edit: p.edit })
    // A run deleted off a line of its own takes the line break with it
    else if ((at === 0 || text.endsWith('\n')) && entry.text[pos] === '\n') pos++
  }
  copy(pos, entry.text.length)

  for (const insert of pageInserts) {
    const { origin, fontSize, lineLeading, lineXOffsets, align } = insert.input
    if (text && !text.endsWith('\n')) text += '\n'
    const at = text.length
    draw(insert.input.text.split('\n'), fontSize, insert.input.font, (i, w) => [
      origin[0] +
        (lineXOffsets?.[i] ?? 0) -
        (align === 'center' ? w / 2 : align === 'right' ? w : 0),
      origin[1] - i * (lineLeading ?? fontSize * 1.2),
    ])
    if (text.length > at) pending.push({ start: at, end: text.length, insert })
  }
  return { text, lower: foldCase(text), items, pending }
}

/** The box stays the file's: its rect is the key a pending edit is saved by */
export function blockLiveText(
  block: TextBlock,
  pageEdits: readonly LocalTextEdit[],
): { text: string; owner?: LocalTextEdit } {
  const key = blockRectKey(block.rect)
  const owner = pageEdits.find(
    (e) => e.input.blockSource !== undefined && blockRectKey(e.input.rect) === key,
  )
  if (owner) return { text: owner.input.blockSource!, owner }
  const own = blockText(block)
  const lines = pageEdits.filter(
    (e) => e.input.blockSource === undefined && centerIn(e.input.rect, block.rect),
  )
  if (lines.length === 0) return { text: own }
  return {
    text:
      spliceBlockText(
        own,
        lines.map((e) => e.input),
      ) ?? own,
  }
}
