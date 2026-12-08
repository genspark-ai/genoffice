/**
 * Morph by Words / Characters: the text of two paired shapes cut into pieces, and the
 * pieces of the slide entered matched to those of the slide left, so each travels on its own.
 */
import type {
  GlyphRun,
  RenderNode,
  RenderTextLayout,
  ShapeRenderNode,
} from '@genoffice/pptx-render'

import {
  textPieces,
  type MeasureRun,
  type MorphTextUnit,
  type TextPiece,
} from '../shared/text-pieces'
import { textTurnDeg } from '../shared/text-flip'
import { turnBetween } from './morph-plan'

export { textPieces, type MeasureRun, type MorphTextUnit, type TextPiece }

/** More pieces than this and the text is moved whole: a page of small print by character is thousands of nodes */
export const MAX_MORPH_PIECES = 400

/**
 * Which piece of the slide left each piece of the slide entered comes from. Pieces that say
 * the same pair in order. When the slide entered has more of them, its last ones are the new
 * ones; when the slide left has more, its first ones have no partner.
 */
export function pairPieces(
  from: readonly TextPiece[],
  to: readonly TextPiece[],
): { fromOf: Array<number | null>; leaving: number[] } {
  const sayers = (pieces: readonly TextPiece[]): Map<string, number[]> => {
    const by = new Map<string, number[]>()
    pieces.forEach((p, i) => {
      const q = by.get(p.key)
      if (q) q.push(i)
      else by.set(p.key, [i])
    })
    return by
  }
  const olds = sayers(from)
  const fromOf: Array<number | null> = to.map(() => null)
  for (const [key, news] of sayers(to)) {
    const same = olds.get(key) ?? []
    const skipped = Math.max(0, same.length - news.length)
    news.forEach((i, k) => (fromOf[i] = same[k + skipped] ?? null))
  }
  const taken = new Set(fromOf.filter((i): i is number => i != null))
  return { fromOf, leaving: from.map((_, i) => i).filter((i) => !taken.has(i)) }
}

/** The share of the transition a piece with no partner takes to go, or to come */
const UNPAIRED_SHARE = 0.25

/** How much of a piece nothing took is still seen at `t` (0..1) of the transition: it is gone early */
export const leavingOpacity = (t: number): number =>
  Math.min(1, Math.max(0, 1 - t / UNPAIRED_SHARE))

/** How much of a piece that comes from nowhere is seen at `t`: it comes in at the end */
export const enteringOpacity = (t: number): number => leavingOpacity(1 - t)

const hexChannels = (color: string): number[] | null => {
  const m = /^#?([0-9a-f]{6})([0-9a-f]{2})?$/i.exec(color)
  if (!m) return null
  const n = m[1]! + (m[2] ?? 'ff')
  return [0, 2, 4, 6].map((i) => parseInt(n.slice(i, i + 2), 16))
}

/**
 * The colour of a travelling piece `q` (0..1) of the way: from the run it leaves to the run
 * it becomes. A colour that is not plain hex, or a gradient on either side, is the new run's.
 */
export function travellingColor(from: GlyphRun, to: GlyphRun, q: number): string {
  const a = from.gradient ? null : hexChannels(from.color)
  const b = to.gradient ? null : hexChannels(to.color)
  if (!a || !b || q >= 1) return to.color
  const mix = a.map((v, i) => Math.round(v + (b[i]! - v) * Math.min(1, Math.max(0, q))))
  const hex = mix.map((v) => v.toString(16).padStart(2, '0'))
  return `#${hex.slice(0, mix[3] === 255 ? 3 : 4).join('')}`
}

const inked = (text: RenderTextLayout): GlyphRun[] =>
  text.lines.flatMap((line) => line.runs.filter((r) => r.text.trim()))

/**
 * The text of the slide entered `q` (0..1) of the way from the text it is paired with: each
 * run in the colour between the run that says the same letters before and its own.
 */
export function travellingText(
  from: RenderTextLayout,
  to: RenderTextLayout,
  q: number,
): RenderTextLayout {
  const olds = inked(from)
  let total = 0
  const ends = olds.map((r) => (total += r.text.replace(/\s+/g, '').length))
  let said = 0
  const lines = to.lines.map((line) => ({
    ...line,
    runs: line.runs.map((run) => {
      const letters = run.text.replace(/\s+/g, '').length
      if (!letters) return run
      const at = ends.findIndex((end) => end > said)
      said += letters
      const old = olds[at]
      return old ? { ...run, color: travellingColor(old, run, q) } : run
    }),
  }))
  return { ...to, lines }
}

export interface RewrapPiece {
  /** the line of the slide entered it is drawn on */
  line: number
  /** its runs, cut from that line's */
  runs: GlyphRun[]
  /** the run of the slide left each of `runs` starts in: its colour on the way */
  olds: GlyphRun[]
  /** the left end of its baseline in the text of the slide left, and of the slide entered */
  from: { x: number; y: number }
  to: { x: number; y: number }
  /** how large it is on the slide left against the slide entered */
  grow: number
}

interface Atom {
  key: string
  line: number
  run: GlyphRun
  at: number
  end: number
}

/** What a text says, letter by letter with the spaces left out; a run textPieces keeps whole is one */
function atoms(text: RenderTextLayout): Atom[] {
  const out: Atom[] = []
  text.lines.forEach((line, li) => {
    for (const run of line.runs) {
      if (run.equation || run.image || run.field || run.rtl) {
        if (run.text.trim() || run.equation || run.image)
          out.push({ key: run.text || '\uFFFC', line: li, run, at: 0, end: run.text.length })
        continue
      }
      for (const m of run.text.matchAll(/\S/gu))
        out.push({ key: m[0], line: li, run, at: m.index, end: m.index + m[0].length })
    }
  })
  return out
}

const cutRun = (run: GlyphRun, at: number, end: number, measure: MeasureRun): GlyphRun => {
  if (at <= 0 && end >= run.text.length) return run
  const whole = measure(run, run.text) || 1
  const x = run.x + (measure(run, run.text.slice(0, at)) / whole) * run.widthPx
  const widthPx = (measure(run, run.text.slice(at, end)) / whole) * run.widthPx
  return { ...run, text: run.text.slice(at, end), x, widthPx }
}

/**
 * Morph by Objects of a text that says the same on both slides and breaks into lines
 * otherwise: the stretches that sit on one line in both, each going from its old place to
 * its new one. Null when the texts differ, the lines break the same, or there are more
 * than `max` stretches.
 */
export function rewrapPieces(
  from: RenderTextLayout,
  to: RenderTextLayout,
  measure: MeasureRun = (_run, text) => text.length,
  max = MAX_MORPH_PIECES,
): RewrapPiece[] | null {
  const [olds, news] = [atoms(from), atoms(to)]
  if (!news.length || olds.length !== news.length) return null
  if (news.some((a, i) => a.key !== olds[i]!.key)) return null
  const starts: number[] = []
  const lines = { from: new Set<number>(), to: new Set<number>() }
  news.forEach((a, i) => {
    const old = olds[i]!
    lines.from.add(old.line)
    lines.to.add(a.line)
    if (!i || a.line !== news[i - 1]!.line || old.line !== olds[i - 1]!.line) starts.push(i)
  })
  if (starts.length > max) return null
  if (starts.length === lines.from.size && starts.length === lines.to.size) return null
  return starts.map((start, k) => {
    const end = starts[k + 1] ?? news.length
    const piece: RewrapPiece = {
      line: news[start]!.line,
      runs: [],
      olds: [],
      from: {
        x: cutRun(olds[start]!.run, olds[start]!.at, Infinity, measure).x,
        y: olds[start]!.run.baselineY,
      },
      to: {
        x: cutRun(news[start]!.run, news[start]!.at, Infinity, measure).x,
        y: news[start]!.run.baselineY,
      },
      grow: olds[start]!.run.fontSizePx / Math.max(1, news[start]!.run.fontSizePx),
    }
    // the spaces around its letters come with it, up to the next stretch of the line: a
    // space carries an underline or a highlight
    const [first, last] = [news[start]!, news[end - 1]!]
    const runs = to.lines[first.line]!.runs
    const at = (a: Atom | undefined): number => (a?.line === first.line ? runs.indexOf(a.run) : -1)
    const [prev, next] = [at(news[start - 1]), at(news[end])]
    const [a, b] = [at(first), at(last)]
    // a line drawn out of reading order keeps to the runs between its own letters
    const ordered = a <= b && prev <= a && (next < 0 || next >= b)
    const lo = ordered ? (prev < 0 ? 0 : a) : Math.min(a, b)
    const hi = !ordered ? Math.max(a, b) : next < 0 ? runs.length - 1 : next === b ? b : next - 1
    const head = ordered && prev !== a ? 0 : first.at
    const tail = !ordered ? last.end : next === b ? news[end]!.at : Infinity
    let old = olds[start]!.run
    for (let r = lo, i = start; r <= hi; r++) {
      const run = runs[r]!
      if (i < end && news[i]!.run === run) old = olds[i]!.run
      while (i < end && news[i]!.run === run) i++
      piece.runs.push(cutRun(run, r === a ? head : 0, r === b ? tail : Infinity, measure))
      piece.olds.push(old)
    }
    return piece
  })
}

/**
 * Where a stretch's baseline starts `q` (0..1) of the way, from the middle of its shape's
 * box with the box upright, and how large it is against its size on the slide entered.
 */
export function stretchPose(
  piece: RewrapPiece,
  from: RenderNode,
  to: RenderNode,
  q: number,
): { x: number; y: number; scale: number } {
  const inBox = (node: RenderNode, at: { x: number; y: number }) => {
    const ins = textOf(node)!.insets
    return { x: ins.l + at.x - node.box.w / 2, y: ins.t + at.y - node.box.h / 2 }
  }
  const [a, b] = [inBox(from, piece.from), inBox(to, piece.to)]
  return {
    x: a.x + (b.x - a.x) * q,
    y: a.y + (b.y - a.y) * q,
    scale: piece.grow + (1 - piece.grow) * q,
  }
}

/**
 * The paired texts of the slide entered that Morph by Objects moves stretch by stretch.
 * Shapes are taken in order while the slide stays within MAX_MORPH_PIECES; a text past
 * that is moved whole.
 */
export function rewrapPlan(
  to: readonly RenderNode[],
  pairs: Map<string, RenderNode>,
  measure?: MeasureRun,
): Map<RenderNode, RewrapPiece[]> {
  const plan = new Map<RenderNode, RewrapPiece[]>()
  let left = MAX_MORPH_PIECES
  for (const n of to) {
    const f = pairs.get(n.sourceId)
    if (n.decoration || !f || !cuttable(f) || !cuttable(n)) continue
    const pieces = rewrapPieces(textOf(f)!, textOf(n)!, measure, left)
    if (!pieces) continue
    plan.set(n, pieces)
    left -= pieces.length
  }
  return plan
}

/** How large the text it is paired with is against the text of the slide entered: by their first runs */
export function textGrow(from: RenderTextLayout, to: RenderTextLayout): number {
  const [a, b] = [inked(from)[0], inked(to)[0]]
  return a && b && b.fontSizePx > 0 ? a.fontSizePx / b.fontSizePx : 1
}

/**
 * The middle of a shape's lines of text from the middle of its box, the shape upright. The
 * box's own middle for text that is not laid out in plain lines.
 */
export function textMiddle(node: RenderNode): { x: number; y: number } {
  const text = textOf(node)
  const lines = text?.lines.filter((line) => line.runs.some((r) => r.text.trim())) ?? []
  if (!text || !lines.length || text.vert || text.txWarp) return { x: 0, y: 0 }
  const runs = lines.flatMap((line) => line.runs)
  const left = Math.min(...runs.map((r) => r.x))
  const right = Math.max(...runs.map((r) => r.x + r.widthPx))
  const top = Math.min(...lines.map((line) => line.top))
  const bottom = Math.max(...lines.map((line) => line.top + line.height))
  return {
    x: text.insets.l + (left + right) / 2 - node.box.w / 2,
    y: text.insets.t + (top + bottom) / 2 - node.box.h / 2,
  }
}

/**
 * Where the middle of a pair's text is `q` (0..1) of the way, from the middle of its box with
 * the box upright, and how far the text is turned about that middle, in degrees. A flip top
 * to bottom stands the text on its head across the box; flipped on one slide only, the text
 * goes there turning in the plane, as a shape turned half-way round does.
 */
export function textPose(
  from: RenderNode,
  to: RenderNode,
  q: number,
): { x: number; y: number; turn: number } {
  const placed = (node: RenderNode) => {
    const at = textMiddle(node)
    return node.box.flipV ? { x: -at.x, y: -at.y } : at
  }
  const [a, b] = [placed(from), placed(to)]
  const [t0, t1] = [textTurnDeg(from.box.flipV), textTurnDeg(to.box.flipV)]
  return {
    x: a.x + (b.x - a.x) * q,
    y: a.y + (b.y - a.y) * q,
    turn: t0 + turnBetween(t0, t1) * q,
  }
}

const textOf = (node: RenderNode): RenderTextLayout | undefined =>
  node.type === 'shape' || node.type === 'text' ? (node as ShapeRenderNode).text : undefined

/** Text that can be cut into pieces: laid out in lines, not mirrored, not warped */
const cuttable = (n: RenderNode): boolean => {
  const t = textOf(n)
  return !!t && !t.vert && !t.txWarp && !n.box.flipH && !n.box.flipV
}

export interface WordPlan {
  /** the pieces of a cut node of the slide entered, and where each comes from (null = new) */
  to: Map<
    RenderNode,
    { pieces: TextPiece[]; from: Array<{ node: RenderNode; piece: TextPiece } | null> }
  >
  /** the pieces of a cut node of the slide left that no piece of the slide entered took */
  gone: Map<RenderNode, TextPiece[]>
}

/**
 * Morph by Words / Characters over the whole slide. A piece is first looked for in the
 * shape its own shape is paired with; one not found there is taken from any other text of
 * the slide left, so a word can travel from one text box to another. Null when nothing can
 * be cut, or there is too much text to move piece by piece.
 */
export function wordPlan(
  from: readonly RenderNode[],
  to: readonly RenderNode[],
  pairs: Map<string, RenderNode>,
  unit: MorphTextUnit,
  measure?: MeasureRun,
): WordPlan | null {
  const paired = new Set(pairs.values())
  const partnerCut = new Map<RenderNode, RenderNode>()
  for (const n of to) {
    const f = pairs.get(n.sourceId)
    // a pair is cut only when both its texts can be: half a pair cut would lose a text
    if (f && cuttable(f) && cuttable(n)) partnerCut.set(n, f)
  }
  const cutTo = to.filter(
    (n) => !n.decoration && (partnerCut.has(n) || (!pairs.has(n.sourceId) && cuttable(n))),
  )
  const partners = new Set(partnerCut.values())
  const cutFrom = from.filter(
    (n) => !n.decoration && (partners.has(n) || (!paired.has(n) && cuttable(n))),
  )
  const piecesOf = new Map<RenderNode, TextPiece[]>()
  let count = 0
  for (const n of [...cutTo, ...cutFrom]) {
    const pieces = textPieces(textOf(n)!, unit, measure)
    piecesOf.set(n, pieces)
    count += pieces.length
  }
  if (!cutTo.length || !cutFrom.length || count > MAX_MORPH_PIECES) return null
  const taken = new Set<TextPiece>()
  const plan: WordPlan = { to: new Map(), gone: new Map() }
  for (const n of cutTo) {
    const pieces = piecesOf.get(n)!
    const f = partnerCut.get(n)
    const own = f ? pairPieces(piecesOf.get(f)!, pieces).fromOf : pieces.map(() => null)
    plan.to.set(n, {
      pieces,
      from: own.map((i) => {
        if (i == null) return null
        const piece = piecesOf.get(f!)![i]!
        taken.add(piece)
        return { node: f!, piece }
      }),
    })
  }
  // what a shape's own partner did not have may be elsewhere on the slide left
  const spare = new Map<string, Array<{ node: RenderNode; piece: TextPiece }>>()
  for (const node of cutFrom)
    for (const piece of piecesOf.get(node)!) {
      if (taken.has(piece)) continue
      const q = spare.get(piece.key)
      if (q) q.push({ node, piece })
      else spare.set(piece.key, [{ node, piece }])
    }
  for (const n of cutTo) {
    const entry = plan.to.get(n)!
    entry.from = entry.from.map((src, i) => {
      if (src) return src
      const found = spare.get(entry.pieces[i]!.key)?.shift() ?? null
      if (found) taken.add(found.piece)
      return found
    })
  }
  for (const node of cutFrom)
    plan.gone.set(
      node,
      piecesOf.get(node)!.filter((p) => !taken.has(p)),
    )
  return plan
}
