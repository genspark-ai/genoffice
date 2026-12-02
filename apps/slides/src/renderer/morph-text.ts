/**
 * Morph by Words / Characters: the text of two paired shapes cut into pieces, and the
 * pieces of the slide entered matched to those of the slide left, so each travels on its own.
 */
import type {
  GlyphRun,
  RenderNode,
  RenderSlide,
  RenderTextLayout,
  ShapeRenderNode,
} from '@genoffice/pptx-render'

import {
  textPieces,
  type MeasureRun,
  type MorphTextUnit,
  type TextPiece,
} from '../shared/text-pieces'

export { textPieces, type MeasureRun, type MorphTextUnit, type TextPiece }

/** More pieces than this and the text is moved whole: a page of small print by character is thousands of nodes */
export const MAX_MORPH_PIECES = 400

/**
 * Which piece of the slide left each piece of the slide entered comes from. Pieces that say
 * the same pair in order, counted from the end: when one slide has more of them, it is its
 * first ones that have no partner. The rest of either side has no partner.
 */
export function pairPieces(
  from: readonly TextPiece[],
  to: readonly TextPiece[],
): { fromOf: Array<number | null>; leaving: number[] } {
  const stacks = new Map<string, number[]>()
  from.forEach((p, i) => {
    const q = stacks.get(p.key)
    if (q) q.push(i)
    else stacks.set(p.key, [i])
  })
  const fromOf: Array<number | null> = to.map(() => null)
  for (let i = to.length - 1; i >= 0; i--) fromOf[i] = stacks.get(to[i]!.key)?.pop() ?? null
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
  from: RenderSlide,
  to: RenderSlide,
  pairs: Map<string, RenderNode>,
  unit: MorphTextUnit,
  measure?: MeasureRun,
): WordPlan | null {
  const paired = new Set(pairs.values())
  const partnerCut = new Map<RenderNode, RenderNode>()
  for (const n of to.nodes) {
    const f = pairs.get(n.sourceId)
    // a pair is cut only when both its texts can be: half a pair cut would lose a text
    if (f && cuttable(f) && cuttable(n)) partnerCut.set(n, f)
  }
  const cutTo = to.nodes.filter(
    (n) => !n.decoration && (partnerCut.has(n) || (!pairs.has(n.sourceId) && cuttable(n))),
  )
  const partners = new Set(partnerCut.values())
  const cutFrom = from.nodes.filter(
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
