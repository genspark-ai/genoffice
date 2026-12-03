/**
 * The text of an animated shape as its effects need it: cut into the letters or words
 * a build plays one by one, and set again in the lines a font-style effect breaks it into.
 */
import type {
  GlyphRun,
  RenderNode,
  RenderTextLayout,
  ShapeRenderNode,
  TextLine,
} from '@genoffice/pptx-render'
import type { AnimTextVariant } from '../shared/ipc'
import type { NodeAnimState } from './animation-play'
import {
  MAX_ANIM_PIECES,
  buildSlots,
  canCutLayout,
  lineParagraphs,
  textPieces,
  type MeasureRun,
} from '../shared/text-pieces'

export { MAX_ANIM_PIECES, buildSlots, lineParagraphs }

type TextStyle = NonNullable<NodeAnimState['text']>

export interface AnimPiece {
  line: number
  /** the piece's letters, with the bullet of its line when it is the line's first */
  runs: GlyphRun[]
  /** where it sits, in the shape's own unturned frame (slide px) */
  box: { x: number; y: number; w: number; h: number }
}

export const animTextOf = (node: RenderNode): RenderTextLayout | undefined =>
  node.type === 'shape' || node.type === 'text' ? (node as ShapeRenderNode).text : undefined

export const canCutText = (node: RenderNode): boolean => canCutLayout(animTextOf(node), node.box)

/**
 * The letters or words of a node's text in reading order, of one paragraph when `para`
 * is given. A bullet is not a piece of its own: it comes and goes with the first one.
 */
export function animPieces(
  node: RenderNode,
  unit: 'letter' | 'word',
  para?: number,
  measure?: MeasureRun,
): AnimPiece[] {
  const text = animTextOf(node)
  if (!text) return []
  const paraOf = lineParagraphs(text.lines)
  const out: AnimPiece[] = []
  let bullets: GlyphRun[] = []
  let bulletLine = -1
  for (const p of textPieces(text, unit === 'letter' ? 'char' : 'word', measure)) {
    if (para != null && paraOf[p.line] !== para) continue
    if (p.run.isBullet) {
      if (bulletLine !== p.line) bullets = []
      bullets.push(p.run)
      bulletLine = p.line
      continue
    }
    const runs = bulletLine === p.line ? [...bullets, p.run] : [p.run]
    bullets = []
    bulletLine = -1
    const line = text.lines[p.line]!
    out.push({
      line: p.line,
      runs,
      box: {
        x: node.box.x + text.insets.l + p.run.x,
        y: node.box.y + text.insets.t + line.top,
        w: p.run.widthPx,
        h: line.height,
      },
    })
  }
  return out
}

/** A node showing only the given runs of one line of its text, with no body behind them. */
export function pieceNode(node: RenderNode, line: number, runs: GlyphRun[]): RenderNode {
  const shape = node as ShapeRenderNode
  const text = shape.text!
  return {
    ...shape,
    fill: { kind: 'none' },
    stroke: undefined,
    text: { ...text, lines: text.lines.map((l, i) => ({ ...l, runs: i === line ? runs : [] })) },
  } as ShapeRenderNode
}

const changesLayout = (s: TextStyle | undefined): boolean =>
  !!s && (s.bold != null || s.italic != null || !!s.font || (s.size ?? 1) !== 1)

/** The layout made for a style: the same weight, slant and family, at the nearest size not past the style's own. */
function variantFor(
  style: TextStyle,
  variants: readonly AnimTextVariant[] | undefined,
): AnimTextVariant | undefined {
  const k = style.size ?? 1
  let best: AnimTextVariant | undefined
  for (const v of variants ?? []) {
    if (v.bold !== style.bold || v.italic !== style.italic || (v.font ?? '') !== (style.font ?? ''))
      continue
    if (Math.abs(v.size - 1) > Math.abs(k - 1) + 1e-6 || (v.size - 1) * (k - 1) < 0) continue
    if (!best || Math.abs(v.size - 1) > Math.abs(best.size - 1)) best = v
  }
  return best
}

interface Block {
  lines: TextLine[]
  /** from the block's first line to where the next paragraph starts */
  extent: number
}

function blocksOf(lines: readonly TextLine[]): Block[] {
  const paraOf = lineParagraphs(lines)
  const blocks: Block[] = []
  lines.forEach((line, i) => {
    if (paraOf[i] === blocks.length) blocks.push({ lines: [], extent: 0 })
    blocks[paraOf[i]!]!.lines.push(line)
  })
  blocks.forEach((b, p) => {
    const next = blocks[p + 1]?.lines[0]
    const last = b.lines[b.lines.length - 1]!
    b.extent = (next ? next.top : last.top + last.height) - b.lines[0]!.top
  })
  return blocks
}

const withStyle = (run: GlyphRun, style: TextStyle): GlyphRun => ({
  ...run,
  ...(style.underline != null ? { underline: style.underline } : {}),
})

/**
 * The text with the paragraphs `styleOf` names set in their effect's font style: each
 * takes the lines of the layout made for that style, the paragraphs after it move by what
 * it gained, and the whole keeps its anchor. Null when a style has no layout to take
 * (the caller then draws the old lines restyled, unbroken).
 */
export function reflowText(
  text: RenderTextLayout,
  styleOf: (para: number) => { style: TextStyle; variants?: AnimTextVariant[] } | undefined,
): RenderTextLayout | null {
  if (text.vert || text.txWarp || text.columns || !text.lines.length) return null
  const plain = blocksOf(text.lines)
  const out: TextLine[] = []
  let shift = 0
  let changed = false
  for (let p = 0; p < plain.length; p++) {
    const block = plain[p]!
    const top = block.lines[0]!.top + shift
    const re = styleOf(p)
    if (!re || !changesLayout(re.style)) {
      for (const line of block.lines) {
        out.push({
          ...line,
          top: line.top + shift,
          runs: line.runs.map((r) => ({
            ...(re ? withStyle(r, re.style) : r),
            baselineY: r.baselineY + shift,
          })),
        })
      }
      continue
    }
    const variant = variantFor(re.style, re.variants)
    const styled = variant && blocksOf(variant.lines)[p]
    if (!variant || !styled) return null
    changed = true
    // the rest of the way to the style's own size is a plain scale from the block's start
    const r = (re.style.size ?? 1) / variant.size
    const from = styled.lines[0]!.top
    const align = styled.lines[0]!.align
    for (const line of styled.lines) {
      const xs = line.runs.flatMap((g) => [g.x, g.x + g.widthPx])
      const ox = !xs.length
        ? 0
        : align === 'center'
          ? (Math.min(...xs) + Math.max(...xs)) / 2
          : align === 'right'
            ? Math.max(...xs)
            : Math.min(...xs)
      out.push({
        ...line,
        top: top + (line.top - from) * r,
        height: line.height * r,
        runs: line.runs.map((g) => ({
          ...withStyle(g, re.style),
          x: ox + (g.x - ox) * r,
          baselineY: top + (g.baselineY - from) * r,
          fontSizePx: g.fontSizePx * r,
          widthPx: g.widthPx * r,
        })),
      })
    }
    shift += styled.extent * r - block.extent
  }
  if (!changed) return { ...text, lines: out }
  const lift = text.anchor === 'middle' ? shift / 2 : text.anchor === 'bottom' ? shift : 0
  return {
    ...text,
    contentHeight: text.contentHeight + shift,
    lines: lift
      ? out.map((line) => ({
          ...line,
          top: line.top - lift,
          runs: line.runs.map((g) => ({ ...g, baselineY: g.baselineY - lift })),
        }))
      : out,
  }
}

/**
 * Pieces each in its own font style, kept on their lines: a piece made wider pushes the
 * rest of its line along (from the side the line is set against). `widen` is how much
 * wider a run is in a style than in its own, the size apart.
 */
export function restylePieces(
  node: RenderNode,
  pieces: readonly AnimPiece[],
  styles: ReadonlyArray<TextStyle | undefined>,
  widen: (run: GlyphRun, style: TextStyle) => number,
): AnimPiece[] {
  const lines = animTextOf(node)?.lines ?? []
  const gained = new Map<number, number>()
  const placed = pieces.map((piece, i) => {
    const style = styles[i]
    const before = gained.get(piece.line) ?? 0
    if (!style)
      return { piece: { ...piece, box: { ...piece.box, x: piece.box.x + before } }, before }
    const k = style.size ?? 1
    const own = piece.runs[piece.runs.length - 1]!
    const f = k * (changesLayout({ ...style, size: 1 }) ? widen(own, style) : 1)
    const runs = piece.runs.map((run) =>
      run === own
        ? {
            ...withStyle(run, style),
            fontSizePx: run.fontSizePx * k,
            widthPx: run.widthPx * f,
            ...(style.bold != null ? { bold: style.bold } : {}),
            ...(style.italic != null ? { italic: style.italic } : {}),
            ...(style.font ? { fontFamily: style.font } : {}),
          }
        : run,
    )
    gained.set(piece.line, before + own.widthPx * (f - 1))
    return {
      piece: {
        ...piece,
        runs,
        box: { ...piece.box, x: piece.box.x + before, w: piece.box.w * f },
      },
      before,
    }
  })
  return placed.map(({ piece, before }) => {
    const align = lines[piece.line]?.align
    const all = gained.get(piece.line) ?? 0
    const dx = before - (align === 'center' ? all / 2 : align === 'right' ? all : 0)
    return {
      ...piece,
      box: { ...piece.box, x: piece.box.x - before + dx },
      runs: piece.runs.map((run) => ({ ...run, x: run.x + dx })),
    }
  })
}
