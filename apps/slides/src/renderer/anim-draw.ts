/**
 * Drawing side of the behaviour-driven animation effects: the reveal filters of
 * <p:animEffect> as clip paths, and the colour effects as a recoloured copy of the node.
 */
import type { RenderFill, RenderNode, ShapeRenderNode } from '@genoffice/pptx-render'
import type { AnimTint, NodeAnimState } from './animation-play'

interface Rect {
  x: number
  y: number
  w: number
  h: number
}

/** The canvas calls a clip path needs. */
export interface PathSink {
  rect(x: number, y: number, w: number, h: number): void
  moveTo(x: number, y: number): void
  lineTo(x: number, y: number): void
  arc(x: number, y: number, r: number, a0: number, a1: number): void
  closePath(): void
}

type Mask = NonNullable<NodeAnimState['masks']>[number]

const BLINDS = 6
const CHECKER = 6
const BARS = 40
const DISSOLVE_COLS = 24
const DISSOLVE_ROWS = 16
const STRIPS = 12

/** Fixed pseudo-random order: the same bars and blocks come in the same order on every frame and in every window. */
function shuffled(n: number): number[] {
  const order = Array.from({ length: n }, (_, i) => i)
  let seed = 0x2545f491
  for (let i = n - 1; i > 0; i--) {
    seed = (Math.imul(seed, 1664525) + 1013904223) >>> 0
    const j = seed % (i + 1)
    ;[order[i], order[j]] = [order[j]!, order[i]!]
  }
  return order
}
const BAR_RANK = shuffled(BARS)
const BLOCK_RANK = shuffled(DISSOLVE_COLS * DISSOLVE_ROWS)

function polygon(ctx: PathSink, pts: Array<[number, number]>): void {
  pts.forEach(([x, y], i) => (i ? ctx.lineTo(x, y) : ctx.moveTo(x, y)))
  ctx.closePath()
}

function pie(ctx: PathSink, cx: number, cy: number, r: number, a0: number, a1: number): void {
  if (a1 - a0 >= Math.PI * 2) {
    ctx.moveTo(cx + r, cy)
    ctx.arc(cx, cy, r, 0, Math.PI * 2)
  } else {
    ctx.moveTo(cx, cy)
    ctx.arc(cx, cy, r, a0, a1)
  }
  ctx.closePath()
}

/**
 * The part of `r` a filter has brought in at `t` (pieces never overlap). Returns true
 * when the pieces drawn are instead the part still to come: the shapes that close in
 * from the edge.
 */
function revealed(ctx: PathSink, filter: string, t: number, r: Rect): boolean {
  const [, name = filter, arg = ''] = /^(\w+)\((\w+)\)$/.exec(filter) ?? []
  const cx = r.x + r.w / 2
  const cy = r.y + r.h / 2
  const inward = arg === 'in'
  const k = inward ? 1 - t : t
  switch (name) {
    case 'wipe':
      if (arg === 'up') ctx.rect(r.x, r.y + r.h * (1 - t), r.w, r.h * t)
      else if (arg === 'down') ctx.rect(r.x, r.y, r.w, r.h * t)
      else if (arg === 'right') ctx.rect(r.x, r.y, r.w * t, r.h)
      else ctx.rect(r.x + r.w * (1 - t), r.y, r.w * t, r.h)
      return false
    case 'blinds':
      for (let i = 0; i < BLINDS; i++) {
        if (arg === 'vertical') ctx.rect(r.x + (i * r.w) / BLINDS, r.y, (r.w / BLINDS) * t, r.h)
        else ctx.rect(r.x, r.y + (i * r.h) / BLINDS, r.w, (r.h / BLINDS) * t)
      }
      return false
    case 'checkerboard': {
      const cw = r.w / CHECKER
      const ch = r.h / CHECKER
      for (let row = 0; row < CHECKER; row++) {
        // every other line starts half a square early
        for (let col = row % 2 ? -1 : 0; col < CHECKER; col++) {
          const shift = row % 2 ? 0.5 : 0
          if (arg === 'down') ctx.rect(r.x + row * cw, r.y + (col + shift) * ch, cw, ch * t)
          else ctx.rect(r.x + (col + shift) * cw, r.y + row * ch, cw * t, ch)
        }
      }
      return false
    }
    case 'randombar':
      for (let i = 0; i < BARS; i++) {
        if (BAR_RANK[i]! >= t * BARS) continue
        if (arg === 'vertical') ctx.rect(r.x + (i * r.w) / BARS, r.y, r.w / BARS, r.h)
        else ctx.rect(r.x, r.y + (i * r.h) / BARS, r.w, r.h / BARS)
      }
      return false
    case 'dissolve': {
      const bw = r.w / DISSOLVE_COLS
      const bh = r.h / DISSOLVE_ROWS
      for (let i = 0; i < BLOCK_RANK.length; i++) {
        if (BLOCK_RANK[i]! >= t * BLOCK_RANK.length) continue
        ctx.rect(r.x + (i % DISSOLVE_COLS) * bw, r.y + Math.floor(i / DISSOLVE_COLS) * bh, bw, bh)
      }
      return false
    }
    case 'strips': {
      const fromRight = arg.endsWith('Left')
      const fromBottom = arg.startsWith('up')
      const sh = r.h / STRIPS
      for (let i = 0; i < STRIPS; i++) {
        const w = Math.min(1, Math.max(0, 2 * t - i / STRIPS)) * r.w
        const row = fromBottom ? STRIPS - 1 - i : i
        ctx.rect(fromRight ? r.x + r.w - w : r.x, r.y + row * sh, w, sh)
      }
      return false
    }
    case 'barn': {
      const vertical = arg.endsWith('Vertical')
      const band = (vertical ? r.w : r.h) * (arg.startsWith('in') ? 1 - t : t)
      if (vertical) ctx.rect(cx - band / 2, r.y, band, r.h)
      else ctx.rect(r.x, cy - band / 2, r.w, band)
      return arg.startsWith('in')
    }
    case 'circle':
      pie(ctx, cx, cy, (Math.hypot(r.w, r.h) / 2) * k, 0, Math.PI * 2)
      return inward
    case 'box':
      ctx.rect(cx - (r.w * k) / 2, cy - (r.h * k) / 2, r.w * k, r.h * k)
      return inward
    case 'diamond':
      polygon(ctx, [
        [cx, cy - r.h * k],
        [cx + r.w * k, cy],
        [cx, cy + r.h * k],
        [cx - r.w * k, cy],
      ])
      return inward
    case 'plus': {
      const a = (r.w * k) / 2
      const b = (r.h * k) / 2
      const l = r.x
      const rt = r.x + r.w
      const tp = r.y
      const bt = r.y + r.h
      polygon(ctx, [
        [cx - a, tp],
        [cx + a, tp],
        [cx + a, cy - b],
        [rt, cy - b],
        [rt, cy + b],
        [cx + a, cy + b],
        [cx + a, bt],
        [cx - a, bt],
        [cx - a, cy + b],
        [l, cy + b],
        [l, cy - b],
        [cx - a, cy - b],
      ])
      return inward
    }
    case 'wedge':
      pie(ctx, cx, cy, Math.hypot(r.w, r.h), -Math.PI / 2 - Math.PI * t, -Math.PI / 2 + Math.PI * t)
      return false
    case 'wheel': {
      const spokes = Math.max(1, Number(arg) || 1)
      const span = (Math.PI * 2) / spokes
      for (let i = 0; i < spokes; i++) {
        const a0 = -Math.PI / 2 + i * span
        pie(ctx, cx, cy, Math.hypot(r.w, r.h), a0, a0 + span * t)
      }
      return false
    }
    default:
      ctx.rect(r.x, r.y, r.w, r.h)
      return false
  }
}

/**
 * Clip path for the reveal filters in force over a target's box. Returns the fill rule
 * the path must be clipped with. Only the first filter is drawn: PowerPoint's presets
 * carry one each.
 */
export function drawAnimMask(ctx: PathSink, masks: Mask[], box: Rect): 'nonzero' | 'evenodd' {
  const mask = masks[0]!
  // a filter fully run in either direction needs no pieces
  const t = Math.min(1, Math.max(0, mask.t))
  const rest = revealed(ctx, mask.filter, t, box)
  if (rest === mask.out) return 'nonzero'
  // the other side of the pieces: an outer frame around them, cut by the even-odd rule
  const pad = box.w + box.h
  ctx.rect(box.x - pad, box.y - pad, box.w + 2 * pad, box.h + 2 * pad)
  return 'evenodd'
}

// ── Colour effects ──────────────────────────────────────────────────────

interface Rgba {
  r: number
  g: number
  b: number
  a: number
}

function parseColor(c: string): Rgba | null {
  const hex = /^#([0-9a-f]{3,8})$/i.exec(c)?.[1]
  if (hex && (hex.length === 6 || hex.length === 8)) {
    const n = (i: number) => parseInt(hex.slice(i, i + 2), 16)
    return { r: n(0), g: n(2), b: n(4), a: hex.length === 8 ? n(6) / 255 : 1 }
  }
  if (hex && hex.length === 3) {
    const n = (i: number) => parseInt(hex[i]! + hex[i]!, 16)
    return { r: n(0), g: n(1), b: n(2), a: 1 }
  }
  const m = /^rgba?\(\s*([\d.]+)[\s,]+([\d.]+)[\s,]+([\d.]+)(?:[\s,/]+([\d.]+))?\s*\)$/i.exec(c)
  return m ? { r: +m[1]!, g: +m[2]!, b: +m[3]!, a: m[4] === undefined ? 1 : +m[4] } : null
}

function toHsl({ r, g, b }: Rgba): [number, number, number] {
  const [x, y, z] = [r / 255, g / 255, b / 255]
  const max = Math.max(x, y, z)
  const min = Math.min(x, y, z)
  const l = (max + min) / 2
  const d = max - min
  if (d === 0) return [0, 0, l]
  const s = d / (1 - Math.abs(2 * l - 1))
  const h = max === x ? ((y - z) / d) % 6 : max === y ? (z - x) / d + 2 : (x - y) / d + 4
  return [(h * 60 + 360) % 360, s, l]
}

function fromHsl(h: number, s: number, l: number): [number, number, number] {
  const c = (1 - Math.abs(2 * l - 1)) * s
  const x = c * (1 - Math.abs(((h / 60) % 2) - 1))
  const m = l - c / 2
  const [r, g, b] =
    h < 60
      ? [c, x, 0]
      : h < 120
        ? [x, c, 0]
        : h < 180
          ? [0, c, x]
          : h < 240
            ? [0, x, c]
            : h < 300
              ? [x, 0, c]
              : [c, 0, x]
  return [(r + m) * 255, (g + m) * 255, (b + m) * 255]
}

const clamp01 = (v: number) => Math.min(1, Math.max(0, v))

/** A colour after one tint: a turn in HSL, then a blend toward a fixed colour. */
export function tintColor(color: string, tint: AnimTint): string {
  const c = parseColor(color)
  if (!c) return color
  let [r, g, b] = [c.r, c.g, c.b]
  if (tint.hsl) {
    const [h, s, l] = toHsl(c)
    ;[r, g, b] = fromHsl(
      (((h + tint.hsl[0]) % 360) + 360) % 360,
      clamp01(s + tint.hsl[1]),
      clamp01(l + tint.hsl[2]),
    )
  }
  const to = tint.to && parseColor(tint.to.rgb.startsWith('#') ? tint.to.rgb : `#${tint.to.rgb}`)
  if (tint.to && to) {
    const t = clamp01(tint.to.t)
    r += (to.r - r) * t
    g += (to.g - g) * t
    b += (to.b - b) * t
  }
  const ch = (v: number) => Math.round(Math.min(255, Math.max(0, v)))
  return c.a < 1
    ? `rgba(${ch(r)}, ${ch(g)}, ${ch(b)}, ${c.a})`
    : `#${[r, g, b].map((v) => ch(v).toString(16).padStart(2, '0')).join('')}`
}

const tintAll = (color: string, tints: AnimTint[]): string =>
  tints.reduce((c, tint) => tintColor(c, tint), color)

function tintFill(fill: RenderFill, tint: AnimTint): RenderFill {
  if (fill.kind === 'solid') return { ...fill, color: tintColor(fill.color, tint) }
  if (fill.kind === 'gradient') {
    return { ...fill, stops: fill.stops.map((s) => ({ ...s, color: tintColor(s.color, tint) })) }
  }
  if (fill.kind === 'pattern') {
    return { ...fill, fg: tintColor(fill.fg, tint), bg: tintColor(fill.bg, tint) }
  }
  // a fill colour effect turns an unfilled shape solid, as its fill.type set says
  if (fill.kind === 'none' && tint.to) return { kind: 'solid', color: tintColor('#ffffff', tint) }
  return fill
}

/**
 * The node as a colour effect shows it: fill, line and text of shapes and text boxes
 * (group members included). Pictures, tables and charts keep their colours.
 */
export function tintNode(
  node: RenderNode,
  colors: NonNullable<NodeAnimState['colors']>,
): RenderNode {
  if (node.type === 'group') {
    return { ...node, children: node.children.map((child) => tintNode(child, colors)) }
  }
  if (node.type !== 'shape' && node.type !== 'text') return node
  const shape = node as ShapeRenderNode
  const out: ShapeRenderNode = { ...shape }
  // an effect that colours the text too (Grow With Color, Color Reveal) is a text effect: on a
  // text box it colours the letters and does not give the box a fill it never had
  const textEffect = !!colors.text && shape.fill.kind === 'none' && !!shape.text
  if (colors.fill && !textEffect) out.fill = colors.fill.reduce(tintFill, shape.fill)
  if (colors.stroke && shape.stroke) {
    out.stroke = { ...shape.stroke, color: tintAll(shape.stroke.color, colors.stroke) }
  }
  if (colors.text && shape.text) {
    const tints = colors.text
    out.text = {
      ...shape.text,
      lines: shape.text.lines.map((line) => ({
        ...line,
        runs: line.runs.map((run) => ({ ...run, color: tintAll(run.color, tints) })),
      })),
    }
  }
  return out
}

/**
 * A node drawn with the font style an effect gives its text: weight, slant, underline and
 * family are taken as they are, and a size is the whole block scaled from the side its
 * lines are set against and about its middle line (the lines are not broken again).
 */
export function restyleText(
  node: RenderNode,
  style: NonNullable<NodeAnimState['text']>,
  /** only this paragraph of the text (0-based): the block is then that paragraph's lines */
  para?: number,
): RenderNode {
  if (node.type === 'group') {
    return { ...node, children: node.children.map((child) => restyleText(child, style)) }
  }
  if (node.type !== 'shape' && node.type !== 'text') return node
  const shape = node as ShapeRenderNode
  if (!shape.text?.lines.length) return node
  const all = shape.text.lines
  // a line that does not start a paragraph belongs to the one before it
  let at = -1
  const paraOf = all.map((line, i) => (line.paraStart === false && i > 0 ? at : ++at))
  const lines = para == null ? all : all.filter((_, i) => paraOf[i] === para)
  if (!lines.length) return node
  const k = style.size ?? 1
  const runs = lines.flatMap((line) => line.runs)
  const left = Math.min(...runs.map((r) => r.x))
  const right = Math.max(...runs.map((r) => r.x + r.widthPx))
  // text grows from the side it is set against: its left for left-aligned text, and so on
  const align = lines[0]!.align
  const cx = !runs.length
    ? 0
    : align === 'center'
      ? (left + right) / 2
      : align === 'right'
        ? right
        : left
  const last = lines[lines.length - 1]!
  const cy = (lines[0]!.top + last.top + last.height) / 2
  const restyled = (line: (typeof all)[number]): (typeof all)[number] => ({
    ...line,
    top: cy + (line.top - cy) * k,
    height: line.height * k,
    runs: line.runs.map((run) => ({
      ...run,
      x: cx + (run.x - cx) * k,
      baselineY: cy + (run.baselineY - cy) * k,
      fontSizePx: run.fontSizePx * k,
      widthPx: run.widthPx * k,
      ...(style.bold != null ? { bold: style.bold } : {}),
      ...(style.italic != null ? { italic: style.italic } : {}),
      ...(style.underline != null ? { underline: style.underline } : {}),
      ...(style.font ? { fontFamily: style.font } : {}),
    })),
  })
  return {
    ...shape,
    text: {
      ...shape.text,
      // grown text is drawn in a wider band than its paragraph's own: the other paragraphs
      // must not show through it, so they are left out of this drawing
      lines: all.map((line, i) =>
        para != null && paraOf[i] !== para
          ? k !== 1
            ? { ...line, runs: [] }
            : line
          : restyled(line),
      ),
    },
  } as ShapeRenderNode
}

/** The shape with none of its text: what is drawn under a paragraph whose letters are drawn apart. */
export function withoutText(node: RenderNode): RenderNode {
  if (node.type !== 'shape' && node.type !== 'text') return node
  const shape = node as ShapeRenderNode
  if (!shape.text) return node
  return {
    ...shape,
    text: { ...shape.text, lines: shape.text.lines.map((line) => ({ ...line, runs: [] })) },
  } as ShapeRenderNode
}

/** The text alone, with nothing of the shape behind it: no fill, line, shading, depth or shadow. */
export function lettersOnly(node: RenderNode): RenderNode {
  if (node.type !== 'shape' && node.type !== 'text') return node
  const shape = node as ShapeRenderNode
  return {
    ...shape,
    fill: { kind: 'none' },
    fillOverlay: undefined,
    stroke: undefined,
    shadePathData: undefined,
    extrusion: undefined,
    shadow: undefined,
    glow: undefined,
  } as ShapeRenderNode
}
