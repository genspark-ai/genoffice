/**
 * Layout containers: `row` and `column` elements whose children carry no
 * position. The page is expanded into the flat, absolutely placed elements
 * the parser and builder already take, with every text child measured by the
 * same layout engine the landed slide renders from, so the author never
 * estimates a text height or adds up the boxes of a card.
 */
import { openPptx } from '@genoffice/pptx-engine'
import { HeuristicMetrics, type FontMetricsProvider } from '@genoffice/pptx-render'
import {
  buildPagePptx,
  CONTAINER_MAX_DEPTH,
  ELEMENT_NAME_KEY,
  parsePageSpecObject,
  SPEC_CANVAS_H,
  SPEC_CANVAS_W,
  type SlideSizeEmu,
} from './page-spec'

export interface LayoutEnv {
  canvasW?: number
  canvasH?: number
  slideSize?: SlideSizeEmu
  fontMetrics?: FontMetricsProvider
}

type Raw = Record<string, unknown>

const MAX_SPACE_PX = 400
const DEFAULT_GAP_PX = 12
const DEFAULT_CARD_PADDING_PX = 20
/** A child with no height of its own and no spare room to fill still has to show. */
const MIN_FILL_PX = 40
/** The scratch page the text is measured on takes this many boxes at a time. */
const MEASURE_BATCH = 100
const BOX_STYLE = ['fill', 'gradient', 'stroke', 'radius', 'shadow', 'glow'] as const

interface Node {
  raw: Raw
  name: string
  kind: 'row' | 'column' | 'text' | 'leaf'
  children: Node[]
  gap: number
  /** the space before this child, in place of its container's gap */
  gapBefore?: number
  padX: number
  padY: number
  fixedW?: number
  fixedH?: number
  flex: number
  /** no height of its own: takes the room its container has left */
  fills: boolean
  x: number
  y: number
  w: number
  h: number
  natural: number
}

function record(v: unknown): Raw {
  return v && typeof v === 'object' && !Array.isArray(v) ? (v as Raw) : {}
}

function num(v: unknown): number | undefined {
  const n = typeof v === 'string' && v.trim() ? Number(v) : v
  return typeof n === 'number' && Number.isFinite(n) ? n : undefined
}

function space(v: unknown, dflt: number): number {
  const n = num(v)
  return n === undefined ? dflt : Math.min(Math.max(n, 0), MAX_SPACE_PX)
}

function isContainer(raw: Raw): boolean {
  return (raw.type === 'row' || raw.type === 'column') && Array.isArray(raw.children)
}

function toNode(raw: Raw, name: string, depth: number): Node {
  const container = depth < CONTAINER_MAX_DEPTH && isContainer(raw)
  const boxed = BOX_STYLE.some((k) => k !== 'radius' && raw[k] != null)
  const pad = Array.isArray(raw.padding) ? raw.padding : [raw.padding, raw.padding]
  const dfltPad = container && boxed ? DEFAULT_CARD_PADDING_PX : 0
  const kind = container
    ? (raw.type as 'row' | 'column')
    : raw.type === 'text' && raw.vertical !== true
      ? 'text'
      : 'leaf'
  const fixedW = num(raw.w)
  const fixedH = num(raw.h)
  return {
    raw,
    name,
    kind,
    children: container
      ? (raw.children as unknown[]).map((c, k) => toNode(record(c), `${name}.${k}`, depth + 1))
      : [],
    gap: container ? space(raw.gap, DEFAULT_GAP_PX) : 0,
    ...(num(raw.gapBefore) !== undefined ? { gapBefore: space(raw.gapBefore, 0) } : {}),
    padX: container ? space(pad[0], dfltPad) : 0,
    padY: container ? space(pad[1], dfltPad) : 0,
    ...(fixedW !== undefined && fixedW > 0 ? { fixedW } : {}),
    ...(fixedH !== undefined && fixedH > 0 ? { fixedH } : {}),
    flex: Math.min(Math.max(num(raw.flex) ?? 1, 0.1), 100),
    fills: !container && kind === 'leaf' && !(fixedH !== undefined && fixedH > 0),
    x: 0,
    y: 0,
    w: 0,
    h: 0,
    natural: 0,
  }
}

function gapBefore(node: Node, k: number): number {
  return k === 0 ? 0 : (node.children[k]!.gapBefore ?? node.gap)
}

function gapsOf(node: Node): number {
  return node.children.reduce((sum, _c, k) => sum + gapBefore(node, k), 0)
}

function setWidths(node: Node, w: number): void {
  node.w = Math.max(1, Math.floor(w))
  const inner = Math.max(1, node.w - 2 * node.padX)
  if (node.kind === 'column') {
    for (const c of node.children) setWidths(c, Math.min(c.fixedW ?? inner, inner))
  } else if (node.kind === 'row') {
    const gaps = gapsOf(node)
    const room = Math.max(0, inner - gaps)
    const fixedKids = node.children.filter((c) => c.fixedW)
    const fixed = fixedKids.reduce((sum, c) => sum + c.fixedW!, 0)
    // Given widths that do not fit shrink in proportion, a flex child counting as an average one.
    const fits = fixed <= room
    const want = (c: Node) => c.fixedW ?? (fits ? 0 : (fixed / fixedKids.length) * c.flex)
    const wanted = node.children.reduce((sum, c) => sum + want(c), 0)
    const shares = node.children.reduce((sum, c) => sum + (c.fixedW ? 0 : c.flex), 0)
    for (const c of node.children) {
      if (!fits) setWidths(c, (room * want(c)) / wanted)
      else setWidths(c, c.fixedW ?? ((room - fixed) * c.flex) / shares)
    }
  }
}

function textNodes(node: Node, out: Node[] = []): Node[] {
  if (node.kind === 'text') out.push(node)
  for (const c of node.children) textNodes(c, out)
  return out
}

interface Measure {
  raw: Raw
  w: number
}

/** Heights the texts need at their widths: built as text boxes one pixel tall, which the builder grows to fit. */
async function measureTexts(
  texts: Measure[],
  env: Required<Pick<LayoutEnv, 'canvasW' | 'canvasH'>> & LayoutEnv,
): Promise<number[]> {
  const heights: number[] = texts.map(() => 1)
  const fontMetrics = env.fontMetrics ?? new HeuristicMetrics()
  for (let from = 0; from < texts.length; from += MEASURE_BATCH) {
    const batch = texts.slice(from, from + MEASURE_BATCH)
    const parsed = parsePageSpecObject(
      {
        elements: batch.map((t) => ({
          ...t.raw,
          x: 0,
          y: 0,
          w: t.w,
          h: 1,
          rot: 0,
          [ELEMENT_NAME_KEY]: undefined,
        })),
      },
      env.canvasW,
      env.canvasH,
    )
    if (!parsed.ok) continue
    const built = await buildPagePptx(
      parsed.spec,
      { fetchImage: async () => null, fontMetrics },
      env.canvasW,
      env.slideSize,
    )
    const opened = await openPptx(built.bytes)
    const emuPerPx = opened.deck.size.cx / env.canvasW
    const boxes = opened.deck.slides[0]?.elements ?? []
    for (const [k, name] of parsed.names.entries()) {
      const box = boxes[k]
      if (box) heights[from + Number(name)] = Math.ceil(box.transform.offset.cy / emuPerPx)
    }
  }
  return heights
}

const SHRINK_STEPS = [1, 0.9, 0.8, 0.7, 0.6, 0.5]
const MIN_SHRUNK_PT = 8

function scaledText(raw: Raw, scale: number): Raw {
  if (scale === 1 || !Array.isArray(raw.paragraphs)) return raw
  return {
    ...raw,
    paragraphs: raw.paragraphs.map((p) => {
      const para = record(p)
      if (!Array.isArray(para.runs)) return para
      return {
        ...para,
        runs: para.runs.map((r) => {
          const run = record(r)
          const size = num(run.sizePt)
          return size === undefined
            ? run
            : { ...run, sizePt: Math.max(MIN_SHRUNK_PT, Math.round(size * scale)) }
        }),
      }
    }),
  }
}

/**
 * `"fit":"shrink"`: the text keeps the lines it has on a page-wide box. Its
 * sizes come down a step at a time until its own width holds it without one
 * more wrap (a hero number in a narrow card, a one-line title). Half size is
 * the floor: under it the number is no longer the page's hero, so it wraps.
 */
async function shrinkToFit(
  texts: Node[],
  env: Required<Pick<LayoutEnv, 'canvasW' | 'canvasH'>> & LayoutEnv,
): Promise<void> {
  const fitted = texts.filter((n) => n.raw.fit === 'shrink')
  if (fitted.length === 0) return
  const heights = await measureTexts(
    fitted.flatMap((n) =>
      SHRINK_STEPS.flatMap((scale) => {
        const raw = scaledText(n.raw, scale)
        return [
          { raw, w: n.w },
          { raw, w: env.canvasW },
        ]
      }),
    ),
    env,
  )
  for (const [i, node] of fitted.entries()) {
    const at = (step: number) => (i * SHRINK_STEPS.length + step) * 2
    const fits = SHRINK_STEPS.findIndex(
      (_s, step) => heights[at(step)]! <= heights[at(step) + 1]! + 1,
    )
    node.raw = scaledText(node.raw, SHRINK_STEPS[fits < 0 ? SHRINK_STEPS.length - 1 : fits]!)
  }
}

function setNatural(node: Node, measured: Map<Node, number>): number {
  if (node.kind === 'text') {
    node.natural = Math.max(measured.get(node) ?? 1, node.fixedH ?? 0)
  } else if (node.kind === 'leaf') {
    node.natural = node.fixedH ?? MIN_FILL_PX
  } else {
    const kids = node.children.map((c) => setNatural(c, measured))
    const content =
      node.kind === 'column'
        ? kids.reduce((sum, h) => sum + h, 0) + gapsOf(node)
        : Math.max(0, ...kids)
    node.natural = Math.max(content + 2 * node.padY, node.fixedH ?? 0)
  }
  return node.natural
}

const SHIFT = { top: 0, left: 0, middle: 0.5, center: 0.5, bottom: 1, right: 1 } as const

function shift(v: unknown): number {
  return typeof v === 'string' && v in SHIFT ? SHIFT[v as keyof typeof SHIFT] : 0
}

function place(node: Node, x: number, y: number, h: number): void {
  node.x = x
  node.y = y
  node.h = Math.max(1, h)
  const innerH = node.h - 2 * node.padY
  const innerW = node.w - 2 * node.padX
  if (node.kind === 'column') {
    const content = node.children.reduce((sum, c) => sum + c.natural, 0) + gapsOf(node)
    const spare = Math.max(0, innerH - content)
    const fillers = node.children.filter((c) => c.fills).length
    // "spread": the spare height goes between the children, the first and last at the edges
    const between =
      !fillers && node.raw.valign === 'spread' && node.children.length > 1
        ? spare / (node.children.length - 1)
        : 0
    let top = y + node.padY + (fillers || between ? 0 : spare * shift(node.raw.valign))
    for (const [k, c] of node.children.entries()) {
      top += gapBefore(node, k) + (k ? between : 0)
      const ch = c.natural + (c.fills ? spare / fillers : 0)
      place(c, x + node.padX + (innerW - c.w) * shift(node.raw.align), top, ch)
      top += ch
    }
  } else if (node.kind === 'row') {
    let left = x + node.padX
    for (const [k, c] of node.children.entries()) {
      left += gapBefore(node, k)
      const stretches = c.fills || c.kind === 'row' || c.kind === 'column'
      const ch = stretches ? innerH : Math.min(c.natural, innerH)
      place(c, left, y + node.padY + (innerH - ch) * shift(node.raw.valign), ch)
      left += c.w
    }
  }
}

function emit(node: Node, out: Raw[]): void {
  const box = {
    x: Math.round(node.x),
    y: Math.round(node.y),
    w: Math.round(node.w),
    h: Math.round(node.h),
    [ELEMENT_NAME_KEY]: node.name,
  }
  if (node.kind === 'row' || node.kind === 'column') {
    const style = Object.fromEntries(
      BOX_STYLE.filter((k) => node.raw[k] != null).map((k) => [k, node.raw[k]]),
    )
    if ('fill' in style || 'gradient' in style || 'stroke' in style) {
      out.push({ type: 'shape', shape: 'rect', ...style, ...box })
    }
    for (const c of node.children) emit(c, out)
    return
  }
  const { flex: _flex, gapBefore: _gapBefore, fit: _fit, ...rest } = node.raw
  out.push({ ...rest, ...box })
}

/**
 * A page object with its containers expanded; returned as given when it has
 * none. A top-level container needs `x`, `y` and `w`; one without them is left
 * for the parser to report.
 */
export async function expandPageLayout(page: unknown, env: LayoutEnv = {}): Promise<unknown> {
  const root = record(page)
  const elements = Array.isArray(root.elements) ? root.elements.map(record) : []
  const placed = (raw: Raw) =>
    isContainer(raw) &&
    num(raw.x) !== undefined &&
    num(raw.y) !== undefined &&
    (num(raw.w) ?? 0) > 0
  // A text box placed by hand may ask to stay on one line too; it keeps its place and loses size.
  const fitted = (raw: Raw) =>
    raw.type === 'text' && raw.fit === 'shrink' && raw.vertical !== true && (num(raw.w) ?? 0) > 0
  if (!elements.some((raw) => placed(raw) || fitted(raw))) return page

  const full = {
    ...env,
    canvasW: env.canvasW ?? SPEC_CANVAS_W,
    canvasH: env.canvasH ?? SPEC_CANVAS_H,
  }
  const tops = elements.map((raw, i) =>
    placed(raw) || fitted(raw) ? toNode(raw, String(i), 0) : null,
  )
  for (const node of tops) if (node) setWidths(node, node.fixedW!)
  const containers = tops.filter((node): node is Node => node !== null && node.kind !== 'text')
  const texts = containers.flatMap((node) => textNodes(node))
  await shrinkToFit([...texts, ...tops.filter((n): n is Node => n?.kind === 'text')], full)
  const heights = await measureTexts(
    texts.map((n) => ({ raw: n.raw, w: n.w })),
    full,
  )
  const measured = new Map(texts.map((n, i) => [n, heights[i]!]))
  const out: Raw[] = []
  for (const [i, node] of tops.entries()) {
    if (!node) {
      out.push({ ...elements[i]!, [ELEMENT_NAME_KEY]: String(i) })
    } else if (node.kind === 'text') {
      const { fit: _fit, ...rest } = node.raw
      out.push({ ...rest, [ELEMENT_NAME_KEY]: String(i) })
    } else {
      place(node, num(node.raw.x)!, num(node.raw.y)!, setNatural(node, measured))
      emit(node, out)
    }
  }
  return { ...root, elements: out }
}
