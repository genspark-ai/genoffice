/**
 * Typesets an OMML equation (the a14:m block a text run carries) into one
 * vector image. Layout runs where the text layout runs, on glyph outlines from
 * the metrics provider, so every consumer of the render tree (canvas,
 * thumbnails, show, exports) draws the same picture and the line that holds it
 * knows its size. Without outlines (no font at hand) there is no box and the
 * run stays text.
 *
 * All lengths are in units of 1/1000 of the font size, y down, baseline at 0.
 */
import type { FontMetricsProvider, GlyphOutline, RunStyle } from './metrics'

export interface EquationBox {
  widthPx: number
  ascentPx: number
  descentPx: number
  /** SVG data URL, widthPx by ascentPx + descentPx */
  image: string
}

interface Node {
  name: string
  attrs: string
  children: Node[]
  text: string
}

type Part =
  | { k: 'g'; x: number; y: number; s: number; d: string; skew?: boolean; fill?: string }
  | { k: 'r'; x: number; y: number; w: number; h: number }
  /** sw 0 = filled */
  | { k: 'p'; x: number; y: number; d: string; sw: number }

interface Box {
  w: number
  asc: number
  desc: number
  parts: Part[]
}

type AtomClass = 'ord' | 'bin' | 'rel' | 'punct' | 'open' | 'close' | 'op'
interface Atom {
  box: Box
  cls: AtomClass
}

/** display, text, script, script-script, and the parts of a fraction inside a line */
type Style = 0 | 1 | 2 | 3 | 4
const SIZE = [1000, 1000, 730, 600, 850] as const
const AXIS = 0.27
const RULE = 0.06
const SLANT_DEG = 12

interface Ctx {
  style: Style
  outline: (ch: string, bold: boolean) => GlyphOutline | null
  /** inside an equation array: '&' marks an alignment point and is not drawn */
  array?: boolean
  /** the size (hundredths of a point) and colour most of the equation is in; a run that states another is drawn in its own */
  baseSz?: number
  baseColor?: string
}

function parseXml(xml: string): Node {
  const root: Node = { name: '', attrs: '', children: [], text: '' }
  const stack: Node[] = [root]
  const re = /<\/([\w:]+)\s*>|<([\w:]+)((?:"[^"]*"|'[^']*'|[^"'>])*?)(\/?)>|([^<]+)/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    const top = stack[stack.length - 1]!
    if (m[1]) {
      if (stack.length > 1) stack.pop()
    } else if (m[2]) {
      const node: Node = { name: m[2], attrs: m[3] ?? '', children: [], text: '' }
      top.children.push(node)
      if (!m[4]) stack.push(node)
    } else if (m[5]) {
      top.text += m[5]
    }
  }
  return root
}

function unescapeXml(s: string): string {
  return s
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h: string) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d: string) => String.fromCodePoint(parseInt(d, 10)))
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&')
}

const child = (n: Node | undefined, name: string) => n?.children.find((c) => c.name === name)
const val = (n: Node | undefined) =>
  n ? unescapeXml(/\bm:val="([^"]*)"/.exec(n.attrs)?.[1] ?? '') : undefined
const isOff = (n: Node | undefined) => {
  const v = val(n)
  return v === '0' || v === 'off' || v === 'false'
}
/** A property element that is present reads as on unless it says otherwise. */
const isOn = (n: Node | undefined) => !!n && !isOff(n)

const empty = (): Box => ({ w: 0, asc: 0, desc: 0, parts: [] })
const space = (w: number): Box => ({ w, asc: 0, desc: 0, parts: [] })

function shifted(b: Box, dx: number, dy: number): Part[] {
  return dx || dy ? b.parts.map((p) => ({ ...p, x: p.x + dx, y: p.y + dy })) : b.parts
}

function hbox(boxes: Box[]): Box {
  const out = empty()
  for (const b of boxes) {
    out.parts.push(...shifted(b, out.w, 0))
    out.w += b.w
    out.asc = Math.max(out.asc, b.asc)
    out.desc = Math.max(out.desc, b.desc)
  }
  return out
}

/** `b` moved so its baseline sits `dy` below the current one. */
function lowered(b: Box, dy: number): Box {
  return { w: b.w, asc: b.asc - dy, desc: b.desc + dy, parts: shifted(b, 0, dy) }
}

/** Boxes laid over each other at their own x offsets (the result spans them all). */
function overlay(items: Array<{ box: Box; x: number; y: number }>): Box {
  const out = empty()
  out.asc = -Infinity
  out.desc = -Infinity
  for (const { box, x, y } of items) {
    out.parts.push(...shifted(box, x, y))
    out.w = Math.max(out.w, x + box.w)
    out.asc = Math.max(out.asc, box.asc - y)
    out.desc = Math.max(out.desc, box.desc + y)
  }
  if (!items.length) out.asc = out.desc = 0
  return out
}

const BIN = new Set([
  ...'+\u2212\u00b1\u2213\u00d7\u00f7\u00b7\u22c5\u2217*\u2218\u2219\u222a\u2229',
])
for (const c of '\u2227\u2228\u2295\u2296\u2297\u2216') BIN.add(c)
const REL = new Set([
  ...'=<>\u2264\u2265\u2260\u2248\u2261\u223c\u2243\u2245\u221d\u2208\u2209\u220b',
])
for (const c of '\u2282\u2283\u2286\u2287\u226a\u226b\u22a5\u2225\u2254\u225c\u225d\u2192\u2190\u2194')
  REL.add(c)
for (const c of '\u21d2\u21d0\u21d4\u21a6\u27f6\u27f5\u27f9\u27fa\u2191\u2193:') REL.add(c)
const PUNCT = new Set([...',;'])
const OPEN = new Set([...'([{\u27e8\u2308\u230a'])
const CLOSE = new Set([...')]}\u27e9\u2309\u230b!'])
const SPACES: Record<string, number> = {
  ' ': 250,
  '\u00a0': 250,
  '\u2002': 500,
  '\u2003': 1000,
  '\u2004': 333,
  '\u2005': 250,
  '\u2009': 167,
  '\u200a': 83,
  '\u205f': 222,
}
const INVISIBLE = /[\u200b-\u200d\u2060-\u2064\ufeff]/

function classOf(ch: string): AtomClass {
  if (BIN.has(ch)) return 'bin'
  if (REL.has(ch)) return 'rel'
  if (PUNCT.has(ch)) return 'punct'
  if (OPEN.has(ch)) return 'open'
  if (CLOSE.has(ch)) return 'close'
  return 'ord'
}

interface Alphabet {
  upper: number
  lower: number
  greekUpper: number
  greekLower: number
  digit?: number
}
const ITALIC: Alphabet = {
  upper: 0x1d434,
  lower: 0x1d44e,
  greekUpper: 0x1d6e2,
  greekLower: 0x1d6fc,
}
const BOLD: Alphabet = {
  upper: 0x1d400,
  lower: 0x1d41a,
  greekUpper: 0x1d6a8,
  greekLower: 0x1d6c2,
  digit: 0x1d7ce,
}
const BOLD_ITALIC: Alphabet = {
  upper: 0x1d468,
  lower: 0x1d482,
  greekUpper: 0x1d71c,
  greekLower: 0x1d736,
}

/** The letter in the mathematical alphabet of this style; the letter itself when it has none. */
function styledLetter(ch: string, a: Alphabet): string {
  const cp = ch.codePointAt(0)!
  if (cp >= 0x41 && cp <= 0x5a) return String.fromCodePoint(a.upper + cp - 0x41)
  if (cp >= 0x61 && cp <= 0x7a)
    return a === ITALIC && ch === 'h' ? '\u210e' : String.fromCodePoint(a.lower + cp - 0x61)
  if (cp >= 0x391 && cp <= 0x3a9 && cp !== 0x3a2)
    return String.fromCodePoint(a.greekUpper + cp - 0x391)
  if (cp >= 0x3b1 && cp <= 0x3c9) return String.fromCodePoint(a.greekLower + cp - 0x3b1)
  if (a.digit != null && cp >= 0x30 && cp <= 0x39) return String.fromCodePoint(a.digit + cp - 0x30)
  return ch
}

/** A mathematical-alphabet letter as its plain letter and style, for a font without that block. */
function plainLetter(ch: string): { ch: string; italic: boolean; bold: boolean } | null {
  if (ch === '\u210e') return { ch: 'h', italic: true, bold: false }
  const cp = ch.codePointAt(0)!
  if (cp < 0x1d400 || cp > 0x1d7ff) return null
  const sets: Array<[Alphabet, boolean, boolean]> = [
    [ITALIC, true, false],
    [BOLD, false, true],
    [BOLD_ITALIC, true, true],
  ]
  for (const [a, italic, bold] of sets) {
    const pick = (base: number, first: number, n: number) =>
      cp >= base && cp < base + n ? String.fromCodePoint(first + cp - base) : null
    const hit =
      pick(a.upper, 0x41, 26) ??
      pick(a.lower, 0x61, 26) ??
      pick(a.greekUpper, 0x391, 25) ??
      pick(a.greekLower, 0x3b1, 25) ??
      (a.digit != null ? pick(a.digit, 0x30, 10) : null)
    if (hit) return { ch: hit, italic, bold }
  }
  return null
}

const isLetter = (ch: string) => /^[A-Za-z\u0391-\u03a9\u03b1-\u03c9]$/.test(ch)

function glyphBox(ctx: Ctx, ch: string, scale = 1, bold = false, skew = false): Box | null {
  let o = ctx.outline(ch, bold)
  if (!o) {
    const plain = plainLetter(ch)
    if (!plain) return null
    o = ctx.outline(plain.ch, plain.bold)
    if (!o) return null
    skew = plain.italic
  }
  const s = SIZE[ctx.style] * scale
  const k = s / 1000
  return {
    w: o.advance * k,
    asc: Math.max(o.top * k, 0),
    desc: Math.max(o.bottom * k, 0),
    parts: o.d ? [{ k: 'g', x: 0, y: 0, s, d: o.d, ...(skew ? { skew: true } : {}) }] : [],
  }
}

/** A run's glyphs at the size and in the colour the run states for itself. */
function restyled(b: Box, scale: number, fill: string | undefined): Box {
  return {
    w: b.w * scale,
    asc: b.asc * scale,
    desc: b.desc * scale,
    parts: b.parts.map((p) =>
      p.k === 'g'
        ? { ...p, x: p.x * scale, y: p.y * scale, s: p.s * scale, ...(fill ? { fill } : {}) }
        : p,
    ),
  }
}

class Unsupported extends Error {}

function need(b: Box | null): Box {
  if (!b) throw new Unsupported()
  return b
}

/** One m:r: its characters as atoms, styled as OMML's m:sty / m:nor say. */
function runAtoms(n: Node, ctx: Ctx): Atom[] {
  const rPr = child(n, 'm:rPr')
  const normal = isOn(child(rPr, 'm:nor'))
  const sty = val(child(rPr, 'm:sty'))
  const bold = sty === 'b' || sty === 'bi'
  const italic = sty ? sty === 'i' || sty === 'bi' : !normal
  const text = n.children
    .filter((c) => c.name === 'm:t')
    .map((c) => unescapeXml(c.text))
    .join('')
  const own = child(n, 'a:rPr')
  const sz = Number(/\bsz="(\d+)"/.exec(own?.attrs ?? '')?.[1])
  const color = /\bval="([0-9A-Fa-f]{6})"/.exec(
    child(child(own, 'a:solidFill'), 'a:srgbClr')?.attrs ?? '',
  )?.[1]
  const scale = sz && ctx.baseSz && sz !== ctx.baseSz ? sz / ctx.baseSz : 1
  const fill = color && color.toUpperCase() !== ctx.baseColor ? `#${color}` : undefined
  if (scale !== 1 || fill) {
    const plain = runAtoms({ ...n, children: n.children.filter((c) => c !== own) }, ctx)
    return plain.map((a) => ({ ...a, box: restyled(a.box, scale, fill) }))
  }
  const atoms: Atom[] = []
  const em = SIZE[ctx.style] / 1000
  for (let ch of text) {
    if (INVISIBLE.test(ch)) continue
    if (ch in SPACES) {
      atoms.push({ box: space(SPACES[ch]! * em), cls: 'ord' })
      continue
    }
    if (ctx.array && ch === '&') continue
    if (normal) {
      atoms.push({ box: need(glyphBox(ctx, ch, 1, bold)), cls: 'ord' })
      continue
    }
    if (ch === '-') ch = '\u2212'
    if (isLetter(ch)) {
      const a = bold && italic ? BOLD_ITALIC : bold ? BOLD : italic ? ITALIC : null
      const styled = a ? styledLetter(ch, a) : ch
      const box =
        glyphBox(ctx, styled) ?? glyphBox(ctx, ch, 1, bold, italic) ?? need(glyphBox(ctx, ch))
      atoms.push({ box, cls: 'ord' })
      continue
    }
    const digit = bold && /^[0-9]$/.test(ch) ? styledLetter(ch, BOLD) : ch
    atoms.push({ box: need(glyphBox(ctx, digit) ?? glyphBox(ctx, ch, 1, bold)), cls: classOf(ch) })
  }
  return atoms
}

const THIN = 167
const MEDIUM = 222
const THICK = 278

function gap(a: AtomClass, b: AtomClass, style: Style): number {
  const tight = style === 2 || style === 3
  if (a === 'op' || b === 'op') return a === 'open' || b === 'close' || b === 'punct' ? 0 : THIN
  if (tight) return 0
  if (a === 'bin' || b === 'bin') return MEDIUM
  if (a === 'rel' || b === 'rel') return a === 'rel' && b === 'rel' ? 0 : THICK
  if (a === 'punct') return THIN
  return 0
}

function hlist(atoms: Atom[], style: Style, continued = false): Box {
  // a binary operator with nothing to join on one side is a sign
  const cls = atoms.map((a) => a.cls)
  // typed spaces and empty slots take no part in the spacing between their neighbours
  const sized = atoms.map((a) => a.box.parts.length > 0)
  const neighbour = (i: number, step: number): AtomClass | undefined => {
    for (let j = i + step; j >= 0 && j < atoms.length; j += step) if (sized[j]) return cls[j]
    return undefined
  }
  cls.forEach((c, i) => {
    if (c !== 'bin') return
    const before = neighbour(i, -1)
    const after = neighbour(i, 1)
    if (
      // an operator that opens a line carried over from the one above still joins two terms
      (!before && !continued) ||
      !after ||
      (before && ['bin', 'rel', 'open', 'punct', 'op'].includes(before)) ||
      ['rel', 'close', 'punct'].includes(after)
    )
      cls[i] = 'ord'
  })
  const em = SIZE[style] / 1000
  const boxes: Box[] = []
  let prev: AtomClass | undefined
  atoms.forEach((a, i) => {
    if (prev && sized[i]) {
      const g = gap(prev, cls[i]!, style) * em
      if (g) boxes.push(space(g))
    }
    boxes.push(a.box)
    if (sized[i]) prev = cls[i]
  })
  return hbox(boxes)
}

const PROPERTY = /Pr$/

function atomsOf(nodes: Node[], ctx: Ctx): Atom[] {
  const out: Atom[] = []
  for (const n of nodes) {
    if (PROPERTY.test(n.name)) continue
    if (n.name === 'm:r') out.push(...runAtoms(n, ctx))
    else if (n.name === 'm:nary') out.push({ box: nary(n, ctx), cls: 'op' })
    else if (n.name === 'm:func') out.push({ box: func(n, ctx), cls: 'op' })
    else out.push({ box: construct(n, ctx), cls: 'ord' })
  }
  return out
}

function list(n: Node | undefined, ctx: Ctx): Box {
  return n ? hlist(atomsOf(n.children, ctx), ctx.style) : empty()
}

const smaller = (s: Style): Style => (s <= 1 || s === 4 ? 2 : 3)
const part = (n: Node, name: string, ctx: Ctx) => list(child(n, name), ctx)

function rule(x: number, y: number, w: number, h: number): Part {
  return { k: 'r', x, y, w, h }
}

function fraction(n: Node, ctx: Ctx): Box {
  const type = val(child(child(n, 'm:fPr'), 'm:type'))
  if (type === 'lin' || type === 'skw') {
    return hbox([part(n, 'm:num', ctx), need(glyphBox(ctx, '/')), part(n, 'm:den', ctx)])
  }
  const s = SIZE[ctx.style]
  const inner: Ctx = {
    ...ctx,
    style: ctx.style === 0 ? 1 : ctx.style === 1 ? 4 : smaller(ctx.style),
  }
  const num = part(n, 'm:num', inner)
  const den = part(n, 'm:den', inner)
  const display = ctx.style === 0
  const t = RULE * s
  const a = AXIS * s
  const clear = (display ? 0.16 : 0.07) * s
  const numY = -Math.max(a + t / 2 + clear + num.desc, (display ? 0.677 : 0.394) * s)
  const denY = Math.max(-a + t / 2 + clear + den.asc, (display ? 0.686 : 0.345) * s)
  const bar = Math.max(num.w, den.w) + 0.2 * s
  const side = 0.06 * s
  const out = overlay([
    { box: num, x: side + (bar - num.w) / 2, y: numY },
    { box: den, x: side + (bar - den.w) / 2, y: denY },
  ])
  if (type !== 'noBar') out.parts.push(rule(side, -a - t / 2, bar, t))
  out.w = bar + 2 * side
  return out
}

function scripts(base: Box, sub: Box | null, sup: Box | null, ctx: Ctx, before = false): Box {
  const s = SIZE[ctx.style]
  const ss = SIZE[smaller(ctx.style)]
  let up = sup ? Math.max(0.36 * s, base.asc - 0.36 * ss, sup.desc + 0.25 * s) : 0
  let down = sub ? Math.max(0.18 * s, base.desc + 0.2 * ss, sub.asc - 0.36 * s) : 0
  if (sub && sup) {
    const room = up - sup.desc - (sub.asc - down)
    const min = 0.2 * s
    if (room < min) {
      down += (min - room) / 2
      up += (min - room) / 2
    }
  }
  const sw = Math.max(sub?.w ?? 0, sup?.w ?? 0)
  const kern = 0.03 * s
  const items: Array<{ box: Box; x: number; y: number }> = []
  const baseX = before ? sw + kern : 0
  const scriptX = (b: Box) => (before ? sw - b.w : base.w + kern)
  items.push({ box: base, x: baseX, y: 0 })
  if (sup) items.push({ box: sup, x: scriptX(sup), y: -up })
  if (sub) items.push({ box: sub, x: scriptX(sub), y: down })
  const out = overlay(items)
  out.w = base.w + kern + sw + (before ? 0 : 0.05 * s)
  return out
}

function radical(n: Node, ctx: Ctx): Box {
  const s = SIZE[ctx.style]
  const body = part(n, 'm:e', ctx)
  const t = RULE * s
  const clear = (ctx.style === 0 ? 0.14 : 0.08) * s
  const top = Math.max(body.asc, 0.45 * s) + clear + t
  const bottom = Math.max(body.desc, 0.05 * s)
  const hook = Math.min(top + bottom, 1.6 * s) * 0.5
  const signW = 0.52 * s
  const yTop = -top + t / 2
  const end = signW + body.w + 0.08 * s
  const p = (x: number, y: number) => `${r2(x)} ${r2(y)}`
  const parts: Part[] = [
    {
      k: 'p',
      x: 0,
      y: 0,
      sw: t * 0.8,
      d: `M${p(0.03 * s, bottom - hook + 0.08 * s)}L${p(0.14 * s, bottom - hook)}`,
    },
    {
      k: 'p',
      x: 0,
      y: 0,
      sw: t * 1.6,
      d: `M${p(0.13 * s, bottom - hook + 0.02 * s)}L${p(0.33 * s, bottom - t)}`,
    },
    {
      k: 'p',
      x: 0,
      y: 0,
      sw: t,
      d: `M${p(0.33 * s, bottom)}L${p(signW, yTop)}L${p(end, yTop)}`,
    },
  ]
  let out: Box = {
    w: end + 0.04 * s,
    asc: top + 0.02 * s,
    desc: bottom,
    parts: [...parts, ...shifted(body, signW + 0.04 * s, 0)],
  }
  const degNode = child(n, 'm:deg')
  if (degNode && !isOn(child(child(n, 'm:radPr'), 'm:degHide'))) {
    const deg = list(degNode, { ...ctx, style: 3 })
    if (deg.w > 0) {
      const lead = Math.max(deg.w - 0.3 * s, 0)
      out = overlay([
        { box: deg, x: lead + 0.3 * s - deg.w, y: bottom - hook - 0.1 * s - deg.desc },
        { box: out, x: lead, y: 0 },
      ])
    }
  }
  return out
}

const r2 = (v: number) => String(Math.round(v * 100) / 100)

/** A delimiter drawn to height `h` centred on the axis; null for one this has no shape for. */
function drawnDelimiter(ch: string, h: number, s: number): Box | null {
  const a = AXIS * s
  const y0 = -h / 2 - a
  const y1 = h / 2 - a
  const ym = -a
  const sw = (0.055 + Math.min(h / s, 6) * 0.004) * s
  const stroke = (w: number, d: string): Box => ({
    w,
    asc: -y0,
    desc: y1,
    parts: [{ k: 'p', x: 0, y: 0, d, sw }],
  })
  const p = (x: number, y: number) => `${r2(x)} ${r2(y)}`
  const mirror = (b: Box): Box => ({
    ...b,
    parts: b.parts.map((q) =>
      q.k === 'p'
        ? {
            ...q,
            d: q.d.replace(/(-?[\d.]+) (-?[\d.]+)/g, (_, x, y) => `${r2(b.w - Number(x))} ${y}`),
          }
        : q,
    ),
  })
  switch (ch) {
    case '(':
    case ')': {
      const w = Math.min(0.26 * s + 0.035 * h, 0.5 * s)
      const xr = w - 0.05 * s
      const xl = 0.09 * s
      const thick = Math.min(0.07 * s + 0.004 * h, 0.1 * s)
      // two cubic bows from tip to tip, the inner one flatter by the stroke's thickness
      const bow = (left: number, tip: number, from: number, to: number) => {
        const cx = (left - 0.25 * tip) / 0.75
        const q = (to - from) / 4
        return `C${p(cx, from + q)} ${p(cx, to - q)} ${p(tip, to)}`
      }
      const d =
        `M${p(xr, y0)}${bow(xl, xr, y0, y1)}L${p(xr + 0.02 * s, y1)}` +
        `${bow(xl + thick, xr + 0.02 * s, y1, y0)}Z`
      const b: Box = { w, asc: -y0, desc: y1, parts: [{ k: 'p', x: 0, y: 0, d, sw: 0 }] }
      return ch === '(' ? b : mirror(b)
    }
    case '[':
    case ']':
    case '\u2308':
    case '\u2309':
    case '\u230a':
    case '\u230b': {
      const w = 0.32 * s
      const xl = 0.1 * s
      const xr = w - 0.03 * s
      const topArm = ch !== '\u230a' && ch !== '\u230b'
      const botArm = ch !== '\u2308' && ch !== '\u2309'
      const d =
        (topArm ? `M${p(xr, y0 + sw / 2)}L${p(xl, y0 + sw / 2)}` : `M${p(xl, y0)}`) +
        (botArm ? `L${p(xl, y1 - sw / 2)}L${p(xr, y1 - sw / 2)}` : `L${p(xl, y1)}`)
      const b = stroke(w, d)
      return ch === '[' || ch === '\u2308' || ch === '\u230a' ? b : mirror(b)
    }
    case '{':
    case '}': {
      const w = 0.42 * s
      const xm = w * 0.55
      const xr = w - 0.04 * s
      const xc = 0.07 * s
      const r = Math.min(0.25 * s, h / 4)
      const d =
        `M${p(xr, y0 + sw / 2)}C${p(xm, y0 + sw / 2)} ${p(xm, y0)} ${p(xm, y0 + r)}` +
        `L${p(xm, ym - r)}C${p(xm, ym)} ${p(xm, ym)} ${p(xc, ym)}` +
        `C${p(xm, ym)} ${p(xm, ym)} ${p(xm, ym + r)}L${p(xm, y1 - r)}` +
        `C${p(xm, y1)} ${p(xm, y1 - sw / 2)} ${p(xr, y1 - sw / 2)}`
      const b = stroke(w, d)
      return ch === '{' ? b : mirror(b)
    }
    case '|':
    case '\u2223':
      return stroke(0.22 * s, `M${p(0.11 * s, y0)}L${p(0.11 * s, y1)}`)
    case '\u2016':
    case '\u2225':
      return stroke(
        0.36 * s,
        `M${p(0.11 * s, y0)}L${p(0.11 * s, y1)}M${p(0.25 * s, y0)}L${p(0.25 * s, y1)}`,
      )
    case '\u27e8':
    case '\u2329':
    case '\u3008':
    case '\u27e9':
    case '\u232a':
    case '\u3009': {
      const w = Math.min(0.3 * s + 0.04 * h, 0.6 * s)
      const b = stroke(w, `M${p(w - 0.06 * s, y0)}L${p(0.08 * s, ym)}L${p(w - 0.06 * s, y1)}`)
      return ch === '\u27e8' || ch === '\u2329' || ch === '\u3008' ? b : mirror(b)
    }
    default:
      return null
  }
}

/** A glyph enlarged so its ink is `h` tall, centred on the axis. */
function centredGlyph(ctx: Ctx, ch: string, scale: number): Box {
  const g = need(glyphBox(ctx, ch, scale))
  const o = need2(ctx.outline(ch, false))
  const k = (SIZE[ctx.style] * scale) / 1000
  const inkTop = o.top * k
  const inkBottom = o.bottom * k
  return lowered(g, -AXIS * SIZE[ctx.style] - (inkBottom - inkTop) / 2)
}

function need2<T>(v: T | null): T {
  if (v == null) throw new Unsupported()
  return v
}

function delimiter(ctx: Ctx, ch: string, body: Box, grow: boolean): Box {
  if (!ch) return empty()
  const s = SIZE[ctx.style]
  const a = AXIS * s
  const half = Math.max(body.asc - a, body.desc + a)
  const o = ctx.outline(ch, false)
  const native = o ? ((o.top + o.bottom) * s) / 1000 : 0
  if (o && (!grow || 2 * half <= native * 1.08)) return need(glyphBox(ctx, ch))
  const h = 2 * half + 0.08 * s
  return drawnDelimiter(ch, h, s) ?? centredGlyph(ctx, ch, native > 0 ? h / native : 1)
}

function delimited(n: Node, ctx: Ctx): Box {
  const pr = child(n, 'm:dPr')
  const chr = (name: string, dflt: string) => {
    const c = child(pr, name)
    return c ? (val(c) ?? '') : dflt
  }
  const grow = !isOff(child(pr, 'm:grow'))
  const items = n.children.filter((c) => c.name === 'm:e').map((e) => list(e, ctx))
  const all = hbox(items)
  const sep = chr('m:sepChr', '|')
  const boxes: Box[] = [delimiter(ctx, chr('m:begChr', '('), all, grow)]
  items.forEach((b, i) => {
    if (i) boxes.push(delimiter(ctx, sep, all, grow))
    boxes.push(b)
  })
  boxes.push(delimiter(ctx, chr('m:endChr', ')'), all, grow))
  return hbox(boxes)
}

const INTEGRALS = /^[\u222b-\u2233\u2a0c]$/

function nary(n: Node, ctx: Ctx): Box {
  const pr = child(n, 'm:naryPr')
  const chr = val(child(pr, 'm:chr')) || '\u222b'
  const integral = INTEGRALS.test(chr)
  const display = ctx.style === 0
  const loc = val(child(pr, 'm:limLoc')) ?? (integral ? 'subSup' : 'undOvr')
  const s = SIZE[ctx.style]
  const op = centredGlyph(ctx, chr, display ? (integral ? 1.9 : 1.5) : integral ? 1.3 : 1.1)
  const small: Ctx = { ...ctx, style: smaller(ctx.style) }
  const sub = isOn(child(pr, 'm:subHide')) ? null : part(n, 'm:sub', small)
  const sup = isOn(child(pr, 'm:supHide')) ? null : part(n, 'm:sup', small)
  const has = (b: Box | null): b is Box => !!b && b.w > 0
  let head: Box
  if (loc === 'undOvr' && display) {
    const w = Math.max(op.w, has(sub) ? sub.w : 0, has(sup) ? sup.w : 0)
    const items = [{ box: op, x: (w - op.w) / 2, y: 0 }]
    if (has(sup)) items.push({ box: sup, x: (w - sup.w) / 2, y: -(op.asc + 0.1 * s + sup.desc) })
    if (has(sub)) items.push({ box: sub, x: (w - sub.w) / 2, y: op.desc + 0.1 * s + sub.asc })
    head = overlay(items)
  } else {
    const ss = SIZE[small.style]
    const items = [{ box: op, x: 0, y: 0 }]
    const tuck = integral ? 0.12 * s : 0
    if (has(sup)) items.push({ box: sup, x: op.w + 0.02 * s, y: -(op.asc - 0.35 * ss) })
    if (has(sub)) items.push({ box: sub, x: op.w - tuck + 0.02 * s, y: op.desc - 0.05 * s })
    head = overlay(items)
  }
  return hbox([head, space((THIN * s) / 1000), part(n, 'm:e', ctx)])
}

function func(n: Node, ctx: Ctx): Box {
  const s = SIZE[ctx.style]
  return hbox([part(n, 'm:fName', ctx), space((THIN * s) / 1000), part(n, 'm:e', ctx)])
}

function limit(n: Node, ctx: Ctx, below: boolean): Box {
  const s = SIZE[ctx.style]
  const base = part(n, 'm:e', ctx)
  const lim = part(n, 'm:lim', { ...ctx, style: smaller(ctx.style) })
  const w = Math.max(base.w, lim.w)
  return overlay([
    { box: base, x: (w - base.w) / 2, y: 0 },
    {
      box: lim,
      x: (w - lim.w) / 2,
      y: below ? base.desc + 0.12 * s + lim.asc : -(base.asc + 0.12 * s + lim.desc),
    },
  ])
}

const ACCENT_GLYPH: Record<string, string> = {
  '\u0300': '`',
  '\u0301': '\u00b4',
  '\u0302': '\u02c6',
  '\u0303': '\u02dc',
  '\u0306': '\u02d8',
  '\u0307': '\u02d9',
  '\u0308': '\u00a8',
  '\u030a': '\u02da',
  '\u030c': '\u02c7',
}
const ACCENT_BAR = /^[\u0304\u0305\u00af\u02c9\u203e]$/
const ACCENT_ARROW: Record<string, 'r' | 'l' | 'b'> = {
  '\u20d7': 'r',
  '\u2192': 'r',
  '\u20d6': 'l',
  '\u2190': 'l',
  '\u20e1': 'b',
  '\u2194': 'b',
}

function arrow(w: number, s: number, kind: 'r' | 'l' | 'b'): Box {
  const hd = 0.1 * s
  const y = -hd
  const p = (x: number, yy: number) => `${r2(x)} ${r2(yy)}`
  let d = `M${p(0, y)}L${p(w, y)}`
  if (kind !== 'l') d += `M${p(w - hd, y - hd)}L${p(w, y)}L${p(w - hd, y + hd)}`
  if (kind !== 'r') d += `M${p(hd, y - hd)}L${p(0, y)}L${p(hd, y + hd)}`
  return { w, asc: 2 * hd, desc: 0, parts: [{ k: 'p', x: 0, y: 0, d, sw: RULE * s * 0.8 }] }
}

function accent(n: Node, ctx: Ctx): Box {
  const s = SIZE[ctx.style]
  const body = part(n, 'm:e', ctx)
  const chrNode = child(child(n, 'm:accPr'), 'm:chr')
  const chr = chrNode ? (val(chrNode) ?? '') : '\u0302'
  if (!chr) return body
  const top = Math.max(body.asc, 0.45 * s)
  if (ACCENT_BAR.test(chr)) {
    const t = RULE * s
    return {
      ...body,
      asc: top + 0.1 * s + t,
      parts: [...body.parts, rule(0, -(top + 0.1 * s + t), body.w, t)],
    }
  }
  const kind = ACCENT_ARROW[chr]
  if (kind) {
    const mark = arrow(Math.max(body.w, 0.4 * s), s, kind)
    return overlay([
      { box: body, x: Math.max(mark.w - body.w, 0) / 2, y: 0 },
      { box: mark, x: 0, y: -(top + 0.04 * s) },
    ])
  }
  const glyph = ACCENT_GLYPH[chr] ?? chr
  const o = need2(ctx.outline(glyph, false))
  const mark = need(glyphBox(ctx, glyph))
  const k = s / 1000
  // the mark's ink bottom lands just above the body
  const lift = top + 0.06 * s + o.bottom * k
  const w = Math.max(body.w, mark.w)
  const out = overlay([
    { box: body, x: (w - body.w) / 2, y: 0 },
    { box: mark, x: (w - mark.w) / 2 + 0.04 * s, y: -lift },
  ])
  out.w = w
  return out
}

function bar(n: Node, ctx: Ctx): Box {
  const s = SIZE[ctx.style]
  const body = part(n, 'm:e', ctx)
  const t = RULE * s
  const top = val(child(child(n, 'm:barPr'), 'm:pos')) === 'top'
  return top
    ? {
        ...body,
        asc: body.asc + 0.1 * s + t,
        parts: [...body.parts, rule(0, -(body.asc + 0.1 * s + t), body.w, t)],
      }
    : {
        ...body,
        desc: body.desc + 0.1 * s + t,
        parts: [...body.parts, rule(0, body.desc + 0.1 * s, body.w, t)],
      }
}

function groupChr(n: Node, ctx: Ctx): Box {
  const s = SIZE[ctx.style]
  const pr = child(n, 'm:groupChrPr')
  const body = part(n, 'm:e', ctx)
  const chrNode = child(pr, 'm:chr')
  const chr = chrNode ? (val(chrNode) ?? '') : '\u23df'
  const top = val(child(pr, 'm:pos')) === 'top'
  let mark: Box
  if (chr === '\u23de' || chr === '\u23df') {
    const w = Math.max(body.w, 0.6 * s)
    const h = 0.2 * s
    const up = chr === '\u23de'
    const y0 = up ? 0 : -h
    const y1 = up ? -h : 0
    const ym = (y0 + y1) / 2
    const p = (x: number, y: number) => `${r2(x)} ${r2(y)}`
    const d =
      `M${p(0, y0)}Q${p(0, ym)} ${p(h, ym)}L${p(w / 2 - h, ym)}Q${p(w / 2, ym)} ${p(w / 2, y1)}` +
      `Q${p(w / 2, ym)} ${p(w / 2 + h, ym)}L${p(w - h, ym)}Q${p(w, ym)} ${p(w, y0)}`
    mark = { w, asc: h, desc: 0, parts: [{ k: 'p', x: 0, y: 0, d, sw: RULE * s * 0.8 }] }
  } else if (ACCENT_ARROW[chr]) {
    mark = arrow(Math.max(body.w, 0.6 * s), s, ACCENT_ARROW[chr]!)
  } else if (chr) {
    mark = need(glyphBox(ctx, chr))
  } else return body
  const w = Math.max(body.w, mark.w)
  return overlay([
    { box: body, x: (w - body.w) / 2, y: 0 },
    {
      box: mark,
      x: (w - mark.w) / 2,
      y: top ? -(body.asc + 0.08 * s + mark.desc) : body.desc + 0.08 * s + mark.asc,
    },
  ])
}

/** Rows of cells stacked and centred on the axis; `align` places a cell in its column. */
function grid(rows: Box[][], ctx: Ctx, colGap: number, align: 'center' | 'left'): Box {
  const s = SIZE[ctx.style]
  const cols = Math.max(0, ...rows.map((r) => r.length))
  const colW = Array.from({ length: cols }, (_, j) => Math.max(0, ...rows.map((r) => r[j]?.w ?? 0)))
  const rowGap = 0.3 * s
  const rowAsc = rows.map((r) => Math.max(0.7 * s, ...r.map((b) => b.asc)))
  const rowDesc = rows.map((r) => Math.max(0.25 * s, ...r.map((b) => b.desc)))
  const height =
    rowAsc.reduce((x, y) => x + y, 0) +
    rowDesc.reduce((x, y) => x + y, 0) +
    rowGap * Math.max(rows.length - 1, 0)
  let y = -height / 2 - AXIS * s
  const items: Array<{ box: Box; x: number; y: number }> = []
  rows.forEach((r, i) => {
    y += rowAsc[i]!
    let x = 0
    r.forEach((b, j) => {
      items.push({ box: b, x: x + (align === 'center' ? (colW[j]! - b.w) / 2 : 0), y })
      x += colW[j]! + colGap
    })
    y += rowDesc[i]! + rowGap
  })
  const out = overlay(items)
  out.w = colW.reduce((x, yy) => x + yy, 0) + colGap * Math.max(cols - 1, 0)
  out.asc = height / 2 + AXIS * s
  out.desc = height / 2 - AXIS * s
  return out
}

function matrix(n: Node, ctx: Ctx): Box {
  const cell: Ctx = { ...ctx, style: ctx.style === 0 ? 1 : ctx.style }
  const rows = n.children
    .filter((c) => c.name === 'm:mr')
    .map((r) => r.children.filter((c) => c.name === 'm:e').map((e) => list(e, cell)))
  return grid(rows, ctx, 0.8 * SIZE[ctx.style], 'center')
}

function equationArray(n: Node, ctx: Ctx): Box {
  const rows = n.children
    .filter((c) => c.name === 'm:e')
    .map((e) => [list(e, { ...ctx, array: true })])
  return grid(rows, ctx, 0, 'left')
}

function phantom(n: Node, ctx: Ctx): Box {
  const pr = child(n, 'm:phantPr')
  const body = part(n, 'm:e', ctx)
  return {
    w: isOn(child(pr, 'm:zeroWid')) ? 0 : body.w,
    asc: isOn(child(pr, 'm:zeroAsc')) ? 0 : body.asc,
    desc: isOn(child(pr, 'm:zeroDesc')) ? 0 : body.desc,
    parts: isOff(child(pr, 'm:show')) ? [] : body.parts,
  }
}

function borderBox(n: Node, ctx: Ctx): Box {
  const s = SIZE[ctx.style]
  const body = part(n, 'm:e', ctx)
  const pad = 0.1 * s
  const w = body.w + 2 * pad
  const top = -(body.asc + pad)
  const bottom = body.desc + pad
  const d = `M0 ${r2(top)}H${r2(w)}V${r2(bottom)}H0Z`
  return {
    w,
    asc: -top,
    desc: bottom,
    parts: [...shifted(body, pad, 0), { k: 'p', x: 0, y: 0, d, sw: RULE * s * 0.7 }],
  }
}

function construct(n: Node, ctx: Ctx): Box {
  const small: Ctx = { ...ctx, style: smaller(ctx.style) }
  switch (n.name) {
    case 'm:f':
      return fraction(n, ctx)
    case 'm:sSup':
      return scripts(part(n, 'm:e', ctx), null, part(n, 'm:sup', small), ctx)
    case 'm:sSub':
      return scripts(part(n, 'm:e', ctx), part(n, 'm:sub', small), null, ctx)
    case 'm:sSubSup':
      return scripts(part(n, 'm:e', ctx), part(n, 'm:sub', small), part(n, 'm:sup', small), ctx)
    case 'm:sPre':
      return scripts(
        part(n, 'm:e', ctx),
        part(n, 'm:sub', small),
        part(n, 'm:sup', small),
        ctx,
        true,
      )
    case 'm:rad':
      return radical(n, ctx)
    case 'm:d':
      return delimited(n, ctx)
    case 'm:limLow':
      return limit(n, ctx, true)
    case 'm:limUpp':
      return limit(n, ctx, false)
    case 'm:acc':
      return accent(n, ctx)
    case 'm:bar':
      return bar(n, ctx)
    case 'm:groupChr':
      return groupChr(n, ctx)
    case 'm:m':
      return matrix(n, ctx)
    case 'm:eqArr':
      return equationArray(n, ctx)
    case 'm:phant':
      return phantom(n, ctx)
    case 'm:borderBox':
      return borderBox(n, ctx)
    case 'm:box':
      return part(n, 'm:e', ctx)
    default:
      // a wrapper this does not know is its content in a row
      return hlist(atomsOf(n.children, ctx), ctx.style)
  }
}

interface Typeset {
  w: number
  asc: number
  desc: number
  body: string
}

function svgBody(box: Box): string {
  let out = ''
  for (const p of box.parts) {
    if (p.k === 'r') {
      out += `<rect x="${r2(p.x)}" y="${r2(p.y)}" width="${r2(p.w)}" height="${r2(p.h)}"/>`
    } else if (p.k === 'g') {
      const k = r2(p.s / 1000)
      const skew = p.skew ? `skewX(-${SLANT_DEG})` : ''
      const fill = p.fill ? ` fill="${p.fill}"` : ''
      out += `<path${fill} transform="translate(${r2(p.x)} ${r2(p.y)})${skew}scale(${k})" d="${p.d}"/>`
    } else {
      const at = p.x || p.y ? ` transform="translate(${r2(p.x)} ${r2(p.y)})"` : ''
      out += p.sw
        ? `<path${at} fill="none" stroke="currentColor" stroke-width="${r2(p.sw)}" d="${p.d}"/>`
        : `<path${at} d="${p.d}"/>`
    }
  }
  return out
}

const MARGIN = 40

const BREAK_GAP = 250

/**
 * A display equation too wide for `max` as several lines, the way PowerPoint breaks one:
 * every relation of its top level starts a line, a line still too wide breaks before
 * its binary operators, and all lines start at the same left edge.
 */
function brokenLines(atoms: Atom[], style: Style, max: number): Box {
  const lines: Atom[][] = [[]]
  atoms.forEach((atom, i) => {
    const line = lines[lines.length - 1]!
    if (line.length > 0 && atom.cls === 'rel') lines.push([])
    else if (line.length > 0 && atom.cls === 'bin') {
      // up to the next place a line could end
      let end = i + 1
      while (end < atoms.length && atoms[end]!.cls !== 'bin' && atoms[end]!.cls !== 'rel') end++
      if (hlist([...line, ...atoms.slice(i, end)], style, lines.length > 1).w > max) lines.push([])
    }
    lines[lines.length - 1]!.push(atom)
  })
  const boxes = lines.map((line, i) => hlist(line, style, i > 0))
  let y = 0
  return overlay(
    boxes.map((box, i) => {
      if (i) y += boxes[i - 1]!.desc + BREAK_GAP + box.asc
      return { box, x: 0, y }
    }),
  )
}

function typeset(
  rawXml: string,
  family: string,
  metrics: FontMetricsProvider,
  /** break a display equation wider than this (0 = never) */
  max = 0,
): Typeset | null {
  const math = /<m:oMathPara\b[\s\S]*<\/m:oMathPara>|<m:oMath\b[\s\S]*<\/m:oMath>/.exec(rawXml)?.[0]
  if (!math || !metrics.glyphOutline) return null
  const root = parseXml(math).children[0]
  if (!root) return null
  const style: RunStyle = { fontFamily: family, fontSizePx: 1000, bold: false, italic: false }
  const outlines = new Map<string, GlyphOutline | null>()
  const first = /<a:rPr\b[^>]*>/.exec(math)?.[0] ?? ''
  const baseSz = Number(/\bsz="(\d+)"/.exec(first)?.[1]) || undefined
  const baseColor = /<a:rPr\b[^>]*>\s*<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"/
    .exec(math)?.[1]
    ?.toUpperCase()
  const ctx: Ctx = {
    style: root.name === 'm:oMathPara' ? 0 : 1,
    ...(baseSz ? { baseSz } : {}),
    ...(baseColor ? { baseColor } : {}),
    outline: (ch, bold) => {
      const key = (bold ? 'b' : 'r') + ch
      let o = outlines.get(key)
      if (o === undefined) {
        o = metrics.glyphOutline!(ch, bold ? { ...style, bold: true } : style)
        outlines.set(key, o)
      }
      return o
    },
  }
  let box: Box
  try {
    const maths =
      root.name === 'm:oMathPara' ? root.children.filter((c) => c.name === 'm:oMath') : [root]
    const lines = maths.map((c) => {
      const atoms = atomsOf(c.children, ctx)
      const whole = hlist(atoms, ctx.style)
      const room = max - 2 * MARGIN
      return [max > 0 && whole.w > room ? brokenLines(atoms, ctx.style, room) : whole]
    })
    box = lines.length === 1 ? lines[0]![0]! : grid(lines, ctx, 0, 'center')
  } catch (e) {
    if (e instanceof Unsupported) return null
    throw e
  }
  if (!(box.w > 0)) return null
  return {
    w: box.w + 2 * MARGIN,
    asc: box.asc + MARGIN,
    desc: box.desc + MARGIN,
    body: svgBody({ ...box, parts: shifted(box, MARGIN, box.asc + MARGIN) }),
  }
}

const CACHE_MAX = 256
const typesetCache = new WeakMap<FontMetricsProvider, Map<string, Typeset | null>>()
const imageCache = new Map<string, string>()

function remember<V>(cache: Map<string, V>, key: string, value: V): V {
  if (cache.size >= CACHE_MAX) cache.delete(cache.keys().next().value!)
  cache.set(key, value)
  return value
}

/** The math face an equation is set in: the run's own when it names one, else Office's. */
export function equationFontFamily(runFamily: string | undefined): string {
  return runFamily && /math/i.test(runFamily) ? runFamily : 'Cambria Math'
}

/**
 * The equation as it is drawn once its run was given a colour or a size it did not come
 * with. Saving states that colour and size on every part of the math (as PowerPoint
 * writes a restyled equation), so the parts' own are dropped here: what is drawn is what
 * the file will hold. `color` is RRGGBB, `sz` hundredths of a point; each only when the
 * run states it itself.
 */
export function restyledEquationXml(
  rawXml: string,
  run: { color?: string; sz?: number; sizeImplicit?: boolean },
): string {
  const math = /<a14:m\b[\s\S]*<\/a14:m>/.exec(rawXml)
  if (!math) return rawXml
  let out = math[0]
  const statedSz = /<a:rPr\b[^>]*?\ssz="(\d+)"/.exec(out)?.[1]
  if (run.sz != null && (statedSz ? Number(statedSz) !== run.sz : !run.sizeImplicit))
    out = out.replace(/(<a:rPr\b[^>]*?)\ssz="\d+"/g, '$1')
  const statedColor = /<a:rPr\b[^>]*>\s*<a:solidFill>\s*<a:srgbClr val="([0-9A-Fa-f]{6})"\/>/.exec(
    out,
  )?.[1]
  if (run.color && statedColor?.toUpperCase() !== run.color.toUpperCase())
    out = out.replace(
      /(<a:rPr\b[^>]*>)\s*<a:solidFill>\s*<a:srgbClr val="[0-9A-Fa-f]{6}"\/>\s*<\/a:solidFill>/g,
      '$1',
    )
  return out === math[0]
    ? rawXml
    : rawXml.slice(0, math.index) + out + rawXml.slice(math.index + math[0].length)
}

/**
 * The equation in `rawXml` at this size and colour, or null when it cannot be
 * typeset here (no outlines from the provider, or a glyph no font has).
 */
export function layoutEquation(
  rawXml: string,
  fontFamily: string,
  fontSizePx: number,
  color: string,
  metrics: FontMetricsProvider,
  /** an equation wider than this breaks into lines at its operators */
  breakWidthPx?: number,
): EquationBox | null {
  if (!metrics.glyphOutline) return null
  let cache = typesetCache.get(metrics)
  if (!cache) typesetCache.set(metrics, (cache = new Map()))
  const k = fontSizePx / 1000
  let key = `${fontFamily}|${rawXml}`
  let t = cache.get(key)
  if (t === undefined) t = remember(cache, key, typeset(rawXml, fontFamily, metrics))
  // an equation inside a line breaks too once it is wider than a whole line: it could never fit
  if (t && breakWidthPx != null && t.w * k > breakWidthPx) {
    // in steps of a tenth of an em, so a box being resized does not typeset at every pixel
    const max = Math.max(Math.floor(breakWidthPx / k / 100) * 100, 2000)
    key = `${max}|${key}`
    let broken = cache.get(key)
    if (broken === undefined)
      broken = remember(cache, key, typeset(rawXml, fontFamily, metrics, max))
    t = broken ?? t
  }
  if (!t) return null
  const widthPx = t.w * k
  const ascentPx = t.asc * k
  const descentPx = t.desc * k
  const imageKey = `${r2(fontSizePx)}|${color}|${key}`
  let image = imageCache.get(imageKey)
  if (!image) {
    const rgb = color.slice(0, 7)
    const alpha = color.length === 9 ? parseInt(color.slice(7), 16) / 255 : 1
    const svg =
      `<svg xmlns="http://www.w3.org/2000/svg" width="${r2(widthPx)}" height="${r2(ascentPx + descentPx)}" ` +
      `viewBox="0 0 ${r2(t.w)} ${r2(t.asc + t.desc)}"><g fill="${rgb}" color="${rgb}"` +
      `${alpha < 1 ? ` opacity="${r2(alpha)}"` : ''}>${t.body}</g></svg>`
    image = remember(imageCache, imageKey, `data:image/svg+xml;base64,${btoa(svg)}`)
  }
  return { widthPx, ascentPx, descentPx, image }
}
