/**
 * A colours part whose lists hold several colours, on a drawing this app lays out: each
 * shape painted as a node takes the colour of its place in the list, as PowerPoint gives
 * them. A list of one colour is what the layout has already used.
 */
import { DGM_COLORS_ID, dgmBaseId, dgmPartId, type DgmStyleLabel } from './dgm-model'

const OWN_COLORS = DGM_COLORS_ID.replace(/accent1$/, '')
const COLOR = /<a:(\w+Clr)\b[^>]*?(?:\/>|>[\s\S]*?<\/a:\1>)/g
const SHAPE = /<dsp:sp\b[^>]*>[\s\S]*?<\/dsp:sp>/g
const LINE = /<a:ln\b[^>]*?(?:\/>|>[\s\S]*?<\/a:ln>)/
const SOLID = /<a:solidFill>[\s\S]*?<\/a:solidFill>/
const FONT_REF = /(<a:fontRef\b[^>]*>)[\s\S]*?(<\/a:fontRef>)/

interface ColorList {
  colors: string[]
  meth: string
}

function colorList(block: string, list: string): ColorList {
  const m = new RegExp(`<dgm:${list}\\b([^>]*?)(?:\\/>|>([\\s\\S]*?)<\\/dgm:${list}>)`).exec(block)
  return {
    colors: (m?.[2] ?? '').match(COLOR) ?? [],
    meth: /\bmeth="(\w+)"/.exec(m?.[1] ?? '')?.[1] ?? 'repeat',
  }
}

/**
 * Where the i-th of `count` shapes stands in a list of `n` colours, as PowerPoint places it:
 * `repeat` takes them in turn; `span` spreads the list from the first shape to the last;
 * `cycle` goes through it to the middle shape and back.
 */
export function listPosition(meth: string, i: number, count: number, n: number): number {
  if (n <= 1) return 0
  if (meth === 'span') return count > 1 ? (i / (count - 1)) * (n - 1) : 0
  if (meth === 'cycle') {
    const half = count / 2
    return half > 0 ? ((i <= half ? i : count - i) / half) * (n - 1) : 0
  }
  return i % n
}

type Rgb = [number, number, number]

interface Hsl {
  /** null for a grey, which has no hue */
  h: number | null
  s: number
  l: number
}

function readColor(hex: string): { rgb: Rgb; a: number } | null {
  const m = /^#?([0-9a-f]{6})([0-9a-f]{2})?$/i.exec(hex)
  if (!m) return null
  const rgb = [0, 2, 4].map((at) => parseInt(m[1]!.slice(at, at + 2), 16) / 255) as Rgb
  return { rgb, a: m[2] ? parseInt(m[2], 16) / 255 : 1 }
}

function toHsl([r, g, b]: Rgb): Hsl {
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  const l = (max + min) / 2
  const d = max - min
  if (d === 0) return { h: null, s: 0, l }
  const h = max === r ? ((g - b) / d) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4
  return { h: (h * 60 + 360) % 360, s: d / (1 - Math.abs(2 * l - 1)), l }
}

const unit = (v: number): number => Math.min(1, Math.max(0, v))

/**
 * A colour of a hue, a saturation and a luminance, as PowerPoint makes it: the saturation is
 * not held to its range, the channels are. A grey given a saturation comes out red to
 * orange, its blue channel below the other two; PowerPoint paints it so.
 */
function fromHsl({ h, s, l }: Hsl): Rgb {
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s
  const p = 2 * l - q
  if (h == null) return [unit(q), unit(p), unit(3 * p - 2 * q)]
  const channel = (turn: number): number => {
    const t = ((turn % 1) + 1) % 1
    if (t < 1 / 6) return p + (q - p) * 6 * t
    if (t < 1 / 2) return q
    return t < 2 / 3 ? p + (q - p) * (2 / 3 - t) * 6 : p
  }
  return [h / 360 + 1 / 3, h / 360, h / 360 - 1 / 3].map((t) => unit(channel(t))) as Rgb
}

/**
 * A colour moved in hue, then saturation, then luminance, each on the colour the step
 * before left: the order PowerPoint writes its offsets in and applies them. A hue offset
 * does nothing to a grey.
 */
export function offsetColor(rgb: Rgb, hue: number, sat: number, lum: number): Rgb {
  let at = rgb
  const a = toHsl(at)
  if (a.h != null && hue) at = fromHsl({ ...a, h: (((a.h + hue) % 360) + 360) % 360 })
  if (sat) {
    const b = toHsl(at)
    at = fromHsl({ ...b, s: b.s + sat })
  }
  if (lum) {
    const c = toHsl(at)
    const l = unit(c.l + lum)
    at = c.h == null ? [l, l, l] : fromHsl({ ...c, l })
  }
  return at
}

function colorXml(rgb: Rgb, a: number): string {
  const hex = rgb
    .map((v) =>
      Math.round(unit(v) * 255)
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')
    .toUpperCase()
  return a >= 0.9995
    ? `<a:srgbClr val="${hex}"/>`
    : `<a:srgbClr val="${hex}"><a:alpha val="${Math.round(a * 100000)}"/></a:srgbClr>`
}

/**
 * The colour a part of the way from one of a list to the next. PowerPoint gives the first
 * colour offsets of hue, saturation, luminance and alpha, each that part of the difference
 * between the two (the hue's taken straight, not the short way round), and paints the
 * offsets one after another. From a grey that does not arrive at the second colour, so the
 * last shape is worked out too. The nearer of the two where the theme's colours are not at hand.
 */
function between(
  from: string,
  to: string,
  part: number,
  resolve: ((colorXml: string) => string | undefined) | undefined,
): string {
  const a = readColor(resolve?.(from) ?? '')
  const b = readColor(resolve?.(to) ?? '')
  if (!a || !b) return part < 0.5 ? from : to
  const [p, q] = [toHsl(a.rgb), toHsl(b.rgb)]
  if (part >= 1 && p.h != null) return to
  return colorXml(
    offsetColor(a.rgb, ((q.h ?? 0) - (p.h ?? 0)) * part, (q.s - p.s) * part, (q.l - p.l) * part),
    a.a + (b.a - a.a) * part,
  )
}

function pick(
  { colors, meth }: ColorList,
  i: number,
  count: number,
  resolve: ((colorXml: string) => string | undefined) | undefined,
): string | undefined {
  const at = listPosition(meth, i, count, colors.length)
  const low = Math.floor(at)
  const part = at - low
  if (part >= 1e-9 && low + 1 < colors.length)
    return between(colors[low]!, colors[low + 1]!, part, resolve)
  // a colour of the list itself, unless the way to it began at a grey
  return low > 0 && meth !== 'repeat'
    ? between(colors[low - 1]!, colors[low]!, 1, resolve)
    : colors[low]
}

export const isOwnDgmColors = (colorsXml: string | null | undefined): boolean =>
  dgmBaseId(dgmPartId(colorsXml) ?? '').startsWith(OWN_COLORS)

/**
 * The drawing with the colours of a part's lists on the shapes painted as nodes, in their
 * order: fill, outline and text. The drawing as it is for a part that says one colour for
 * each, which the layout has already used.
 */
export function paletteDrawing(
  drawingXml: string,
  colorsXml: string | undefined,
  label: DgmStyleLabel,
  resolve?: (colorXml: string) => string | undefined,
): string {
  if (!colorsXml) return drawingXml
  const block = new RegExp(
    `<dgm:styleLbl\\b[^>]*\\bname="${label}"[^>]*>([\\s\\S]*?)<\\/dgm:styleLbl>`,
  ).exec(colorsXml)?.[1]
  if (!block) return drawingXml
  const fills = colorList(block, 'fillClrLst')
  const lines = colorList(block, 'linClrLst')
  const texts = colorList(block, 'txFillClrLst')
  const first = fills.colors[0]
  if (!first || (fills.colors.length <= 1 && lines.colors.length <= 1 && texts.colors.length <= 1))
    return drawingXml
  const asNode = `<a:solidFill>${first}</a:solidFill>`
  const painted = (sp: string): boolean => {
    const spPr = /<dsp:spPr>([\s\S]*?)<\/dsp:spPr>/.exec(sp)?.[1] ?? ''
    const ln = LINE.exec(spPr)?.[0]
    return SOLID.exec(ln ? spPr.replace(ln, '') : spPr)?.[0] === asNode
  }
  const count = (drawingXml.match(SHAPE) ?? []).filter(painted).length
  let i = -1
  return drawingXml.replace(SHAPE, (sp) => {
    if (!painted(sp)) return sp
    i++
    const fill = pick(fills, i, count, resolve)
    const line = pick(lines, i, count, resolve)
    const text = pick(texts, i, count, resolve)
    let out = sp.replace(asNode, () => `<a:solidFill>${fill}</a:solidFill>`)
    const ln = LINE.exec(out)?.[0]
    if (line && ln && SOLID.test(ln))
      out = out.replace(ln, () => ln.replace(SOLID, () => `<a:solidFill>${line}</a:solidFill>`))
    if (text && texts.colors.length > 1 && out.includes('<dsp:txBody>'))
      out = out.replace(FONT_REF, (_m, open: string, close: string) => open + text + close)
    return out
  })
}
