import { normalizeHex } from './color'
import { child, childrenNamed, type XmlNode } from './xml'

export type ThemeRole = 'fill' | 'line' | 'text'

interface ColorSpec {
  /** a hex value, a scheme slot name, or `phClr` for the shape's quick-style color */
  base: string
  mods: [name: string, value: number][]
}

interface LineExtras {
  pattern: number
  begin: number
  end: number
}

interface StyleSet {
  fill: (ColorSpec | null)[]
  unfilled: boolean[]
  line: { color: ColorSpec | null; weight: number }[]
  font: (ColorSpec | null)[]
  extras: LineExtras[]
}

export interface VisioTheme {
  slots: Map<string, string>
  variationColors: string[][]
  variationStyles: Record<ThemeRole, number>[][]
  shape: StyleSet
  connector: StyleSet
}

/** The quick-style cells that pick a shape's entry in the theme. */
export interface QuickStyle {
  color: number
  matrix: number
  variationColor: number
  variationStyle: number
  connector: boolean
}

const EMU_PER_INCH = 914400

function descendant(node: XmlNode | undefined, name: string): XmlNode | undefined {
  if (!node) return undefined
  for (const candidate of node.children) {
    if (candidate.name === name) return candidate
    const deeper = descendant(candidate, name)
    if (deeper) return deeper
  }
  return undefined
}

function colorSpec(holder: XmlNode | undefined): ColorSpec | null {
  const node = holder?.children.find((c) => c.name === 'srgbClr' || c.name === 'schemeClr')
  if (!node) return null
  const base = node.name === 'srgbClr' ? normalizeHex(node.attrs.val) : node.attrs.val
  if (!base) return null
  const mods: ColorSpec['mods'] = []
  for (const mod of node.children) {
    const value = Number(mod.attrs.val)
    if (Number.isFinite(value)) mods.push([mod.name, value / 100000])
  }
  return { base, mods }
}

// A gradient is read as its first stop.
function fillSpec(node: XmlNode): ColorSpec | null {
  if (node.name === 'solidFill') return colorSpec(node)
  if (node.name === 'gradFill') return colorSpec(descendant(node, 'gs'))
  return null
}

function styleSet(scheme: XmlNode | undefined, fonts: XmlNode | undefined): StyleSet {
  return {
    fill: (child(scheme, 'fillStyleLst')?.children ?? []).map(fillSpec),
    unfilled: (child(scheme, 'fillStyleLst')?.children ?? []).map((fill) => fill.name === 'noFill'),
    line: childrenNamed(child(scheme, 'lnStyleLst'), 'ln').map((ln) => ({
      color: colorSpec(child(ln, 'solidFill')),
      weight: Number(ln.attrs.w) / EMU_PER_INCH,
    })),
    font: childrenNamed(fonts, 'fontProps').map((props) => colorSpec(child(props, 'color'))),
    extras: [],
  }
}

function lineExtras(list: XmlNode | undefined): LineExtras[] {
  return childrenNamed(list, 'lineStyle').map((style) => {
    const ex = child(style, 'lineEx')
    const value = (name: string, fallback: number): number => {
      const parsed = Number(ex?.attrs[name])
      return Number.isFinite(parsed) ? parsed : fallback
    }
    return { pattern: value('pattern', 1), begin: value('start', 0), end: value('end', 0) }
  })
}

export function readTheme(root: XmlNode | undefined): VisioTheme {
  const elements = child(root, 'themeElements')
  const scheme = child(elements, 'clrScheme')
  const slots = new Map<string, string>()
  for (const slot of scheme?.children ?? []) {
    const color = slot.children[0]
    const hex = normalizeHex(color?.attrs.val) ?? normalizeHex(color?.attrs.lastClr)
    if (hex) slots.set(slot.name, hex)
  }
  const background = normalizeHex(descendant(scheme, 'bkgnd')?.children[0]?.attrs.val)
  if (background) slots.set('bkgnd', background)
  const variationColors = childrenNamed(
    descendant(scheme, 'variationClrSchemeLst'),
    'variationClrScheme',
  ).map((variation) =>
    variation.children.map((color) => normalizeHex(color.children[0]?.attrs.val) ?? '#000000'),
  )
  const index = (raw: string | undefined): number => Math.trunc(Number(raw)) || 0
  const variationStyles = childrenNamed(
    descendant(elements, 'variationStyleSchemeLst'),
    'variationStyleScheme',
  ).map((variation) =>
    childrenNamed(variation, 'varStyle').map((style) => ({
      fill: index(style.attrs.fillIdx),
      line: index(style.attrs.lineIdx),
      text: index(style.attrs.fontIdx),
    })),
  )
  const fonts = descendant(elements, 'fontStylesGroup')
  const lines = descendant(elements, 'lineStyles')
  const shape = styleSet(child(elements, 'fmtScheme'), child(fonts, 'fontStyles'))
  const connector = styleSet(
    descendant(elements, 'fmtConnectorScheme'),
    child(fonts, 'connectorFontStyles'),
  )
  shape.extras = lineExtras(child(lines, 'fmtSchemeLineStyles'))
  connector.extras = lineExtras(child(lines, 'fmtConnectorSchemeLineStyles'))
  return { slots, variationColors, variationStyles, shape, connector }
}

const INDEXED = ['dk1', 'lt1', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6']

function indexedColor(theme: VisioTheme, quick: QuickStyle): string | undefined {
  if (quick.color >= 100) {
    const variation = theme.variationColors[quick.variationColor] ?? theme.variationColors[0]
    // 200 and up name the same seven colors as 100 and up.
    return variation?.[quick.color % 100]
  }
  return theme.slots.get(quick.color === 8 ? 'bkgnd' : (INDEXED[quick.color] ?? ''))
}

function channels(hex: string): [number, number, number] {
  return [1, 3, 5].map((at) => parseInt(hex.slice(at, at + 2), 16) / 255) as [
    number,
    number,
    number,
  ]
}

function toHex(rgb: number[]): string {
  return `#${rgb
    .map((value) =>
      Math.max(0, Math.min(255, Math.round(value * 255)))
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')}`
}

function toHsl([r, g, b]: number[]): [number, number, number] {
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  const l = (max + min) / 2
  if (max === min) return [0, 0, l]
  const d = max - min
  const s = d / (1 - Math.abs(2 * l - 1))
  const h = max === r ? ((g - b) / d + 6) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4
  return [h, s, l]
}

function fromHsl([h, s, l]: number[]): number[] {
  const c = (1 - Math.abs(2 * l - 1)) * s
  const x = c * (1 - Math.abs((h % 2) - 1))
  const m = l - c / 2
  const [r, g, b] =
    h < 1
      ? [c, x, 0]
      : h < 2
        ? [x, c, 0]
        : h < 3
          ? [0, c, x]
          : h < 4
            ? [0, x, c]
            : h < 5
              ? [x, 0, c]
              : [c, 0, x]
  return [r + m, g + m, b + m]
}

const linear = (c: number): number => (c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4)
const gamma = (c: number): number => (c <= 0.0031308 ? c * 12.92 : 1.055 * c ** (1 / 2.4) - 0.055)

function modified(hex: string, mods: ColorSpec['mods']): string {
  let rgb: number[] = channels(hex)
  const clamp = (value: number): number => Math.max(0, Math.min(1, value))
  for (const [name, value] of mods) {
    // a shade darkens the light, not the stored value: the line colours Visio caches say so
    if (name === 'tint') rgb = rgb.map((c) => c * value + (1 - value))
    else if (name === 'shade') rgb = rgb.map((c) => gamma(linear(c) * value))
    else if (name === 'lumMod' || name === 'lumOff' || name === 'satMod') {
      const hsl = toHsl(rgb)
      if (name === 'lumMod') hsl[2] = clamp(hsl[2] * value)
      else if (name === 'lumOff') hsl[2] = clamp(hsl[2] + value)
      else hsl[1] = clamp(hsl[1] * value)
      rgb = fromHsl(hsl)
    }
  }
  return toHex(rgb)
}

function styleIndex(theme: VisioTheme, role: ThemeRole, quick: QuickStyle): number {
  if (quick.matrix < 100) return quick.matrix
  const variation = theme.variationStyles[quick.variationStyle] ?? theme.variationStyles[0]
  return variation?.[quick.matrix - 100]?.[role] ?? 0
}

function entry<T>(list: T[], index: number): T | undefined {
  return index >= 1 ? list[Math.min(index, list.length) - 1] : undefined
}

/** The color the theme gives this role, or undefined when the theme has nothing for it. */
export function themeColor(
  theme: VisioTheme,
  role: ThemeRole,
  quick: QuickStyle,
): string | undefined {
  const set = quick.connector ? theme.connector : theme.shape
  const index = styleIndex(theme, role, quick)
  const spec =
    role === 'fill'
      ? entry(set.fill, index)
      : role === 'line'
        ? entry(set.line, index)?.color
        : entry(set.font, index)
  const placeholder = indexedColor(theme, quick)
  if (!spec) return index === 0 ? placeholder : undefined
  const base =
    spec.base === 'phClr'
      ? placeholder
      : spec.base.startsWith('#')
        ? spec.base
        : theme.slots.get(spec.base)
  return base === undefined ? undefined : modified(base, spec.mods)
}

export function themeUnfilled(theme: VisioTheme, quick: QuickStyle): boolean {
  const set = quick.connector ? theme.connector : theme.shape
  return entry(set.unfilled, styleIndex(theme, 'fill', quick)) === true
}

/** Line weight in inches. */
export function themeLineWeight(theme: VisioTheme, quick: QuickStyle): number | undefined {
  const set = quick.connector ? theme.connector : theme.shape
  const weight = entry(set.line, styleIndex(theme, 'line', quick))?.weight
  return weight !== undefined && Number.isFinite(weight) && weight > 0 ? weight : undefined
}

export function themeLineExtras(theme: VisioTheme, quick: QuickStyle): LineExtras | undefined {
  const set = quick.connector ? theme.connector : theme.shape
  const index = styleIndex(theme, 'line', quick)
  // The list carries one more entry than there are styles: the first is "no style".
  const styles = set.line.length
  return set.extras.length > styles ? set.extras[index] : entry(set.extras, index)
}
