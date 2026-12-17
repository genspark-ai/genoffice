/**
 * The deck style as data: named colors, fonts, text styles and box styles a
 * page refers to by name, so every page of a deck sets its titles, its cards
 * and its accents from one definition. A page that writes
 * `{"type":"text","style":"title","text":"…"}` is resolved here into the
 * explicit spec the parser takes, before containers are laid out.
 *
 * Free of the pptx engine: the renderer imports this file on its own.
 */
import { extractJsonObject, parseLenientJson } from './lenient-json'

export interface TextStyle {
  sizePt?: number
  bold?: boolean
  italic?: boolean
  /** A color name of the style, or a hex value */
  color?: string
  /** A font name of the style (`title`, `body`, …), or a family */
  font?: string
  spacingPt?: number
  align?: 'left' | 'center' | 'right' | 'justify'
  lineSpacingPct?: number
}

export type BoxStyle = Record<string, unknown>

export interface DeckStyle {
  v: 1
  /** Name → `#RRGGBB(AA)`; a page writes the name wherever a color goes */
  colors: Record<string, string>
  /** Backgrounds of the kinds of page that differ from `colors.background` */
  backgrounds: Record<string, string>
  fonts: Record<string, string>
  text: Record<string, TextStyle>
  boxes: Record<string, BoxStyle>
  /** What cannot be a value: mood, composition habits, what pages share, how the cover differs */
  language: string
}

const NAME = /^[a-z][a-zA-Z0-9_-]{0,31}$/
const HEX = /^#(?:[0-9a-f]{3}|[0-9a-f]{6}|[0-9a-f]{8})$/i
const TEXT_FIELDS = ['sizePt', 'bold', 'italic', 'color', 'font', 'spacingPt'] as const
const PARAGRAPH_FIELDS = ['align', 'lineSpacingPct'] as const
const BOX_FIELDS = [
  'fill',
  'gradient',
  'stroke',
  'radius',
  'shadow',
  'glow',
  'padding',
  'gap',
] as const
const ALIGN = new Set(['left', 'center', 'right', 'justify'])

type Raw = Record<string, unknown>

function record(v: unknown): Raw {
  return v && typeof v === 'object' && !Array.isArray(v) ? (v as Raw) : {}
}

function num(v: unknown): number | undefined {
  return typeof v === 'number' && Number.isFinite(v) ? v : undefined
}

function named<T>(raw: unknown, read: (v: unknown) => T | undefined): Record<string, T> {
  const out: Record<string, T> = {}
  for (const [name, value] of Object.entries(record(raw))) {
    if (!NAME.test(name)) continue
    const v = read(value)
    if (v !== undefined) out[name] = v
  }
  return out
}

/** The largest text a page sets: one word across a 1280px slide */
export const MAX_TEXT_PT = 400

function readTextStyle(v: unknown): TextStyle | undefined {
  const r = record(v)
  const size = num(r.sizePt)
  const spacing = num(r.spacingPt)
  const line = num(r.lineSpacingPct)
  const style: TextStyle = {
    ...(size ? { sizePt: Math.min(Math.max(size, 6), MAX_TEXT_PT) } : {}),
    ...(typeof r.bold === 'boolean' ? { bold: r.bold } : {}),
    ...(typeof r.italic === 'boolean' ? { italic: r.italic } : {}),
    ...(typeof r.color === 'string' && r.color.trim() ? { color: r.color.trim() } : {}),
    ...(typeof r.font === 'string' && r.font.trim() ? { font: r.font.trim() } : {}),
    ...(spacing !== undefined ? { spacingPt: spacing } : {}),
    ...(typeof r.align === 'string' && ALIGN.has(r.align)
      ? { align: r.align as TextStyle['align'] }
      : {}),
    ...(line ? { lineSpacingPct: line } : {}),
  }
  return Object.keys(style).length ? style : undefined
}

function readBoxStyle(v: unknown): BoxStyle | undefined {
  const r = record(v)
  const style: BoxStyle = {}
  for (const k of BOX_FIELDS) if (r[k] != null) style[k] = r[k]
  return Object.keys(style).length ? style : undefined
}

/**
 * The style a model wrote, or undefined when the text is not a style object
 * (a Style Skill in prose, a style the user typed): such a deck has no named
 * styles and its pages write every value out.
 */
export function parseDeckStyle(
  raw: string,
): { ok: true; style: DeckStyle } | { ok: false; error: string } {
  const text = String(raw ?? '')
  const start = text.indexOf('{')
  const end = text.lastIndexOf('}')
  if (start < 0 || end <= start) return { ok: false, error: 'no JSON object found in the output' }
  const parsed = parseLenientJson(text.slice(start, end + 1))
  if (!parsed.ok) return { ok: false, error: `invalid JSON: ${parsed.error}` }
  const root = record(parsed.value)
  const rawColors = record(root.colors)
  const hex = (v: unknown) => (typeof v === 'string' && HEX.test(v.trim()) ? v.trim() : undefined)
  const colors = named(rawColors, hex)
  if (!colors.background || !colors.text) {
    return {
      ok: false,
      error: '"colors" needs at least "background" and "text" as #RRGGBB values',
    }
  }
  const fonts = named(root.fonts, (v) =>
    typeof v === 'string' && v.trim() ? v.trim().slice(0, 80) : undefined,
  )
  if (!fonts.body) return { ok: false, error: '"fonts" needs at least "body"' }
  const textStyles = named(root.text, readTextStyle)
  if (Object.keys(textStyles).length === 0) {
    return { ok: false, error: '"text" needs at least one named text style' }
  }
  return {
    ok: true,
    style: {
      v: 1,
      colors,
      backgrounds: named(rawColors.backgrounds, hex),
      fonts,
      text: textStyles,
      boxes: named(root.boxes, readBoxStyle),
      language: typeof root.language === 'string' ? root.language.trim() : '',
    },
  }
}

/**
 * The style as the text a request carries and a template stores: canonical
 * JSON, one line per part, so it reads as a table and costs no indentation.
 */
export function formatDeckStyle(style: DeckStyle): string {
  const hasBackgrounds = Object.keys(style.backgrounds).length > 0
  const parts: [string, unknown][] = [
    ['v', style.v],
    ['colors', hasBackgrounds ? { ...style.colors, backgrounds: style.backgrounds } : style.colors],
    ['fonts', style.fonts],
    ['text', style.text],
    ['boxes', style.boxes],
    ['language', style.language],
  ]
  return `{\n${parts.map(([k, v]) => `${JSON.stringify(k)}: ${JSON.stringify(v)}`).join(',\n')}\n}`
}

/** Every family the style names: its font table, and families a text style writes directly. */
export function deckStyleFamilies(style: DeckStyle): string[] {
  const out = new Set(Object.values(style.fonts))
  for (const t of Object.values(style.text)) {
    if (t.font && !(t.font in style.fonts)) out.add(t.font)
  }
  return [...out]
}

/**
 * The same style with each family passed through `map` (a font the machine
 * lacks swapped for one it has); `slot` is the font table name the family
 * sits under, absent for a family a text style writes directly.
 */
export function mapDeckStyleFamilies(
  style: DeckStyle,
  map: (family: string, slot?: string) => string,
): DeckStyle {
  return {
    ...style,
    fonts: Object.fromEntries(Object.entries(style.fonts).map(([k, f]) => [k, map(f, k)])),
    text: Object.fromEntries(
      Object.entries(style.text).map(([k, t]) => [
        k,
        t.font && !(t.font in style.fonts) ? { ...t, font: map(t.font) } : t,
      ]),
    ),
  }
}

const COLOR_KEYS = new Set(['color', 'fill', 'highlight', 'background'])

/**
 * A page with its style names resolved: text and box styles merged under what
 * the element writes itself, the `"text"` short form turned into paragraphs,
 * color and font names replaced by their values. Returns the page as given
 * when it uses none of these, and what it could not resolve as warnings in the
 * parser's own wording (`element 3.1: …`).
 */
export function resolvePageStyles(
  page: unknown,
  style: DeckStyle,
): { page: unknown; warnings: string[] } {
  const root = record(page)
  if (!Array.isArray(root.elements)) return { page, warnings: [] }
  const warnings: string[] = []
  let changed = false

  const color = (v: unknown): unknown => {
    if (typeof v !== 'string' || HEX.test(v)) return v
    const hex = style.colors[v]
    if (hex) changed = true
    return hex ?? v
  }
  const fontOf = (name: string): string => {
    const found = style.fonts[name]
    if (found) changed = true
    return found ?? name
  }
  const colorsIn = (v: unknown): unknown => {
    if (Array.isArray(v)) return v.map(colorsIn)
    if (!v || typeof v !== 'object') return v
    const out: Raw = {}
    for (const [k, value] of Object.entries(v as Raw)) {
      if (COLOR_KEYS.has(k)) out[k] = typeof value === 'string' ? color(value) : colorsIn(value)
      else if (k === 'colors' && Array.isArray(value)) out[k] = value.map(color)
      // a font table name, wherever a font goes: a run, a table, a table cell
      else if (k === 'font' && typeof value === 'string') out[k] = fontOf(value)
      else out[k] = colorsIn(value)
    }
    return out
  }

  const textStyle = (name: unknown, where: string): TextStyle => {
    if (name === undefined) return {}
    const found = typeof name === 'string' ? style.text[name] : undefined
    if (!found)
      warnings.push(`${where}: unknown style "${String(name)}", its text keeps the defaults`)
    else changed = true
    return found ?? {}
  }
  // A style that sets no color is in the deck's text color, not the file format's black.
  const elementTextStyle = (name: unknown, where: string): TextStyle => {
    const found = textStyle(name, where)
    return Object.keys(found).length && found.color === undefined
      ? { ...found, color: 'text' }
      : found
  }
  const boxStyle = (name: unknown, where: string): BoxStyle => {
    if (name === undefined) return {}
    const found = typeof name === 'string' ? style.boxes[name] : undefined
    if (!found) warnings.push(`${where}: unknown style "${String(name)}", left out`)
    else changed = true
    return found ?? {}
  }
  const family = (font: unknown): unknown => {
    if (typeof font !== 'string' || !style.fonts[font]) return font
    changed = true
    return style.fonts[font]
  }

  const styledRun = (run: unknown, base: TextStyle, where: string): Raw => {
    const r = record(run)
    const { style: name, ...own } = r
    const merged: Raw = {}
    const from = { ...base, ...textStyle(name, where) }
    for (const k of TEXT_FIELDS) if (from[k] !== undefined) merged[k] = from[k]
    const out = { ...merged, ...own }
    if (out.font !== undefined) out.font = family(out.font)
    return out
  }
  // Fields a text element writes beside its style (`{"style":"number","sizePt":80}`) win over it.
  const written = (el: Raw): TextStyle => {
    const out: Raw = {}
    for (const k of [...TEXT_FIELDS, ...PARAGRAPH_FIELDS]) if (el[k] !== undefined) out[k] = el[k]
    return out as TextStyle
  }
  const styledParagraphs = (el: Raw, where: string, own: TextStyle = {}): unknown => {
    const base = { ...elementTextStyle(el.style, where), ...own }
    const paragraphs = Array.isArray(el.paragraphs)
      ? el.paragraphs
      : typeof el.text === 'string'
        ? el.text.split('\n').map((line) => ({ runs: [{ text: line }] }))
        : undefined
    if (!paragraphs) return undefined
    if (!Array.isArray(el.paragraphs)) changed = true
    return paragraphs.map((p) => {
      const para = record(p)
      const out: Raw = {}
      for (const k of PARAGRAPH_FIELDS) if (base[k] !== undefined) out[k] = base[k]
      return {
        ...out,
        ...para,
        runs: (Array.isArray(para.runs) ? para.runs : []).map((r) => styledRun(r, base, where)),
      }
    })
  }

  const resolve = (raw: unknown, where: string): unknown => {
    const el = record(raw)
    const type = el.type
    if (type === 'row' || type === 'column' || type === 'shape') {
      const { style: name, textStyle: textName, ...own } = el
      const out: Raw = { ...boxStyle(name, where), ...own }
      if (type === 'shape') {
        const paragraphs = styledParagraphs({ ...own, style: textName }, where)
        if (paragraphs) out.paragraphs = paragraphs
        delete out.text
      } else if (Array.isArray(el.children)) {
        out.children = el.children.map((c, k) => resolve(c, `${where}.${k}`))
      }
      return out
    }
    if (type === 'text') {
      const { style: _style, text: _text, ...own } = el
      const beside = written(el)
      for (const k of Object.keys(beside)) delete own[k]
      if (Object.keys(beside).length) changed = true
      const paragraphs = styledParagraphs(el, where, beside)
      return paragraphs ? { ...own, paragraphs } : own
    }
    if (type === 'table') {
      const { style: name, ...own } = el
      const defaults: Raw = {}
      if (name !== undefined) {
        const base = elementTextStyle(name, where)
        for (const k of ['sizePt', 'color', 'font'] as const) {
          if (base[k] !== undefined) defaults[k] = k === 'font' ? family(base[k]) : base[k]
        }
      }
      // A cell may name a text style of its own (a header row set apart from the body).
      let cellStyled = false
      const rows = Array.isArray(el.rows)
        ? el.rows.map((row, r) =>
            Array.isArray(row)
              ? row.map((cell, c) => {
                  const rec = record(cell)
                  if (rec.style === undefined || typeof cell !== 'object') return cell
                  const { style: cellName, ...cellOwn } = rec
                  const found = textStyle(cellName, `${where}.rows[${r}][${c}]`)
                  const from: Raw = {}
                  for (const k of [...TEXT_FIELDS, 'align'] as const) {
                    if (found[k] !== undefined) from[k] = found[k]
                  }
                  cellStyled = true
                  const out: Raw = { ...from, ...cellOwn }
                  // A cell written as paragraphs is read from its runs, not from the cell's fields.
                  if (Array.isArray(rec.paragraphs))
                    out.paragraphs = rec.paragraphs.map((p) => {
                      const para = record(p)
                      const runs = Array.isArray(para.runs) ? para.runs : []
                      return {
                        ...(found.align !== undefined ? { align: found.align } : {}),
                        ...para,
                        runs: runs.map((run) => styledRun(run, found, where)),
                      }
                    })
                  return out
                })
              : row,
          )
        : undefined
      if (name === undefined && !cellStyled) return el
      changed = true
      return { ...defaults, ...own, ...(rows ? { rows } : {}) }
    }
    return el
  }

  const elements = root.elements.map((el, i) => colorsIn(resolve(el, `element ${i}`)))
  // The page's own background may name a kind of page the style gives a background for ("cover").
  const kind = typeof root.background === 'string' ? style.backgrounds[root.background] : undefined
  if (kind) changed = true
  const background = kind ?? color(root.background)
  if (!changed && warnings.length === 0) return { page, warnings }
  return {
    page: { ...root, ...(root.background !== undefined ? { background } : {}), elements },
    warnings,
  }
}

/** What a generated picture is told of the deck it is for: its palette and the style's own words. */
export function pictureLook(styleSkill: string | undefined): string {
  // read as the deck style itself is read: prose around the object and loose JSON are accepted
  const found = extractJsonObject(styleSkill ?? '')
  if (!found.ok || !found.value || typeof found.value !== 'object') return ''
  const style = found.value as { colors?: Record<string, unknown>; language?: unknown }
  const hex = (name: string) => {
    const v = style.colors?.[name]
    return typeof v === 'string' && /^#[0-9a-f]{6}$/i.test(v) ? `${name} ${v}` : []
  }
  const palette = ['background', 'text', 'accent1', 'accent2'].flatMap(hex).join(', ')
  // the paragraph ends with the page frame in numbers, which a picture has no use for
  const words = typeof style.language === 'string' ? style.language.trim().slice(0, 400) : ''
  return [
    'The picture is for a presentation slide.',
    palette ? `The deck's palette: ${palette}.` : '',
    words ? `The deck's look: ${words}` : '',
  ]
    .filter(Boolean)
    .join(' ')
}
