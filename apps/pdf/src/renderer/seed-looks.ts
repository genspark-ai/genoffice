/** A box's own looks while its editor is open. The floating textarea draws the whole
    draft in one face, but a box is a stack of paragraphs whose lines may each be set
    in another face, weight or size (a SemiBold "Bill to" over a Regular address).
    The draft keeps one *seed look* key per code unit of its value — the original
    line's pdf.js font id and size — so the editor mirror can draw every char the way
    the page does. Display-only: seed looks never become style runs and never count
    as a change (the engine keeps each run's own face by itself). */

import type { CSSProperties } from 'react'
import { mapCharColors } from './color-runs'
import type { DocFontStyle } from './doc-font'
import { blockText } from './text-wrap'

/** Key of one original line's look: size (pt, 2 decimals) and pdf.js font id */
export const seedLookKey = (font: string | undefined, size: number): string =>
  `${Math.round(size * 100) / 100}@${font ?? ''}`

export function parseSeedLookKey(key: string): { font?: string; size: number } | null {
  const at = key.indexOf('@')
  if (at <= 0) return null
  const size = Number(key.slice(0, at))
  if (!Number.isFinite(size) || size <= 0) return null
  const font = key.slice(at + 1)
  return font ? { font, size } : { size }
}

/** Keep seed looks aligned with the draft through a value change (same localized
    prefix/suffix diff as spliceCharColors). Inserted text takes the look of the char
    before it; at a paragraph start (the value's start or right after a '\n') the
    char after it, when that one sits in the same paragraph — how the engine picks
    the face of typed text. */
export function spliceSeedLooks(
  oldValue: string,
  looks: readonly string[],
  newValue: string,
): string[] {
  let p = 0
  const maxP = Math.min(oldValue.length, newValue.length)
  while (p < maxP && oldValue[p] === newValue[p]) p++
  let s = 0
  const maxS = maxP - p
  while (s < maxS && oldValue[oldValue.length - 1 - s] === newValue[newValue.length - 1 - s]) s++
  const before = p > 0 ? looks[p - 1] : undefined
  const afterAt = oldValue.length - s
  const after = afterAt < oldValue.length && oldValue[afterAt] !== '\n' ? looks[afterAt] : undefined
  const paraStart = p === 0 || newValue[p - 1] === '\n'
  const inherited = (paraStart ? (after ?? before) : (before ?? after)) ?? ''
  return [
    ...looks.slice(0, p),
    ...Array<string>(newValue.length - p - s).fill(inherited),
    ...looks.slice(afterAt),
  ]
}

/** Seed looks of a box over `value`: each char keyed by its own line's look.
    `value` is the box's logical text (blockText) or a text one edit away from it
    (folded pending edits, a reopened draft) — aligned through spliceSeedLooks then.
    undefined when every line shares one look: the editor's base face draws them. */
export function blockSeedLooks(
  lines: readonly { text: string; font?: string; fontSize: number }[],
  breaks: readonly number[] | undefined,
  value: string,
): string[] | undefined {
  const keys = lines.map((l) => seedLookKey(l.font, l.fontSize))
  if (keys.every((k) => k === keys[0])) return undefined
  // Lines side by side, each char keyed by its line; blockText only rearranges the
  // whitespace between them, so non-whitespace chars pair up in order
  let src = ''
  const srcLooks: string[] = []
  for (const [i, l] of lines.entries()) {
    const text = i < lines.length - 1 ? `${l.text}\n` : l.text
    src += text
    for (let k = 0; k < text.length; k++) srcLooks.push(keys[i]!)
  }
  const text = blockText({ lines, breaks })
  const onText = mapCharColors(src, srcLooks, text)
  // Leading whitespace has no char before it to inherit from
  const first = onText.find((k) => k) ?? ''
  for (let i = 0; i < onText.length && !onText[i]; i++) onText[i] = first
  return value === text ? onText : spliceSeedLooks(text, onText, value)
}

/** What the editor draws its text in when no seed look applies */
export interface SeedBase {
  /** The draft's base face (seedFont); undefined = not resolved yet */
  face?: DocFontStyle
  /** The draft's font size (pt) */
  fontSize: number
}

/** CSS a seed look needs over the editor's base face: only the properties that
    differ (family, weight, slant, size); {} when the look is the base one or its
    face is not resolved yet */
export function seedLookCss(
  key: string,
  faces: ReadonlyMap<string, DocFontStyle>,
  base: SeedBase,
  scale: number,
): CSSProperties {
  const look = parseSeedLookKey(key)
  if (!look) return {}
  const css: CSSProperties = {}
  const face = look.font ? faces.get(look.font) : undefined
  if (face && base.face) {
    if (face.css !== base.face.css) css.fontFamily = face.css
    if ((face.weight ?? 400) !== (base.face.weight ?? 400)) css.fontWeight = face.weight ?? 400
    if (!!face.italic !== !!base.face.italic) css.fontStyle = face.italic ? 'italic' : 'normal'
  }
  // Sizes read off glyph boxes carry a little noise: a hair apart is the same size
  if (Math.abs(look.size - base.fontSize) > Math.max(0.05, base.fontSize * 0.02))
    css.fontSize = look.size * scale * 0.92
  return css
}

/** Seed looks the editor must draw: per char the look key where it differs from
    the base ('' where it matches). undefined = nothing to draw (no seed looks, none
    differ, or the looks fell out of step with the value). */
export function seedDisplayLooks(
  value: string,
  looks: readonly string[] | undefined,
  faces: ReadonlyMap<string, DocFontStyle>,
  base: SeedBase,
): string[] | undefined {
  if (!looks || looks.length !== value.length || !base.face) return undefined
  const differs = new Map<string, boolean>()
  let any = false
  const out = looks.map((k) => {
    let d = differs.get(k)
    if (d === undefined) {
      d = Object.keys(seedLookCss(k, faces, base, 1)).length > 0
      differs.set(k, d)
    }
    if (d) any = true
    return d ? k : ''
  })
  return any ? out : undefined
}

/** Consecutive runs of the editor mirror: equal selection style and equal seed look */
export function mirrorSegments(
  value: string,
  charStyles: readonly string[] | undefined,
  looks: readonly string[] | undefined,
): { text: string; style: string; look: string }[] {
  const segs: { text: string; style: string; look: string }[] = []
  for (let i = 0; i < value.length; i++) {
    const style = charStyles?.[i] ?? ''
    const look = looks?.[i] ?? ''
    const last = segs[segs.length - 1]
    if (last && last.style === style && last.look === look) last.text += value[i]!
    else segs.push({ text: value[i]!, style, look })
  }
  return segs.length ? segs : [{ text: value, style: '', look: '' }]
}
