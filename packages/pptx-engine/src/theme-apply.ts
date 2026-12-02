/**
 * Theme application (Design tab theme gallery) — rewrites <a:clrScheme> and
 * <a:fontScheme> of every ppt/theme/theme*.xml in the package, in place.
 *
 * Semantics match PowerPoint: content referencing schemeClr / +mj-lt / +mn-lt
 * follows the new theme; content with explicit srgbClr / explicit fonts stays
 * as-is. After rewriting, the caller (main process) must save→reopen to reparse
 * the inheritance chain so elements' resolved colors/fonts refresh.
 *
 * Exception: theme parts are the sole exemption from the "never write back
 * layout/master/theme" rule — the whole point of the theme gallery is to replace
 * the theme; layout/master themselves are still untouched.
 */
import type { OpenedPptx } from './index'
import { escapeXmlAttr } from './xml-utils'

/** One theme definition: 12 scheme colors + optional heading/body fonts. */
export interface ThemeSpec {
  name: string
  /** dk1/lt1/dk2/lt2/accent1..6/hlink/folHlink → #RRGGBB (upper or lower case) */
  colors: Record<string, string>
  /** Heading (title) Latin font; original theme kept if unset */
  majorFont?: string
  /** Body Latin font; original theme kept if unset */
  minorFont?: string
}

const SCHEME_KEYS = [
  'dk1',
  'lt1',
  'dk2',
  'lt2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
] as const

const hex6 = (c: string) => c.replace(/^#/, '').slice(0, 6).toUpperCase()

/** Rewrite a theme XML's clrScheme/fontScheme; returned as-is if the scheme structure is missing. */
export function patchThemeXml(xml: string, spec: ThemeSpec): string {
  let out = xml
  // Colors: replace the whole <a:dk1>…</a:dk1> section per key (sysClr/srgbClr both become srgbClr)
  for (const key of SCHEME_KEYS) {
    const color = spec.colors[key]
    if (!color) continue
    out = out.replace(
      new RegExp(`<a:${key}>[\\s\\S]*?</a:${key}>`),
      `<a:${key}><a:srgbClr val="${hex6(color)}"/></a:${key}>`,
    )
  }
  out = out.replace(/(<a:clrScheme name=")[^"]*(")/, `$1${escapeXmlAttr(spec.name)}$2`)
  // Fonts: replace only the major/minor Latin typeface; East Asian / cs kept
  if (spec.majorFont) {
    out = out.replace(
      /(<a:majorFont>[\s\S]*?<a:latin[^>]*typeface=")[^"]*(")/,
      `$1${escapeXmlAttr(spec.majorFont)}$2`,
    )
  }
  if (spec.minorFont) {
    out = out.replace(
      /(<a:minorFont>[\s\S]*?<a:latin[^>]*typeface=")[^"]*(")/,
      `$1${escapeXmlAttr(spec.minorFont)}$2`,
    )
  }
  return out
}

const THEME_PART_RE = /^ppt\/theme\/theme\d+\.xml$/

/** Apply the theme to all theme parts in the package; returns the number rewritten. */
export function applyThemeToArchive(opened: OpenedPptx, spec: ThemeSpec): number {
  const { archive } = opened
  let patched = 0
  for (const path of [...archive.entries.keys()]) {
    if (!THEME_PART_RE.test(path)) continue
    const xml = archive.readText(path)
    if (!xml) continue
    const next = patchThemeXml(xml, spec)
    if (next !== xml) {
      archive.entries.set(path, Buffer.from(next, 'utf8'))
      patched++
    }
  }
  return patched
}

/** The colour scheme of the deck's first theme part: its name and the twelve slots as RRGGBB */
export function readThemeScheme(
  opened: OpenedPptx,
): { name: string; colors: Record<string, string> } | null {
  const { archive } = opened
  const path = [...archive.entries.keys()]
    .filter((p) => THEME_PART_RE.test(p))
    .sort((a, b) => Number(/(\d+)\.xml$/.exec(a)![1]) - Number(/(\d+)\.xml$/.exec(b)![1]))[0]
  const xml = path ? archive.readText(path) : null
  const scheme = xml ? /<a:clrScheme\b[^>]*>[\s\S]*?<\/a:clrScheme>/.exec(xml)?.[0] : undefined
  if (!scheme) return null
  const colors: Record<string, string> = {}
  for (const key of SCHEME_KEYS) {
    const slot = new RegExp(`<a:${key}>([\\s\\S]*?)</a:${key}>`).exec(scheme)?.[1]
    const hex =
      (slot && /<a:srgbClr\b[^>]*\bval="([0-9A-Fa-f]{6})"/.exec(slot)?.[1]) ||
      (slot && /<a:sysClr\b[^>]*\blastClr="([0-9A-Fa-f]{6})"/.exec(slot)?.[1])
    if (!hex) return null
    colors[key] = hex.toUpperCase()
  }
  const name = /<a:clrScheme\b[^>]*\bname="([^"]*)"/.exec(scheme)?.[1] ?? ''
  return {
    name: name
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&amp;/g, '&'),
    colors,
  }
}
