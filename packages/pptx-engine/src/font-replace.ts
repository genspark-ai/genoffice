/**
 * Replace Fonts: every explicit typeface on the slides, their layouts and
 * masters, the notes pages, the notes and handout masters, charts and SmartArt,
 * and the theme's heading/body fonts, rewritten in place as entry surgery.
 * Text that takes its font from the theme follows the rewritten scheme.
 */
import type { OpenedPptx } from './index'
import { unescapeXml } from './notes'
import { escapeXmlAttr } from './xml-utils'

const FONT_TAG_RE = /<a:(?:latin|ea|cs|sym)\b(?:"[^"]*"|'[^']*'|[^"'>])*>/g
const TYPEFACE_RE = /\stypeface="([^"]*)"/
const FONT_SCHEME_RE = /<a:fontScheme\b[\s\S]*?<\/a:fontScheme>/
const THEME_PART_RE = /^ppt\/theme\/theme\d+\.xml$/
const OTHER_PART_RE =
  /^ppt\/(?:slideLayouts|slideMasters|notesSlides|notesMasters|handoutMasters|charts|diagrams)\/[^/]+\.xml$/
// these describe the face that is being replaced
const FACE_METRICS_RE = /\s(?:panose|pitchFamily|charset)="[^"]*"/g

function collectFonts(xml: string, into: Set<string>): void {
  for (const tag of xml.match(FONT_TAG_RE) ?? []) {
    const face = unescapeXml(TYPEFACE_RE.exec(tag)?.[1] ?? '')
    // "+mn-lt" and its kin point at the theme, which is listed on its own
    if (face && !face.startsWith('+')) into.add(face)
  }
}

export function replaceFontInXml(xml: string, from: string, to: string): string {
  const target = escapeXmlAttr(from)
  return xml.replace(FONT_TAG_RE, (tag) => {
    if (TYPEFACE_RE.exec(tag)?.[1] !== target) return tag
    return tag
      .replace(FACE_METRICS_RE, '')
      .replace(TYPEFACE_RE, () => ` typeface="${escapeXmlAttr(to)}"`)
  })
}

function partsMatching(opened: OpenedPptx, re: RegExp): string[] {
  return [...opened.archive.entries.keys()].filter((path) => re.test(path))
}

/**
 * The fonts Replace Fonts can act on, sorted. `slideXml` gives each slide's
 * current XML, unsaved edits included.
 */
export function listReplaceableFonts(opened: OpenedPptx, slideXml: string[]): string[] {
  const fonts = new Set<string>()
  for (const xml of slideXml) collectFonts(xml, fonts)
  for (const path of partsMatching(opened, OTHER_PART_RE)) {
    collectFonts(opened.archive.readText(path) ?? '', fonts)
  }
  for (const path of partsMatching(opened, THEME_PART_RE)) {
    const scheme = FONT_SCHEME_RE.exec(opened.archive.readText(path) ?? '')?.[0]
    if (scheme) collectFonts(scheme, fonts)
  }
  return [...fonts].sort((a, b) => a.localeCompare(b))
}

/**
 * Rewrites `from` to `to` in the archive's slide, layout, master, notes, chart,
 * SmartArt and theme entries. Pending
 * edits must already be baked into the entries (commitSaved); the caller
 * reparses the deck afterwards.
 */
export function replaceFontInArchive(
  opened: OpenedPptx,
  from: string,
  to: string,
): { changedSlides: number[]; themes: number; otherParts: number } {
  const { archive, deck } = opened
  const rewrite = (path: string, patch: (xml: string) => string): boolean => {
    const xml = archive.readText(path)
    if (!xml) return false
    const next = patch(xml)
    if (next === xml) return false
    archive.entries.set(path, Buffer.from(next, 'utf8'))
    return true
  }
  const changedSlides: number[] = []
  deck.slides.forEach((slide, index) => {
    if (rewrite(slide.path, (xml) => replaceFontInXml(xml, from, to))) changedSlides.push(index)
  })
  let otherParts = 0
  for (const path of partsMatching(opened, OTHER_PART_RE)) {
    if (rewrite(path, (xml) => replaceFontInXml(xml, from, to))) otherParts++
  }
  let themes = 0
  for (const path of partsMatching(opened, THEME_PART_RE)) {
    const inScheme = (xml: string) =>
      xml.replace(FONT_SCHEME_RE, (scheme) => replaceFontInXml(scheme, from, to))
    if (rewrite(path, inScheme)) themes++
  }
  return { changedSlides, themes, otherParts }
}
