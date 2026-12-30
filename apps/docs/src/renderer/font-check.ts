import type { ParsedDoc, TableModel } from '@genoffice/docx-engine'
import { resolveDeclaredFace } from './font-resolve'
import { embeddedFaceLoaded, textHasCjk } from './line-metrics'
import { BUNDLED_FONTS, cssFontFamily, isBundledFont } from './text-layout/font-rules'

const GENERIC = new Set(['serif', 'sans-serif', 'monospace'])

/** every distinct font family the document declares */
export function collectDocFonts(parsed: ParsedDoc): string[] {
  const names = new Set<string>()
  const add = (font?: string) => {
    if (font) names.add(font)
  }
  const addRuns = (runs: readonly { font?: string; fontAscii?: string }[]) => {
    for (const r of runs) {
      add(r.font)
      add(r.fontAscii)
    }
  }
  const addTable = (table: TableModel) => {
    for (const row of table.rows) {
      for (const cell of row) {
        for (const p of cell.richParas ?? []) addRuns(p.runs)
        for (const nt of cell.nestedTables ?? []) addTable(nt)
      }
    }
  }
  for (const b of parsed.blocks) {
    addRuns(b.runs ?? [])
    for (const tb of b.textboxes ?? []) for (const p of tb.paras) addRuns(p.runs)
    if (b.table) addTable(b.table)
  }
  add(parsed.docDefaults?.asciiFont)
  add(parsed.docDefaults?.eastAsiaFont)
  for (const s of parsed.styles.values()) {
    add(s.display?.font)
    add(s.display?.fontAscii)
  }
  return [...names]
}

type TextRun = {
  text?: string
  font?: string
  fontAscii?: string
  eastAsiaFont?: string
  styleId?: string
}

/**
 * The fonts the document's text is actually drawn with: what the missing-font
 * notice reports. A face named only by a style no paragraph or run uses (pandoc's
 * Consolas code style), or an East Asian slot (a template's or theme's ＭＳ ゴシック)
 * in a document without East Asian text, never shows on the page, so reporting
 * it only alarms. collectDocFonts still lists every declared face for loading.
 */
export function collectDocTextFonts(parsed: ParsedDoc): string[] {
  const latin = new Set<string>()
  const eastAsian = new Set<string>()
  const usedStyles = new Set<string>()
  let hasEastAsian = false
  const addRuns = (runs: readonly TextRun[]) => {
    for (const r of runs) {
      const text = r.text ?? ''
      if (!text.trim()) continue
      if (r.styleId) usedStyles.add(r.styleId)
      if (textHasCjk(text)) {
        hasEastAsian = true
        const ea = r.eastAsiaFont ?? r.font
        if (ea) eastAsian.add(ea)
      }
      // a run's `font` is its East Asian face when it has one; Latin text uses the ascii slot
      const ascii = r.fontAscii ?? (r.eastAsiaFont ? undefined : r.font)
      if (ascii) latin.add(ascii)
    }
  }
  const addParagraph = (styleId: string | undefined, runs: readonly TextRun[]) => {
    if (styleId) usedStyles.add(styleId)
    addRuns(runs)
  }
  const addTable = (table: TableModel) => {
    for (const row of table.rows) {
      for (const cell of row) {
        for (const p of cell.richParas ?? []) addParagraph(p.styleId, p.runs)
        for (const nt of cell.nestedTables ?? []) addTable(nt)
      }
    }
  }
  for (const b of parsed.blocks) {
    if (b.hidden) continue
    addParagraph(b.styleId, b.runs ?? [])
    for (const tb of b.textboxes ?? [])
      for (const p of tb.paras) addParagraph((p as { styleId?: string }).styleId, p.runs)
    if (b.table) addTable(b.table)
  }
  // paragraphs without a w:pStyle take the default paragraph style
  for (const s of parsed.styles.values())
    if (s.isDefault && s.type === 'paragraph') usedStyles.add(s.styleId)
  for (const id of usedStyles) {
    const display = parsed.styles.get(id)?.display
    const ascii = display?.fontAscii ?? display?.font
    if (ascii) latin.add(ascii)
    if (hasEastAsian && display?.font) eastAsian.add(display.font)
  }
  if (parsed.docDefaults?.asciiFont) latin.add(parsed.docDefaults.asciiFont)
  if (hasEastAsian && parsed.docDefaults?.eastAsiaFont)
    eastAsian.add(parsed.docDefaults.eastAsiaFont)
  return [...new Set([...latin, ...eastAsian])]
}

/**
 * The document's declared fonts that an alias update covers: the alias map
 * only matters for a font the open document declares, so an update that
 * touches no declared font must not reflow it (genoffice#2449).
 */
export function docFontsCoveredBy(parsed: ParsedDoc, names: readonly string[]): string[] {
  const declared = new Set(collectDocFonts(parsed))
  return names.filter((name) => declared.has(name))
}

// document.fonts.check is useless here: Chromium answers true for any family
// (system-fallback rendering counts). Detect availability by measuring — an
// unresolvable family inherits the exact metrics of the generic fallback.
const SAMPLE = '永体宋黑Wmg10'

function ctx2d(): CanvasRenderingContext2D | null {
  try {
    return document.createElement('canvas').getContext('2d')
  } catch {
    return null
  }
}

function fontAvailableIn(cx: CanvasRenderingContext2D, family: string): boolean {
  const q = `"${family.replace(/"/g, '')}"`
  const width = (stack: string): number => {
    cx.font = `16px ${stack}`
    return cx.measureText(SAMPLE).width
  }
  return (
    width(`${q}, monospace`) !== width('monospace') ||
    width(`${q}, sans-serif`) !== width('sans-serif')
  )
}

const symbolCoverCache = new Map<string, boolean>()
/** outside the F020-F0FF range every symbol-encoded legacy font maps, so this always draws .notdef */
const PUA_TOFU = '\uE000'

/**
 * Family installed AND covering every char of text — macOS ships a Symbol.ttf
 * without the F0xx cmap. An uncovered PUA char renders the stack's .notdef
 * (whose metrics differ from any other stack's), so the only reliable probe is
 * comparing against a known .notdef in the same stack.
 */
export function symbolFontCovers(family: string, text: string): boolean {
  const key = `${family}\u0000${text}`
  const hit = symbolCoverCache.get(key)
  if (hit !== undefined) return hit
  const cx = ctx2d()
  let covers = false
  if (cx) {
    cx.font = `32px "${family.replace(/"/g, '')}"`
    const metrics = (s: string): string => {
      const m = cx.measureText(s)
      return [
        m.width,
        m.actualBoundingBoxLeft,
        m.actualBoundingBoxRight,
        m.actualBoundingBoxAscent,
        m.actualBoundingBoxDescent,
      ].join()
    }
    const tofu = metrics(PUA_TOFU)
    covers = [...text].every((ch) => ch <= ' ' || metrics(ch) !== tofu)
  }
  symbolCoverCache.set(key, covers)
  return covers
}

/**
 * Whether the declared family itself is on this machine or in the document. The
 * bundled web fonts share their names with real families (Liberation Serif is a
 * system font on most Linux desktops), so the canvas probe resolves those names
 * everywhere; the installed-font index and the embedded faces tell them apart.
 */
function fontAliases(name: string): string[] {
  return name
    .split(';')
    .map((part) => part.trim())
    .filter(Boolean)
}

function declaredFontPresent(cx: CanvasRenderingContext2D, name: string): boolean {
  const aliases = fontAliases(name)
  if (aliases.length > 1) return aliases.some((alias) => declaredFontPresent(cx, alias))
  const face = resolveDeclaredFace(name)
  // an embedded subset can hold none of the glyphs the canvas probe draws (genoffice#3496)
  if (embeddedFaceLoaded(name) || (face?.source === 'embedded' && !face.substituted)) return true
  if (!isBundledFont(name)) return fontAvailableIn(cx, name)
  return !!face && !face.substituted && face.source === 'installed'
}

export interface FontSubstitution {
  name: string
  /** first available family in the fallback chain, null = only bundled fallback left */
  substitute: string | null
  /** the substitute is the user's pick in Font Substitution, not the app's own choice */
  chosen?: true
}

/**
 * Declared fonts that don't resolve on this system, with the family that
 * actually renders instead (substitution used to be silent).
 */
export function checkMissingFonts(
  names: string[],
  chosen: (name: string) => string | null = () => null,
): FontSubstitution[] {
  if (typeof document === 'undefined') return []
  const cx = ctx2d()
  if (!cx) return []
  const out: FontSubstitution[] = []
  for (const name of names) {
    // a picked stand-in answers to the missing font's name, so the probe below would call it installed
    const pick = chosen(name)
    if (pick) {
      out.push({ name, substitute: pick, chosen: true })
      continue
    }
    if (declaredFontPresent(cx, name)) continue
    const chain = cssFontFamily(name)
      .split(',')
      .map((s) => s.trim().replace(/^'|'$/g, ''))
      .filter((c) => c !== name && !GENERIC.has(c))
    const substitute = chain.find((c) => !BUNDLED_FONTS.has(c) && fontAvailableIn(cx, c)) ?? null
    out.push({ name, substitute })
  }
  return out
}
