import {
  advanceWidths,
  arabicContextualForms,
  familyVerticalMetrics,
  isFamilyInstalled,
} from '@genoffice/font-metrics'
import {
  HeuristicMetrics,
  type FontMetrics,
  type FontMetricsProvider,
  type RunStyle,
} from '@genoffice/pptx-render'

const FORM = /[\ufb50-\ufbff\ufe80-\ufefc]/

/**
 * Text measured in the family it names when this machine has it, the way the
 * app measures a generated page; a family that is not installed, and a
 * character its font has no glyph for, keep the heuristic widths.
 */
export class InstalledFontMetrics implements FontMetricsProvider {
  private readonly fallback = new HeuristicMetrics()
  private readonly installed = new Map<string, boolean>()
  /** Advance in em per character, by family and face */
  private readonly advances = new Map<string, Map<string, number>>()

  private has(family: string): boolean {
    let hit = this.installed.get(family)
    if (hit === undefined) {
      try {
        hit = isFamilyInstalled(family)
      } catch {
        hit = false
      }
      this.installed.set(family, hit)
    }
    return hit
  }

  metrics(style: RunStyle): FontMetrics {
    const v = this.has(style.fontFamily) ? familyVerticalMetrics(style.fontFamily) : null
    if (!v || !v.unitsPerEm) return this.fallback.metrics(style)
    const scale = style.fontSizePx / v.unitsPerEm
    const ascent = v.hheaAscender * scale
    const descent = Math.abs(v.hheaDescender) * scale
    const lineGap = v.hheaLineGap * scale
    return {
      ascent,
      descent,
      lineHeight: ascent + descent,
      ...(lineGap > 0 ? { externalLeading: lineGap } : {}),
    }
  }

  measure(text: string, style: RunStyle): number {
    if (!this.has(style.fontFamily)) return this.fallback.measure(text, style)
    const face = `${style.fontFamily}|${style.bold ? 1 : 0}${style.italic ? 1 : 0}`
    let known = this.advances.get(face)
    if (!known) this.advances.set(face, (known = new Map()))
    const read = (list: string[]) => {
      const unknown = [...new Set(list.filter((ch) => !known.has(ch)))]
      if (!unknown.length) return
      // at 750pt a twip is a thousandth of an em
      const widths = advanceWidths(style.fontFamily, unknown.join(''), 750, {
        bold: style.bold,
        italic: style.italic,
      })
      unknown.forEach((ch, i) => known.set(ch, (widths?.[i] ?? NaN) / 15000))
    }
    // Arabic letters are measured in the form they take in their word; a font without that form gives the letter's own
    const shaped = [...arabicContextualForms(text)]
    read(shaped)
    const chars = shaped.flatMap((ch) =>
      Number.isNaN(known.get(ch)) && FORM.test(ch) ? [...ch.normalize('NFKC')] : [ch],
    )
    read(chars)
    let em = 0
    let px = 0
    for (const ch of chars) {
      const advance = known.get(ch)!
      if (Number.isNaN(advance)) px += this.fallback.measure(ch, style)
      else em += advance
    }
    return px + em * style.fontSizePx
  }
}
