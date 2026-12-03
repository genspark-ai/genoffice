/**
 * Underline and strikethrough of a run as line primitives, for the styles a single
 * text-decoration line cannot show: PowerPoint's underline styles (<a:rPr u>), an underline
 * colour of its own (<a:uFill>) and the double strikethrough (strike="dblStrike").
 * Coordinates are relative to the run's left edge and the top of its em box.
 */

export interface DecorationLine {
  kind: 'underline' | 'strike'
  /** centre of the stroke, px below the em box top */
  y: number
  x0: number
  x1: number
  thickness: number
  /** dash pattern in px (on, off, …); absent = solid */
  dash?: number[]
  /** sine wave about y: half-height and length of one period, px */
  wave?: { amplitude: number; length: number }
  /** absent = the text colour */
  color?: string
}

export interface DecorationSource {
  fontSizePx: number
  widthPx: number
  underline: boolean
  underlineStyle?: string
  underlineColor?: string
  strike?: boolean
  strikeDouble?: boolean
}

/** A single-line underline in the text colour and a single strike need no primitives. */
export function hasCustomDecoration(run: DecorationSource): boolean {
  return (
    (run.underline &&
      ((!!run.underlineStyle && run.underlineStyle !== 'sng' && run.underlineStyle !== 'words') ||
        !!run.underlineColor)) ||
    (!!run.strike && !!run.strikeDouble)
  )
}

const HEAVY = new Set([
  'heavy',
  'dottedHeavy',
  'dashHeavy',
  'dashLongHeavy',
  'dotDashHeavy',
  'dotDotDashHeavy',
])
// on/off lengths in units of the stroke thickness
const DASHES: Record<string, number[]> = {
  dotted: [1, 1],
  dottedHeavy: [1, 1],
  dash: [4, 2],
  dashHeavy: [4, 2],
  dashLong: [8, 3],
  dashLongHeavy: [8, 3],
  dotDash: [4, 2, 1, 2],
  dotDashHeavy: [4, 2, 1, 2],
  dotDotDash: [4, 2, 1, 2, 1, 2],
  dotDotDashHeavy: [4, 2, 1, 2, 1, 2],
}

/**
 * The lines to draw for a run. The single line sits where the canvas text node draws its own
 * (one em below the box top, an em/15 thick; the strike at half an em), so giving an underline a
 * colour does not move it.
 */
export function decorationLines(run: DecorationSource): DecorationLine[] {
  const out: DecorationLine[] = []
  const t = Math.max(run.fontSizePx / 15, 0.5)
  const span = { x0: 0, x1: run.widthPx }
  if (run.underline && hasCustomDecoration({ ...run, strike: false })) {
    const style = run.underlineStyle ?? 'sng'
    const y = run.fontSizePx
    const color = run.underlineColor ? { color: run.underlineColor } : {}
    const base = { kind: 'underline' as const, ...span, ...color }
    if (style === 'dbl') {
      out.push({ ...base, y: y - t * 0.75, thickness: t * 0.75 })
      out.push({ ...base, y: y + t * 0.75, thickness: t * 0.75 })
    } else if (style === 'wavy' || style === 'wavyHeavy' || style === 'wavyDbl') {
      const thickness = style === 'wavyHeavy' ? t * 1.6 : t * 0.8
      const wave = { amplitude: t * 0.9, length: t * 5 }
      if (style === 'wavyDbl') {
        out.push({ ...base, y: y - t, thickness, wave })
        out.push({ ...base, y: y + t, thickness, wave })
      } else out.push({ ...base, y, thickness, wave })
    } else {
      const thickness = HEAVY.has(style) ? t * 2 : t
      const dash = DASHES[style]?.map((n) => n * thickness)
      out.push({ ...base, y, thickness, ...(dash ? { dash } : {}) })
    }
  }
  if (run.strike && run.strikeDouble) {
    const y = run.fontSizePx / 2
    out.push({ kind: 'strike', ...span, y: y - t * 0.75, thickness: t * 0.75 })
    out.push({ kind: 'strike', ...span, y: y + t * 0.75, thickness: t * 0.75 })
  }
  return out
}

/** Points of a wavy line (x, y, x, y, …), sampled an eighth of a period apart. */
export function wavePoints(line: DecorationLine): number[] {
  if (!line.wave) return [line.x0, line.y, line.x1, line.y]
  const { amplitude, length } = line.wave
  const step = Math.max(length / 8, 0.25)
  const pts: number[] = []
  for (let x = line.x0; ; x += step) {
    const at = Math.min(x, line.x1)
    pts.push(at, line.y + amplitude * Math.sin(((at - line.x0) / length) * 2 * Math.PI))
    if (at >= line.x1) break
  }
  return pts
}
