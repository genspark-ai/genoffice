/**
 * Text column detection ahead of line grouping. Borderless tables are found
 * from aligned units across the full page width, so on a page set in narrow
 * columns (LaTeX leaves 10pt between them) a table in one column also pulled in
 * whatever the next column had on the same baselines.
 *
 * A gutter is a tall blank vertical band with running text on BOTH sides, that
 * is, lines that fill their column. Table columns almost never do, which is what
 * tells a gutter from the gap between two table columns.
 *
 * Suppression bias is "miss rather than misfire": a page without a certain
 * gutter comes back as a single region and is analyzed exactly as before.
 */
import type { Interval, Rect } from '../geometry'
import { maxOf, median, minOf } from '../geometry'
import type { PdfChar } from '../ir'

/** minimum gutter height, in text lines and in points */
const MIN_LINES = 6
const MIN_HEIGHT_PT = 80
/** minimum gutter width, in ems */
const MIN_GAP_EMS = 0.7
/** each column spans at least this share of the page's written width */
const MIN_COLUMN_SHARE = 0.2
/** a line is full when its running text spans this share of its column's width… */
const FULL_LINE_RATIO = 0.8
/** …where a wider gap, in ems, separates table cells and not words… */
const MAX_WORD_GAP_EMS = 1.5
/** …and at least this share of a column's lines must be full */
const FULL_LINES_SHARE = 0.35
/** two gutters belong to one zone when they share this much of their height */
const SAME_ZONE_OVERLAP = 0.8
/** pages with fewer visible chars than this have no columns worth telling apart */
const MIN_CHARS = 100

/** a vertical extent of the page and the gutters separating its columns */
export interface ColumnZone {
  y0: number
  y1: number
  gutters: Interval[]
}

interface VerticalRun {
  y0: number
  y1: number
}

interface Channel extends VerticalRun {
  lo: number
  hi: number
}

const heightOf = (r: VerticalRun): number => r.y1 - r.y0
const sharedHeight = (a: VerticalRun, b: VerticalRun): number =>
  Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0)

/** blank stretches of one vertical, between the bottom and top of the written area */
function blankRuns(
  ink: Array<[number, number]>,
  bottom: number,
  top: number,
  minHeight: number,
): VerticalRun[] {
  ink.sort((a, b) => a[0] - b[0])
  const runs: VerticalRun[] = []
  let cursor = bottom
  for (const [lo, hi] of [...ink, [top, top] as [number, number]]) {
    if (lo - cursor >= minHeight) runs.push({ y0: cursor, y1: lo })
    cursor = Math.max(cursor, hi)
  }
  return runs
}

/**
 * How much of a line reads as running text: the stretches between gaps wider
 * than a word space, as long as each could be a column by itself. The far side
 * of a gutter may still hold two columns, but the cells of a table row are short.
 */
function textLength(line: PdfChar[], minStretch: number, maxGap: number): number {
  line.sort((a, b) => a.box.x0 - b.box.x0)
  const stretches: Interval[] = []
  for (const { box } of line) {
    const last = stretches[stretches.length - 1]
    if (last && box.x0 - last.hi <= maxGap) last.hi = Math.max(last.hi, box.x1)
    else stretches.push({ lo: box.x0, hi: box.x1 })
  }
  return stretches.reduce((sum, s) => sum + (s.hi - s.lo >= minStretch ? s.hi - s.lo : 0), 0)
}

/** true when the chars read as one or more columns of running text */
function isRunningText(chars: readonly PdfChar[], minWidth: number, em: number): boolean {
  if (chars.length === 0) return false
  const width = maxOf(chars.map((c) => c.box.x1)) - minOf(chars.map((c) => c.box.x0))
  if (width < minWidth) return false
  const lines: PdfChar[][] = []
  for (const c of [...chars].sort((a, b) => b.originY - a.originY)) {
    const last = lines[lines.length - 1]
    if (last && last[0]!.originY - c.originY < 0.5 * em) last.push(c)
    else lines.push([c])
  }
  const minStretch = FULL_LINE_RATIO * minWidth
  const full = lines.filter(
    (l) => textLength(l, minStretch, MAX_WORD_GAP_EMS * em) >= FULL_LINE_RATIO * width,
  )
  return lines.length >= MIN_LINES && full.length >= FULL_LINES_SHARE * lines.length
}

/**
 * The multi-column zones of a page, top to bottom. `obstacles` are images and
 * ruled tables: they interrupt a gutter the same way a full-width title does.
 */
export function detectColumnZones(
  chars: readonly PdfChar[],
  obstacles: readonly Rect[],
): ColumnZone[] {
  const ink = chars.filter((c) => c.text.trim() !== '')
  if (ink.length < MIN_CHARS) return []
  const em = median(ink.map((c) => c.fontSize)) || 10
  const left = minOf(ink.map((c) => c.box.x0))
  const right = maxOf(ink.map((c) => c.box.x1))
  const bottom = minOf(ink.map((c) => c.box.y0))
  const top = maxOf(ink.map((c) => c.box.y1))
  const minHeight = Math.max(MIN_HEIGHT_PT, MIN_LINES * 1.2 * em)

  // one bin per point of width, holding the heights that carry ink there
  const bins: Array<Array<[number, number]>> = Array.from(
    { length: Math.ceil(right - left) },
    () => [],
  )
  const mark = (b: Rect): void => {
    const from = Math.max(0, Math.floor(b.x0 - left))
    const to = Math.min(bins.length - 1, Math.floor(b.x1 - left))
    for (let i = from; i <= to; i++) bins[i]!.push([b.y0, b.y1])
  }
  for (const c of ink) mark(c.box)
  for (const o of obstacles) mark(o)

  // blank runs of neighboring bins that share their height grow into a channel
  const channels: Channel[] = []
  let open: Channel[] = []
  bins.forEach((bin, i) => {
    const next: Channel[] = []
    for (const run of blankRuns(bin, bottom, top, minHeight)) {
      const prev = open.find(
        (o) => sharedHeight(o, run) >= 0.95 * Math.max(heightOf(o), heightOf(run)),
      )
      if (prev) {
        prev.hi = left + i + 1
        prev.y0 = Math.max(prev.y0, run.y0)
        prev.y1 = Math.min(prev.y1, run.y1)
        next.push(prev)
      } else {
        const fresh = { ...run, lo: left + i, hi: left + i + 1 }
        channels.push(fresh)
        next.push(fresh)
      }
    }
    open = next
  })

  // tallest first: a channel that also crosses the end of a short line is
  // shorter than the true gutter it touches
  const minWidth = MIN_COLUMN_SHARE * (right - left)
  const zones: ColumnZone[] = []
  for (const c of channels.sort((a, b) => heightOf(b) - heightOf(a))) {
    if (c.hi - c.lo < MIN_GAP_EMS * em) continue
    const touching = zones.filter((z) => sharedHeight(z, c) > 0)
    if (touching.length > 1) continue
    const zone = touching[0]
    if (zone && sharedHeight(zone, c) < SAME_ZONE_OVERLAP * heightOf(zone)) continue
    const trial: ColumnZone = {
      y0: Math.max(zone?.y0 ?? c.y0, c.y0),
      y1: Math.min(zone?.y1 ?? c.y1, c.y1),
      gutters: [...(zone?.gutters ?? []), { lo: c.lo, hi: c.hi }].sort((a, b) => a.lo - b.lo),
    }
    if (!splitZone(ink, trial).every((col) => isRunningText(col, minWidth, em))) continue
    if (zone) Object.assign(zone, trial)
    else zones.push(trial)
  }
  return zones.sort((a, b) => b.y1 - a.y1)
}

const inZone = (z: ColumnZone, b: Rect): boolean => {
  const cy = (b.y0 + b.y1) / 2
  return cy >= z.y0 && cy <= z.y1
}

/** the items of a zone by column, left to right */
function splitZone<T extends { box: Rect }>(items: readonly T[], zone: ColumnZone): T[][] {
  const columns: T[][] = Array.from({ length: zone.gutters.length + 1 }, () => [])
  for (const it of items) {
    if (!inZone(zone, it.box)) continue
    const cx = (it.box.x0 + it.box.x1) / 2
    const k = zone.gutters.findIndex((g) => cx < (g.lo + g.hi) / 2)
    columns[k < 0 ? zone.gutters.length : k]!.push(it)
  }
  return columns
}

/**
 * Regions that never share a line: every column of every zone, plus whatever
 * lies above, between and below the zones. Without zones, all items in one region.
 */
export function splitByZones<T extends { box: Rect }>(
  items: readonly T[],
  zones: readonly ColumnZone[],
): T[][] {
  if (zones.length === 0) return [[...items]]
  const between: T[][] = Array.from({ length: zones.length + 1 }, () => [])
  for (const it of items) {
    if (zones.some((z) => inZone(z, it.box))) continue
    const cy = (it.box.y0 + it.box.y1) / 2
    between[zones.filter((z) => z.y0 > cy).length]!.push(it)
  }
  const regions = zones.flatMap((z, i) => [between[i]!, ...splitZone(items, z)])
  return [...regions, between[zones.length]!].filter((r) => r.length > 0)
}
