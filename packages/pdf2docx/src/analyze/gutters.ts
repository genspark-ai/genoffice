/**
 * Text column detection ahead of line grouping. Borderless tables are found
 * from aligned units across the full page width, so on a page set in narrow
 * columns (LaTeX leaves 10pt between them) a table in one column also pulled in
 * whatever the next column had on the same baselines.
 *
 * A gutter is a tall blank vertical band with running text on BOTH sides, that
 * is, lines that fill their column. Table columns almost never do, which is what
 * tells a gutter from the gap between two table columns. One side may be mostly
 * a table, as long as the other one is mostly text.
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
/** a line is full when it spans this share of its column's width… */
const FULL_LINE_RATIO = 0.8
/** …and at least this share of a column's lines must be full */
const FULL_LINES_SHARE = 0.35
/** full lines that must be running text, as a table row may fill its column too… */
const MIN_PROSE_LINES = 2
/** …where a wider gap, in ems, separates table cells and not words */
const MAX_WORD_GAP_EMS = 1.5
/** two gutters belong to one zone when they share this much of their height */
const SAME_ZONE_OVERLAP = 0.8
/** a drawn line cuts off at least this many lines of text */
const MIN_PART_LINES = 2
/** |angle| above this (radians, ~15°) makes a char rotated: it has no place in a line */
const ROTATED_RAD = 0.26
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

/** the running text of a column: its share of the lines, and its longest paragraph in lines */
interface ColumnText {
  share: number
  paragraph: number
}

/** undefined when the chars cannot be a column, or several, with some running text */
function columnText(
  chars: readonly PdfChar[],
  minWidth: number,
  em: number,
): ColumnText | undefined {
  if (chars.length === 0) return undefined
  const width = maxOf(chars.map((c) => c.box.x1)) - minOf(chars.map((c) => c.box.x0))
  if (width < minWidth) return undefined
  const lines: PdfChar[][] = []
  for (const c of [...chars].sort((a, b) => b.originY - a.originY)) {
    const last = lines[lines.length - 1]
    if (last && last[0]!.originY - c.originY < 0.5 * em) last.push(c)
    else lines.push([c])
  }
  const minLength = FULL_LINE_RATIO * width
  const minStretch = FULL_LINE_RATIO * minWidth
  let full = 0
  let prose = 0
  let run = 0
  let paragraph = 0
  for (const l of lines) {
    if (maxOf(l.map((c) => c.box.x1)) - minOf(l.map((c) => c.box.x0)) >= minLength) full++
    const runs = textLength(l, minStretch, MAX_WORD_GAP_EMS * em) >= minLength
    run = runs ? run + 1 : 0
    if (runs) prose++
    paragraph = Math.max(paragraph, run)
  }
  if (lines.length < MIN_LINES || full < FULL_LINES_SHARE * lines.length) return undefined
  return prose >= MIN_PROSE_LINES ? { share: prose / lines.length, paragraph } : undefined
}

/**
 * True when every gutter lies between two columns of text, or between one with a
 * whole paragraph and one that may be mostly a table. Without that paragraph the
 * band is a gap inside a table, even if a few lines of text sit above it.
 */
function areTextColumns(columns: readonly PdfChar[][], minWidth: number, em: number): boolean {
  const texts = columns.map((col) => columnText(col, minWidth, em))
  return texts.every((text, i) => {
    if (!text) return false
    const prev = texts[i - 1]
    if (!prev) return i === 0
    const mostlyText = [prev, text].filter((t) => t.share >= FULL_LINES_SHARE)
    return mostlyText.length === 2 || mostlyText.some((t) => t.paragraph >= MIN_LINES)
  })
}

/** lines at one height whose ends meet, as a table draws one piece per cell */
function joinRules(rules: readonly Rect[]): Rect[] {
  const joined: Rect[] = []
  for (const r of [...rules].sort((a, b) => a.x0 - b.x0)) {
    const prev = joined.find((j) => Math.abs(j.y0 - r.y0) <= 1 && r.x0 - j.x1 <= 2)
    if (prev) prev.x1 = Math.max(prev.x1, r.x1)
    else joined.push({ ...r })
  }
  return joined
}

/**
 * The parts of a zone between the drawn lines that run over the text of two
 * neighboring columns. A wide table may have a gap right on the gutter of the
 * text around it, and its lines are what tells them apart. Lines never make a
 * zone, they only shorten it, and a single line of text at either end, such as a
 * running title, is no reason to.
 */
function partsBetweenRules(
  zone: ColumnZone,
  columns: readonly PdfChar[][],
  rules: readonly Rect[],
  em: number,
): ColumnZone[] {
  const ends = columns.map((col) => ({
    lo: minOf(col.map((c) => c.box.x0)),
    hi: maxOf(col.map((c) => c.box.x1)),
  }))
  const minPart = MIN_PART_LINES * 1.2 * em
  const cuts = rules
    .filter((r) => ends.some((e, i) => i > 0 && r.x0 < ends[i - 1]!.hi - em && r.x1 > e.lo + em))
    .map((r) => (r.y0 + r.y1) / 2)
    .filter((y) => y - zone.y0 >= minPart && zone.y1 - y >= minPart)
    .sort((a, b) => a - b)
  return [...cuts, zone.y1].map((y1, i) => ({ ...zone, y0: cuts[i - 1] ?? zone.y0, y1 }))
}

/**
 * The multi-column zones of a page, top to bottom. `obstacles` are images and
 * ruled tables: they interrupt a gutter the same way a full-width title does.
 * `rules` are the horizontal lines drawn on the page.
 */
export function detectColumnZones(
  chars: readonly PdfChar[],
  obstacles: readonly Rect[],
  rules: readonly Rect[] = [],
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
  const upright = ink.filter((c) => Math.abs(c.angle) <= ROTATED_RAD)
  const isZone = (z: ColumnZone): boolean => areTextColumns(splitZone(upright, z), minWidth, em)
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
    if (!isZone(trial)) continue
    if (zone) Object.assign(zone, trial)
    else zones.push(trial)
  }
  const wholeRules = joinRules(rules)
  return zones
    .flatMap((z) => {
      const parts = partsBetweenRules(z, splitZone(upright, z), wholeRules, em)
      return parts.length === 1 ? parts : parts.filter((p) => heightOf(p) >= minHeight && isZone(p))
    })
    .sort((a, b) => b.y1 - a.y1)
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
