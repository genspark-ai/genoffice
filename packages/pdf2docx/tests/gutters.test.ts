/** Text column detection ahead of line grouping: hand-built chars, no wasm. */
import { describe, expect, it } from 'vitest'
import { analyzePage } from '../src/analyze'
import { detectColumnZones, splitByZones } from '../src/analyze/gutters'
import type { ExtractedPage } from '../src/extract'
import type { PdfChar, TableBlock } from '../src/ir'
import { mkText } from './helpers/chars'

const LINE_GAP = 14
const LEFT_X = 72
/** narrow columns as LaTeX sets them: 230pt wide, 10pt apart */
const COLUMN_W = 230
const RIGHT_X = LEFT_X + COLUMN_W + 10

const WORDS = 'prices rose in most cities this month and fell in the others by less than one point '

/** `rows` full lines of running text starting at baseline `topY` */
function prose(x: number, topY: number, rows: number, width = COLUMN_W): PdfChar[] {
  const chars: PdfChar[] = []
  for (let i = 0; i < rows; i++) {
    const text = WORDS.repeat(3).slice(i * 7)
    const line = mkText(text, x, { y: topY - i * LINE_GAP }).chars
    chars.push(...line.filter((c) => c.box.x1 <= x + width))
  }
  return chars
}

/** a borderless table: 3 columns, header plus 3 rows */
const TABLE = [
  ['City', 'October', 'November'],
  ['Pasto', '412.300', '418.900'],
  ['Ibague', '398.750', '405.120'],
  ['Neiva', '401.480', '409.660'],
]
const tableChars = (x: number, topY: number, colGap = 70): PdfChar[] =>
  TABLE.flatMap((row, r) =>
    row.flatMap((text, c) => mkText(text, x + c * colGap, { y: topY - r * LINE_GAP }).chars),
  )

const pageOf = (chars: PdfChar[]): ExtractedPage => ({
  index: 0,
  widthPt: 612,
  heightPt: 792,
  rotation: 0,
  chars,
  images: [],
  paths: [],
  degraded: false,
  scanned: false,
  hasStructTree: false,
  vectorRegions: [],
  badUnicodeRatio: 0,
})

const cellTexts = (table: TableBlock): string[][] =>
  table.rows.map((row) =>
    row.map((cell) =>
      cell.blocks
        .flatMap((b) => b.lines.map((l) => l.spans.map((s) => s.text).join('')))
        .join(' ')
        .trim(),
    ),
  )

const textOf = (chars: readonly PdfChar[]): string => chars.map((c) => c.text).join('')

describe('detectColumnZones', () => {
  it('finds the narrow gutter between two columns of running text', () => {
    const zones = detectColumnZones([...prose(LEFT_X, 700, 12), ...prose(RIGHT_X, 700, 12)], [])
    expect(zones).toHaveLength(1)
    expect(zones[0]!.gutters).toHaveLength(1)
    const gutter = zones[0]!.gutters[0]!
    expect(gutter.lo).toBeGreaterThan(LEFT_X + COLUMN_W - 10)
    expect(gutter.hi).toBeLessThanOrEqual(RIGHT_X + 1)
  })

  it('finds both gutters of a three-column page', () => {
    const chars = [0, 1, 2].flatMap((k) => prose(LEFT_X + k * 160, 700, 12, 150))
    const zones = detectColumnZones(chars, [])
    expect(zones).toHaveLength(1)
    expect(zones[0]!.gutters).toHaveLength(2)
  })

  it('leaves a full-width title above the columns out of the zone', () => {
    const title = prose(LEFT_X, 740, 1, 2 * COLUMN_W + 10)
    const body = [...prose(LEFT_X, 700, 12), ...prose(RIGHT_X, 700, 12)]
    const zones = detectColumnZones([...title, ...body], [])
    expect(zones).toHaveLength(1)
    expect(zones[0]!.y1).toBeLessThan(740)
    const regions = splitByZones([...title, ...body], zones)
    expect(regions).toHaveLength(3)
    expect(textOf(regions[0]!)).toBe(textOf(title))
  })

  it('is cut by an image that crosses the gutter', () => {
    const chars = [...prose(LEFT_X, 700, 24), ...prose(RIGHT_X, 700, 24)]
    const whole = detectColumnZones(chars, [])
    const image = { x0: LEFT_X, x1: RIGHT_X + COLUMN_W, y0: 520, y1: 540 }
    const cut = detectColumnZones(chars, [image])
    expect(whole).toHaveLength(1)
    expect(cut).toHaveLength(2)
    expect(cut[0]!.y0).toBeGreaterThanOrEqual(540)
    expect(cut[1]!.y1).toBeLessThanOrEqual(520)
  })

  it('does not split a wide table whose cells hold running text', () => {
    const cells = [0, 1, 2, 3, 4, 5].flatMap((k) => prose(LEFT_X + k * 80, 700, 14, 62))
    expect(detectColumnZones(cells, [])).toHaveLength(0)
  })

  it('does not take the gaps of a table, or a single column, for gutters', () => {
    const rows = Array.from({ length: 5 }, (_, i) =>
      tableChars(LEFT_X, 700 - i * 4 * LINE_GAP, 180),
    )
    expect(detectColumnZones(rows.flat(), [])).toHaveLength(0)
    expect(detectColumnZones(prose(LEFT_X, 700, 20, 468), [])).toHaveLength(0)
  })
})

describe('splitByZones', () => {
  it('returns everything as one region, in the same order, without zones', () => {
    const chars = tableChars(LEFT_X, 700)
    expect(splitByZones(chars, [])).toEqual([chars])
  })
})

describe('analyzePage: a borderless table in one of two columns', () => {
  it('keeps the text of the neighboring column out of the table', () => {
    const left = [...prose(LEFT_X, 700, 8), ...tableChars(LEFT_X, 560), ...prose(LEFT_X, 480, 6)]
    // a heading of the right column sits on a baseline of the table
    const right = [
      ...prose(RIGHT_X, 700, 8),
      ...mkText('What comes next', RIGHT_X, { y: 532 }).chars,
      ...prose(RIGHT_X, 480, 6),
    ]
    const page = analyzePage(pageOf([...left, ...right]))
    const tables = page.blocks.filter((b): b is TableBlock => b.kind === 'table')
    expect(tables).toHaveLength(1)
    expect(cellTexts(tables[0]!)).toEqual(TABLE)
  })
})
