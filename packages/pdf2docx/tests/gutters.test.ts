/** Text column detection ahead of line grouping: hand-built chars, no wasm. */
import { describe, expect, it } from 'vitest'
import { analyzePage } from '../src/analyze'
import { detectColumnZones, splitByZones } from '../src/analyze/gutters'
import type { ExtractedPage } from '../src/extract'
import type { PdfChar, RawPath, TableBlock } from '../src/ir'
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

/** a drawn line across both columns */
const ruleAt = (y: number): RawPath => ({
  subpaths: [
    {
      points: [
        { x: LEFT_X, y },
        { x: RIGHT_X + COLUMN_W, y },
      ],
      closed: false,
      hasCurves: false,
    },
  ],
  filled: false,
  stroked: true,
  fillColor: '000000',
  strokeColor: '000000',
  strokeWidth: 0.5,
})

const pageOf = (chars: PdfChar[], paths: RawPath[] = []): ExtractedPage => ({
  index: 0,
  widthPt: 612,
  heightPt: 792,
  rotation: 0,
  chars,
  images: [],
  paths,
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

  it('finds the gutter beside a column that is mostly a table', () => {
    const rows = [0, 1, 2].flatMap((i) => tableChars(LEFT_X, 700 - i * 4 * LINE_GAP, 90))
    const left = [...rows, ...prose(LEFT_X, 532, 3)]
    const zones = detectColumnZones([...left, ...prose(RIGHT_X, 700, 15)], [])
    expect(zones).toHaveLength(1)
    expect(zones[0]!.gutters).toHaveLength(1)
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

  it('is cut by a drawn line over both columns, even one in pieces', () => {
    const chars = [...prose(LEFT_X, 700, 24), ...prose(RIGHT_X, 700, 24)]
    const line = { x0: LEFT_X, x1: RIGHT_X + COLUMN_W, y0: 529, y1: 530 }
    const pieces = [
      { ...line, x1: RIGHT_X - 5 },
      { ...line, x0: RIGHT_X - 5 },
    ]
    expect(detectColumnZones(chars, [], [line])).toHaveLength(2)
    expect(detectColumnZones(chars, [], pieces)).toHaveLength(2)
  })

  it('is not cut by the line of a single column, or by one under a running title', () => {
    // the lines of the left column end early, so its rule reaches into the blank band
    const chars = [...prose(LEFT_X, 700, 24, 190), ...prose(RIGHT_X, 700, 24)]
    const own = { x0: LEFT_X, x1: LEFT_X + COLUMN_W, y0: 529, y1: 530 }
    const title = { x0: LEFT_X, x1: RIGHT_X + COLUMN_W, y0: 697, y1: 698 }
    const whole = detectColumnZones(chars, [])
    expect(whole).toHaveLength(1)
    expect(detectColumnZones(chars, [], [own, title])).toEqual(whole)
  })

  it('does not take a page set sideways for columns of text', () => {
    const turn = (c: PdfChar): PdfChar => ({ ...c, angle: Math.PI / 2 })
    const chars = [...prose(LEFT_X, 700, 12), ...prose(RIGHT_X, 700, 12)]
    expect(detectColumnZones(chars.map(turn), [])).toHaveLength(0)
  })

  it('does not split a wide table whose cells hold running text', () => {
    const cells = [0, 1, 2, 3, 4, 5].flatMap((k) => prose(LEFT_X + k * 80, 700, 14, 62))
    expect(detectColumnZones(cells, [])).toHaveLength(0)
  })

  it('does not split a wide table below a few lines of two-column text', () => {
    const text = [...prose(LEFT_X, 700, 3), ...prose(RIGHT_X, 700, 3)]
    // six columns, the middle gap on the gutter of the text above
    const cells = [0, 1, 2, 3, 4, 5].flatMap((k) => prose(LEFT_X + k * 80, 644, 14, 62))
    expect(detectColumnZones([...text, ...cells], [])).toHaveLength(0)
  })

  it('does not split a table whose last column holds running text', () => {
    // two-line cells: the first line fills the cell, the second one does not
    const rows = [0, 1, 2, 3, 4, 5].flatMap((r) => {
      const y = 700 - r * 2 * LINE_GAP
      const label = mkText(r % 2 ? 'Survey' : 'Field interviews', LEFT_X, { y }).chars
      const cell = (x: number, width: number): PdfChar[] => [
        ...prose(x, y, 1, width),
        ...prose(x, y - LINE_GAP, 1, width / 2),
      ]
      return [...label, ...cell(LEFT_X + 90, 190), ...cell(LEFT_X + 300, 160)]
    })
    expect(detectColumnZones(rows, [])).toHaveLength(0)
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

describe('analyzePage: a wide table above two columns of text', () => {
  it('keeps the rows of the table whole', () => {
    const wide = [
      ['Variable', 'Mean', 'Median', 'Maximum'],
      ['Income', '329.2', '310.5', '474.0'],
      ['Assets', '139.3', '120.1', '622.5'],
      ['Sales', '243.6', '201.9', '280.5'],
      ['Debt', '119.3', '101.4', '366.0'],
    ]
    // the gap between the second and the third column is on the gutter below
    const xs = [LEFT_X, LEFT_X + 130, RIGHT_X, RIGHT_X + 130]
    const cells = wide.flatMap((row, r) =>
      row.flatMap((text, c) => mkText(text, xs[c]!, { y: 700 - r * LINE_GAP }).chars),
    )
    const text = [...prose(LEFT_X, 600, 20), ...prose(RIGHT_X, 600, 20)]
    const rules = [714, 696, 640].map(ruleAt)
    const page = analyzePage(pageOf([...cells, ...text], rules))
    const tables = page.blocks.filter((b): b is TableBlock => b.kind === 'table')
    expect(tables).toHaveLength(1)
    expect(cellTexts(tables[0]!)).toEqual(wide)
  })
})
