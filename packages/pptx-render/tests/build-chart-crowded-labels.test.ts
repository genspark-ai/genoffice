/**
 * Category labels in a frame too small for them: wrapped, turned, then thinned, as PowerPoint
 * does. PowerPoint's steps depend on real text widths, so the frames are measured with
 * Carlito (Calibri's widths), the face the app measures Calibri text with; the pure rules
 * below take a ten-units-a-letter measure.
 */
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import * as opentype from 'opentype.js'
import { describe, expect, it } from 'vitest'
import { buildChartSpaceXml, parseChartXml, type ChartModel } from '@genoffice/pptx-engine'
import {
  STAGE_AXIS_FILL,
  buildChartNode,
  crowdedLabelMode,
  crowdedLabelSkip,
  legendBand,
  levelLabelLines,
  truncateToWidth,
  turnedLabelLines,
} from '../src/build-chart'
import { makeViewport } from '../src/coords'
import { OpentypeMetrics, type OpentypeFontLike } from '../src/metrics'

const MONTHS = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
]
// the frames PowerPoint was captured at, in points
const FRAMES: Array<[number, number]> = [
  [576, 360],
  [400, 250],
  [300, 200],
  [240, 160],
  [200, 150],
  [160, 120],
  [120, 90],
]
const vp = makeViewport({ cx: 12192000, cy: 6858000 }, 1280)
const face = (name: string): OpentypeFontLike => {
  const file = fileURLToPath(new URL(`../../ui/src/fonts/Carlito-${name}.ttf`, import.meta.url))
  return opentype.parse(new Uint8Array(readFileSync(file)).buffer) as unknown as OpentypeFontLike
}
const faces = { regular: face('Regular'), bold: face('Bold') }
const metrics = new OpentypeMetrics((style) => (style.bold ? faces.bold : faces.regular))
const perLetter = (t: string) => Array.from(t).length * 10
const model = (extra: Partial<ChartModel> = {}): ChartModel => ({
  kind: 'bar',
  barDir: 'col',
  grouping: 'clustered',
  title: '2-D column, 12 categories',
  legendPos: 'b',
  categories: MONTHS,
  series: ['Alpha', 'Beta', 'Gamma'].map((name, k) => ({
    name,
    values: MONTHS.map((_, i) => 1 + ((i * 7 + k * 3) % 9) / 2),
    plotKind: 'bar' as const,
  })),
  valAxis: { labelSizePt: 10 },
  catAxis: { labelSizePt: 10 },
  ...extra,
})
const stage = (barDir: 'col' | 'bar'): ChartModel => {
  const flat = model()
  const written = parseChartXml(
    buildChartSpaceXml({
      kind: 'bar3D',
      barDir,
      categories: MONTHS,
      series: flat.series.map((s) => ({ name: s.name!, values: s.values as number[] })),
      offset: { x: 0, y: 0, cx: 100, cy: 100 },
    }),
  )!
  return {
    ...written,
    title: flat.title,
    legendPos: 'b',
    valAxis: flat.valAxis,
    catAxis: flat.catAxis,
  }
}
const draw = (m: ChartModel, [wPt, hPt]: [number, number]) => {
  const w = (wPt * 4) / 3
  const h = (hPt * 4) / 3
  const box = {
    x: 0,
    y: 0,
    w,
    h,
    centerX: w / 2,
    centerY: h / 2,
    rotationDeg: 0,
    flipH: false,
    flipV: false,
  }
  return buildChartNode('r', 'e', m, box, vp, metrics)!
}
const months = (m: ChartModel, frame: [number, number]) => {
  const labels = draw(m, frame).labels.filter(
    (l) => l.text && MONTHS.some((name) => name.startsWith(l.text.replace('…', ''))),
  )
  const first = MONTHS.findIndex((name) => name.startsWith(labels[0]!.text.replace('…', '')))
  return {
    count: labels.length,
    angle: Math.abs(labels[0]?.rotationDeg ?? 0),
    first,
    texts: labels.map((l) => l.text),
  }
}

describe('the room PowerPoint gives a category label', () => {
  // axis length in points over twelve names, as measured in PowerPoint's own output; a 3-D
  // stage's axis counts for less
  const axisOf = (name: string, axis: number) =>
    name.startsWith('3-D') ? axis * STAGE_AXIS_FILL : axis
  it.each([
    ['2-D column 400x250', 360, 10, 45, 1],
    ['2-D column 300x200', 259, 10, 45, 1],
    ['2-D column 240x160', 209, 10, 45, 1],
    ['2-D column 200x150', 163, 10, 90, 1],
    ['2-D column 160x120', 119, 10, 45, 2],
    ['2-D column 120x90', 84, 10, 90, 2],
    ['2-D column 440x275', 394, 18, 45, 1],
    ['2-D column 400x250', 353, 18, 90, 1],
    ['3-D column 576x360', 503, 10, 45, 1],
    ['3-D column 400x250', 328, 10, 45, 1],
    ['3-D column 300x200', 235, 10, 45, 1],
    ['3-D column 240x160', 166, 10, 90, 1],
    ['3-D column 200x150', 137, 10, 45, 2],
    ['3-D column 160x120', 85, 10, 90, 2],
    ['3-D column 520x325', 447, 18, 45, 1],
    ['3-D column 480x300', 405, 18, 90, 1],
  ])(
    '%s: an axis of %ipt turns %ipt names %i° and draws every %i',
    (name, axis, pt, angle, every) => {
      expect(crowdedLabelMode(axisOf(name, axis), 12, pt)).toEqual({ rotDeg: -angle, skip: every })
    },
  )

  it.each([
    ['2-D bar 576x360', 271, 12, 10, 1],
    ['2-D bar 400x250', 161, 12, 10, 1],
    ['2-D bar 300x200', 110, 12, 10, 2],
    ['2-D bar 240x160', 70, 12, 10, 3],
    ['2-D bar 200x150', 39, 12, 10, 4],
    ['2-D bar 160x120', 23, 12, 10, 12],
    ['2-D bar 480x360', 274, 12, 18, 1],
    ['2-D bar 480x360', 274, 14, 18, 2],
    ['2-D bar 480x360', 274, 24, 18, 2],
    ['2-D bar 480x360', 274, 26, 18, 3],
    ['2-D bar 360x270', 185, 8, 18, 1],
    ['2-D bar 360x270', 185, 16, 18, 2],
    ['2-D bar 360x270', 185, 18, 18, 3],
    ['2-D bar 360x270', 185, 26, 18, 4],
    ['2-D bar 240x180', 69, 6, 18, 2],
    ['2-D bar 240x180', 69, 8, 18, 3],
    ['2-D bar 240x180', 69, 16, 18, 6],
    ['2-D bar 240x180', 69, 28, 18, 10],
    ['3-D bar 576x360', 263, 12, 10, 1],
    ['3-D bar 400x250', 153, 12, 10, 2],
    ['3-D bar 300x200', 105, 12, 10, 2],
    ['3-D bar 240x160', 65, 12, 10, 3],
    ['3-D bar 200x150', 36, 12, 10, 6],
    ['3-D bar 480x360', 266, 10, 18, 1],
    ['3-D bar 480x360', 266, 12, 18, 2],
    ['3-D bar 480x360', 266, 24, 18, 3],
    ['3-D bar 360x270', 177, 6, 18, 1],
    ['3-D bar 360x270', 177, 8, 18, 2],
    ['3-D bar 360x270', 177, 30, 18, 5],
    ['3-D bar 240x180', 60, 30, 18, 15],
  ])(
    '%s: beside an axis of %ipt, of %i names at %ipt every %i is drawn',
    (name, axis, count, pt, every) => {
      expect(crowdedLabelSkip(axisOf(name, axis), count, pt)).toBe(every)
    },
  )

  // twelve names, the widest as the band under the axis cuts it at 45°: axis, text size and
  // cut width in points as PowerPoint drew them
  it.each([
    ['2-D column 200x150, cut to "N…"', 140, 18, 23.7, 45, 2],
    ['3-D column 240x160, cut to "N…"', 162, 18, 23.7, 45, 2],
    ['3-D column 160x120, cut to "M…"', 85, 10, 15.3, 90, 2],
    ['2-D column 120x90, cut to "M…"', 67, 18, 27.4, 90, 4],
    ['2-D column 200x250, whole names', 157, 18, 48, 90, 2],
  ])(
    '%s: an axis of %ipt slants %ipt names %ipt wide or keeps them turned',
    (name, axis, pt, cutW, angle, every) => {
      expect(crowdedLabelMode(axisOf(name, axis), 12, pt, () => cutW)).toEqual({
        rotDeg: -angle,
        skip: every,
      })
    },
  )

  it('an axis with no room for one name keeps the first', () => {
    expect(crowdedLabelSkip(5, 12, 10)).toBe(12)
    expect(crowdedLabelSkip(100, 0, 10)).toBe(1)
  })
})

describe('category labels as the frame narrows', () => {
  it('under 2-D columns: level, 45°, 90°, 45° every 2nd, 90° every 2nd', () => {
    const walk = FRAMES.map((f) => months(model(), f))
    expect(walk.map((s) => [s.angle, s.count])).toEqual([
      [0, 12],
      [45, 12],
      [45, 12],
      [45, 12],
      [90, 12],
      [45, 6],
      [90, 6],
    ])
    expect(walk.every((s) => s.first === 0)).toBe(true)
    // the least room still shows the first letter
    expect(walk[6]!.texts[0]).toBe('J…')
  })

  it('under 3-D columns they turn and thin the same way', () => {
    const walk = FRAMES.map((f) => months(stage('col'), f))
    expect(walk[0]!.count).toBe(12)
    // one frame ahead of the 2-D columns, as in PowerPoint: its 3-D axis is the shorter one
    expect(walk.slice(1, 6).map((s) => [s.angle, s.count])).toEqual([
      [45, 12],
      [45, 12],
      [90, 12],
      [45, 6],
      [90, 6],
    ])
  })

  it.each([
    ['2-D', model({ barDir: 'bar' })],
    ['3-D', stage('bar')],
  ])('beside %s bars they stay level and thin from the first', (_, bars) => {
    const walk = FRAMES.map((f) => months(bars, f))
    expect(walk.every((s) => s.angle === 0 && s.first === 0)).toBe(true)
    const counts = walk.map((s) => s.count)
    expect(counts[0]).toBe(12)
    expect(counts[6]).toBe(1)
    expect(counts).toEqual([...counts].sort((a, b) => b - a))
  })

  // 18pt names of two words over a legend of two rows: the band cuts every drawn name to
  // its first letter, and names that short slant
  const NATO = ['Alpha', 'Bravo', 'Charlie', 'Delta', 'Echo', 'Foxtrot', 'Golf', 'Hotel']
  const longNames = MONTHS.map((_, i) => `N${i} ${NATO[i % 8]} ${NATO[(i + 1) % 8]}`)
  const at18 = (m: ChartModel): ChartModel => ({
    ...m,
    title: undefined,
    categories: longNames,
    series: m.series.map((s, i) => ({ ...s, name: `Series ${i + 1}` })),
    valAxis: { labelSizePt: 18 },
    catAxis: { labelSizePt: 18 },
  })
  const drawn = (m: ChartModel, frame: [number, number]) =>
    draw(m, frame).labels.filter((l) => /^N\d*/.test(l.text))

  it.each([
    ['2-D columns 200x150', model(), [200, 150]],
    ['3-D columns 240x160', stage('col'), [240, 160]],
  ] as Array<[string, ChartModel, [number, number]]>)(
    '%s: names cut to a letter slant 45°, every second',
    (_, m, frame) => {
      const labels = drawn(at18(m), frame)
      expect(labels.map((l) => l.text)).toEqual(Array(6).fill('N…'))
      expect(labels.every((l) => l.rotationDeg === -45)).toBe(true)
    },
  )

  it('a taller frame leaves the names their length, and they stay turned 90°', () => {
    const labels = drawn(at18(model()), [200, 250])
    expect(labels).toHaveLength(6)
    expect(labels.every((l) => l.rotationDeg === -90)).toBe(true)
    expect(labels[0]!.text.length).toBeGreaterThan(3)
  })

  it('a cut name starts on the axis, a whole one 0.65em under it', () => {
    const em = (18 * 4) / 3
    const width = (text: string) =>
      metrics.measure(text, { fontFamily: 'Calibri', fontSizePx: em, bold: false, italic: false })
    const gaps = (frame: [number, number]) => {
      const node = draw(at18(model()), frame)
      const axisY = Math.max(...node.axisLines.map((l) => l.y1))
      return node.labels
        .filter((l) => l.rotationDeg === -90)
        .map((l) => [l.text.endsWith('…'), (l.y - width(l.text) - axisY) / em] as const)
    }
    const [low, tall] = [gaps([200, 250]), gaps([200, 420])]
    expect(low.some(([cut]) => cut)).toBe(true)
    expect(tall.every(([cut]) => !cut)).toBe(true)
    for (const [cut, gap] of [...low, ...tall]) expect(gap).toBeCloseTo(cut ? -0.04 : 0.65, 1)
  })

  // PowerPoint: 0 and 10 alone beside a plot 33pt high, 0 2 4 6 beside one of 95pt
  it('the value axis takes a unit its labels have the height for', () => {
    const values = (frame: [number, number]) =>
      draw(at18(model()), frame)
        .labels.filter((l) => /^\d+$/.test(l.text))
        .map((l) => l.text)
    expect(values([200, 150])).toEqual(['0', '10'])
    expect(values([200, 250])).toEqual(['0', '2', '4', '6'])
  })

  it('an angle or an interval the file fixes is kept', () => {
    const small: [number, number] = [160, 120]
    const turned = months(model({ catAxis: { labelSizePt: 10, labelRotDeg: -45 } }), small)
    expect([turned.angle, turned.count]).toEqual([45, 12])
    const level = months(model({ catAxis: { labelSizePt: 10, labelRotDeg: 0 } }), small)
    expect([level.angle, level.count]).toEqual([0, 12])
    const every3 = months(model({ catAxis: { labelSizePt: 10, tickLblSkip: 3 } }), small)
    expect([every3.angle, every3.count]).toEqual([45, 4])
    const bars = months(
      model({ barDir: 'bar', catAxis: { labelSizePt: 10, tickLblSkip: 1 } }),
      small,
    )
    expect(bars.count).toBe(12)
  })

  it('the axis as drawn decides, not the frame: a plot area the file lays out narrow', () => {
    const wide: [number, number] = [576, 360]
    const laid = (w: number) => months(model({ plotLayout: { x: 0.3, y: 0.1, w, h: 0.5 } }), wide)
    expect([laid(0.4).angle, laid(0.4).count]).toEqual([45, 12])
    expect([laid(0.25).angle, laid(0.25).count]).toEqual([45, 6])
    expect([laid(0.15).angle, laid(0.15).count]).toEqual([90, 6])
  })

  it('beside bars a rotation the file fixes keeps every name', () => {
    const fixed = model({ barDir: 'bar', catAxis: { labelSizePt: 10, labelRotDeg: 0 } })
    expect(months(fixed, [160, 120]).count).toBe(12)
  })

  it('a name cut for room keeps its first letter', () => {
    expect(truncateToWidth('March', 5, perLetter)).toBe('M…')
    expect(truncateToWidth('M', 5, perLetter)).toBe('M')
  })
})

describe('names of several words', () => {
  it('stay level while the widest word fits the slot, wrapped at spaces', () => {
    expect(levelLabelLines(['North America'], 80, 4, perLetter)).toEqual([['North', 'America']])
    expect(levelLabelLines(['North America'], 60, 4, perLetter)).toBeNull()
    expect(levelLabelLines(['September'], 90, 4, perLetter)).toEqual([['September']])
    expect(levelLabelLines(['September'], 89, 4, perLetter)).toBeNull()
  })

  it('in the padded cells of a data table wrap a little short and may run a little over', () => {
    expect(levelLabelLines(['North America'], 68, 4, perLetter)).toBeNull()
    expect(levelLabelLines(['North America'], 68, 4, perLetter, true)).toEqual([
      ['North', 'America'],
    ])
    expect(levelLabelLines(['Asia East'], 90, 4, perLetter, true)).toEqual([['Asia', 'East']])
  })

  it('take up to the lines they are given', () => {
    const four = 'Asia Pacific Sales Region'
    expect(levelLabelLines([four], 70, 4, perLetter)).toEqual([four.split(' ')])
    expect(levelLabelLines([`${four} East`], 70, 4, perLetter)).toBeNull()
  })

  // Carlito: the slot under a 576pt stage is 57pt at nine names and 43pt at twelve, and
  // "Southeast" is 41pt wide at 10pt, 57.4pt at 14pt
  const REGIONS = [
    'North America',
    'Western Europe',
    'Latin America',
    'Eastern Europe',
    'Southeast Asia',
    'Middle East',
    'Central Africa',
    'South Pacific',
    'Northern Europe',
    'East Asia',
    'South Asia',
    'West Africa',
  ]
  const regions = (count: number, pt: number, tail = '') => {
    const names = REGIONS.slice(0, count).map((n) => n + tail)
    const m = { ...stage('col'), categories: names }
    m.series = m.series.map((s) => ({ ...s, values: s.values.slice(0, count) }))
    m.catAxis = { labelSizePt: pt }
    m.valAxis = { labelSizePt: pt }
    const words = new Set(names.flatMap((n) => [n, ...n.split(' ')]))
    const drawn = draw(m, [576, 360]).labels.filter(
      (l) => words.has(l.text) || names.some((n) => n.includes(l.text) && l.text.includes(' ')),
    )
    return { angle: Math.abs(drawn[0]!.rotationDeg ?? 0), texts: drawn.map((l) => l.text) }
  }

  it.each([
    [6, 10, 0, 6],
    [9, 10, 0, 16],
    [12, 10, 45, 12],
    [6, 14, 0, 11],
    [9, 14, 45, 9],
  ])('%i two-word names at %ipt under a 3-D stage: %i°, %i lines', (count, pt, angle, lines) => {
    const got = regions(count, pt)
    expect([got.angle, got.texts.length]).toEqual([angle, lines])
  })

  it('four words wrap level into three lines where two words took two', () => {
    const got = regions(9, 10, ' Sales Region')
    expect(got.angle).toBe(0)
    expect(got.texts.slice(0, 6)).toEqual([
      'North',
      'America',
      'Sales Region',
      'Western',
      'Europe Sales',
      'Region',
    ])
  })
})

describe('names the file turns 90°', () => {
  it('run across the slot in lines, cut after a whole word when the lines run out', () => {
    const name = 'North America Region'
    expect(turnedLabelLines(name, 80, 3, perLetter)).toEqual(['North', 'America', 'Region'])
    expect(turnedLabelLines(name, 80, 2, perLetter)).toEqual(['North', 'America…'])
    expect(turnedLabelLines(name, 140, 1, perLetter)).toEqual(['North America…'])
    expect(turnedLabelLines(`${name}s East`, 140, 2, perLetter)).toEqual([
      'North America',
      'Regions East',
    ])
  })

  it('a word longer than the line is cut inside', () => {
    expect(turnedLabelLines('North America Region', 70, 2, perLetter)).toEqual(['North', 'Americ…'])
    expect(turnedLabelLines('North', 30, 2, perLetter)).toEqual(['No…'])
  })

  // Carlito at 18pt: a 576pt frame's six slots hold three lines each, a 300pt frame's one
  const SIX = [
    'N0 Alpha Bravo Charlie Delta Echo Foxtro',
    'N1 Bravo Charlie Delta Echo Foxtrot Golf',
    'N2 Charlie Delta Echo Foxtrot Golf Hotel',
    'N3 Delta Echo Foxtrot Golf Hotel India J',
    'N4 Echo Foxtrot Golf Hotel India Juliet',
    'N5 Foxtrot Golf Hotel India Juliet Kilo',
  ]
  const turned = (frame: [number, number]) => {
    const m = model({
      title: undefined,
      categories: SIX,
      valAxis: { labelSizePt: 18 },
      catAxis: { labelSizePt: 18, labelRotDeg: -90 },
    })
    m.series = m.series.map((s) => ({ ...s, values: s.values.slice(0, 6) }))
    return draw(m, frame).labels.filter((l) => l.rotationDeg === -90)
  }

  it('a wide frame draws the whole name on three lines', () => {
    const lines = turned([576, 360])
    expect(lines.slice(0, 3).map((l) => l.text)).toEqual([
      'N0 Alpha Bravo',
      'Charlie Delta Echo',
      'Foxtro',
    ])
    expect(lines).toHaveLength(18)
    expect(lines.some((l) => l.text.endsWith('…'))).toBe(false)
    expect(lines[1]!.x).toBeGreaterThan(lines[0]!.x)
  })

  it('a narrow frame has one line a name, cut after a word', () => {
    expect(turned([300, 360]).map((l) => l.text)).toEqual([
      'N0 Alpha Bravo…',
      'N1 Bravo Charlie…',
      'N2 Charlie Delta…',
      'N3 Delta Echo…',
      'N4 Echo Foxtrot…',
      'N5 Foxtrot Golf…',
    ])
  })

  it('a low frame gives the lines less length, so a name takes more of them', () => {
    const lines = turned([576, 240]).map((l) => l.text)
    expect(lines.slice(0, 4)).toEqual(['N0 Alpha', 'Bravo', 'Charlie', 'Delta…'])
    expect(lines).toHaveLength(24)
  })
})

describe('a legend in a frame too small for one row', () => {
  it('wraps into equal columns, each row a line lower', () => {
    expect(legendBand([50, 40, 50], 10, 300, 0)).toMatchObject({ cols: 3, rows: 1 })
    expect(legendBand([50, 40, 50], 10, 150, 0)).toMatchObject({ cols: 2, rows: 2 })
    expect(legendBand([50, 40, 50], 10, 150, 0).h).toBeCloseTo(27.7)
    expect(legendBand([50, 40, 50], 10, 60, 0)).toMatchObject({ cols: 1, rows: 3 })
    expect(legendBand([50, 40, 50], 10, 60, 0).h).toBeCloseTo(43.2)
  })

  // PowerPoint: 34pt under the plot at 18pt text, 24pt at 10pt
  it('takes a line of its text and 12pt around it', () => {
    expect(legendBand([50], 18, 300, 12).h).toBeCloseTo(34, 0)
    expect(legendBand([50], 10, 300, 12).h).toBeCloseTo(24.2, 1)
  })

  const names = (m: ChartModel, frame: [number, number]) =>
    draw(m, frame).labels.filter((l) => ['Alpha', 'Beta', 'Gamma'].includes(l.text))
  const big = { title: undefined, valAxis: { labelSizePt: 18 }, catAxis: { labelSizePt: 18 } }

  it('10pt names keep one row at 160pt, 18pt names stack', () => {
    expect(new Set(names(model(), [160, 120]).map((l) => l.y)).size).toBe(1)
    const stacked = names(model(big), [160, 120])
    expect(new Set(stacked.map((l) => l.y)).size).toBe(3)
    expect(new Set(stacked.map((l) => l.x)).size).toBe(1)
  })

  // 120x90 at 18pt: the legend's three rows and the labels leave the plot no height, and
  // the frame holds two of the rows
  it.each([
    ['columns', model(big), ['Alpha', 'Beta']],
    ['bars', model({ ...big, barDir: 'bar' }), ['Gamma', 'Beta']],
  ])('%s with nothing left for the plot keep their axes and draw no marks', (_, m, rows) => {
    const node = draw({ ...m, dataLabels: true }, [120, 90])
    expect(node.bars).toHaveLength(0)
    expect(node.labels.filter((l) => /^\d\.5$/.test(l.text))).toHaveLength(0)
    expect(node.axisLines.length).toBeGreaterThan(0)
    expect(names(m, [120, 90]).map((l) => l.text)).toEqual(rows)
    expect(node.swatches).toHaveLength(2)
    expect(names(m, [120, 130])).toHaveLength(3)
  })

  it.each(['col', 'bar'] as const)(
    'six rows over a 120x90 %s keep the ones inside the frame',
    (barDir) => {
      const six = model({ ...big, barDir })
      six.series = [...six.series, ...six.series, ...six.series].slice(0, 6)
      const rows = names(six, [120, 90])
      expect(rows.length).toBeGreaterThan(0)
      expect(rows.length).toBeLessThan(6)
      for (const l of rows) {
        expect(l.y).toBeGreaterThanOrEqual(0)
        expect(l.y * 0.75).toBeLessThan(90)
      }
    },
  )

  it.each(['pie', 'pie3D'] as const)('a %s the legend leaves no room is not drawn', (kind) => {
    const written = parseChartXml(
      buildChartSpaceXml({
        kind,
        categories: MONTHS,
        series: [{ name: 'Alpha', values: MONTHS.map((_, i) => i + 1) }],
        offset: { x: 0, y: 0, cx: 100, cy: 100 },
      }),
    )!
    const pie = { ...written, ...big, defaultTextPt: 18, legendPos: 'b' as const }
    const small = draw(pie, [120, 90])
    expect([small.wedges?.length ?? 0, small.paths?.length ?? 0]).toEqual([0, 0])
    // its legend keeps the first name, on the frame's bottom
    const listed = small.labels.filter((l) => MONTHS.includes(l.text))
    expect(listed.map((l) => l.text)).toEqual(['January'])
    expect(listed[0]!.y * 0.75).toBeGreaterThan(55)
    const roomy = draw(pie, [576, 360])
    expect((roomy.wedges?.length ?? 0) + (roomy.paths?.length ?? 0)).toBeGreaterThan(0)
  })

  it('without the legend the same frame draws its columns', () => {
    const bare = model({ ...big, legendPos: undefined, categories: MONTHS.slice(0, 4) })
    bare.series = bare.series.map((s) => ({ ...s, values: s.values.slice(0, 4) }))
    expect(draw(bare, [120, 90]).bars.length).toBeGreaterThan(0)
    expect(months(bare, [120, 90]).texts[0]).toBe('J…')
  })
})

describe('3-D bars in a small frame', () => {
  const sixteen = Array.from({ length: 16 }, (_, i) => `Item ${i + 1}`)
  const bars = (m: ChartModel): ChartModel => ({
    ...m,
    title: undefined,
    categories: sixteen,
    series: m.series.map((s, k) => ({
      ...s,
      name: `Series ${k + 1}`,
      values: sixteen.map((_, i) => 1 + (i % 5)),
    })),
    valAxis: { labelSizePt: 18 },
    catAxis: { labelSizePt: 18 },
  })
  const items = (m: ChartModel, frame: [number, number]) =>
    draw(bars(m), frame).labels.filter((l) => l.text.startsWith('Item'))

  // PowerPoint, 240x180 with sixteen 18pt names: two beside 3-D bars, three beside 2-D ones
  it('draw two names of sixteen where 2-D bars draw three', () => {
    expect(items(stage('bar'), [240, 180]).map((l) => l.text)).toEqual(['Item 1', 'Item 9'])
    expect(items(model({ barDir: 'bar' }), [240, 180]).map((l) => l.text)).toEqual([
      'Item 1',
      'Item 7',
      'Item 13',
    ])
  })

  it('keep the same room right of the stage whatever the frame width', () => {
    const rightRoom = ([w, h]: [number, number]) => {
      const node = draw(bars(stage('bar')), [w, h])
      const xs = (node.paths ?? []).flatMap((p) =>
        (p.d.match(/-?[\d.]+/g) ?? []).map(Number).filter((_, i) => i % 2 === 0),
      )
      return w - Math.max(...xs) * 0.75
    }
    const [wide, narrow] = [rightRoom([576, 360]), rightRoom([300, 200])]
    expect(wide).toBeGreaterThan(19)
    expect(wide).toBeLessThan(22)
    expect(Math.abs(wide - narrow)).toBeLessThan(1.5)
  })
})

describe('names beside 2-D bars', () => {
  it('end a little short of the plot, which starts where the widest drawn name allows', () => {
    const node = draw(model({ barDir: 'bar' }), [576, 360])
    const plotX = Math.min(...node.bars.map((b) => b.x))
    const widest = node.labels.find((l) => l.text === 'September')!
    const right =
      widest.x +
      metrics.measure('September', {
        fontFamily: 'Calibri',
        fontSizePx: widest.fontSizePx,
        bold: false,
        italic: false,
      })
    expect(plotX - right).toBeCloseTo(((10 * 4) / 3) * 0.95, 0)
    expect(plotX * 0.75).toBeLessThan(70)
  })
})

describe('right-angle 3-D columns as PowerPoint lays them out', () => {
  const four = MONTHS.slice(0, 4)
  const columns = (pt: number, legend: boolean, cats = four): ChartModel => {
    const m = stage('col')
    return {
      ...m,
      title: undefined,
      legendPos: legend ? 'b' : undefined,
      categories: cats,
      series: m.series.map((s, k) => ({
        ...s,
        name: `Series ${k + 1}`,
        values: cats.map((_, i) => (i === 1 && k === 0 ? 4.9 : 1 + ((i * 7 + k * 3) % 7) / 2)),
      })),
      valAxis: { labelSizePt: pt },
      catAxis: { labelSizePt: pt },
    }
  }
  const values = (m: ChartModel, frame: [number, number]) =>
    draw(m, frame)
      .labels.filter((l) => /^\d+(\.5)?$/.test(l.text))
      .map((l) => +l.text)
  const extent = (m: ChartModel, frame: [number, number]) => {
    const walls = { back: { fill: '#EEEEEE' }, floor: { fill: '#EEEEEE' } }
    const ys = (draw({ ...m, walls }, frame).paths ?? []).flatMap((p) =>
      (p.d.match(/-?[\d.]+/g) ?? []).map(Number).filter((_, i) => i % 2 === 1),
    )
    return { top: Math.min(...ys) * 0.75, bottom: Math.max(...ys) * 0.75 }
  }

  // the unit follows the stage one line of level names would leave, a label every 1.3em
  it('the value axis steps by 0.5 in a tall frame, by 1, 2 and 5 as it gets lower', () => {
    expect(values(columns(18, true), [576, 360])).toHaveLength(11)
    expect(values(columns(18, true), [400, 250])).toEqual([0, 1, 2, 3, 4, 5])
    expect(values(columns(18, false), [300, 200])).toEqual([0, 1, 2, 3, 4, 5])
    expect(values(columns(18, true), [300, 200])).toEqual([0, 2, 4, 6])
    expect(values(columns(18, true), [240, 160])).toEqual([0, 5])
  })

  it('names that turn or wrap do not change the unit, and it stops at ten intervals', () => {
    const long = four.map((n) => `${n} north west east south region`)
    expect(values(columns(18, true, long), [576, 360])).toHaveLength(11)
    expect(values(columns(18, true, MONTHS), [560, 350])).toHaveLength(11)
    expect(values(columns(18, true, MONTHS), [520, 325])).toEqual([0, 1, 2, 3, 4, 5])
    expect(values(columns(10, true, MONTHS), [920, 575])).toHaveLength(11)
  })

  it.each([
    [10, 15, 50.4],
    [18, 19, 75.2],
  ])('%ipt text: the stage stands %ipt under the top in every frame', (pt, top, under) => {
    for (const frame of [
      [576, 360],
      [920, 575],
    ] as Array<[number, number]>) {
      const box = extent(columns(pt, true), frame)
      expect(box.top).toBeCloseTo(top, 0)
      expect(frame[1] - box.bottom).toBeCloseTo(under, 0)
    }
  })

  it('twelve 18pt names turn 90° at 480pt and slant from 520pt', () => {
    const angle = (frame: [number, number]) =>
      Math.abs(
        draw(columns(18, true, MONTHS), frame).labels.find((l) => MONTHS.includes(l.text))
          ?.rotationDeg ?? 0,
      )
    expect(angle([480, 300])).toBe(90)
    expect(angle([520, 325])).toBe(45)
  })

  it('a frame with no height left for the stage draws no columns and the first name level', () => {
    const node = draw(stage('col'), [120, 90])
    expect(node.paths ?? []).toHaveLength(0)
    expect(node.picks ?? []).toHaveLength(0)
    expect(months(stage('col'), [120, 90])).toMatchObject({ count: 1, angle: 0, texts: ['J…'] })
    expect(node.labels.filter((l) => ['Alpha', 'Beta', 'Gamma'].includes(l.text))).toHaveLength(3)
    expect(draw(stage('col'), [160, 120]).paths!.length).toBeGreaterThan(0)
  })
})

describe('slanted names under a plot with no height', () => {
  it('are drawn whole', () => {
    const m = model({
      title: undefined,
      categories: MONTHS.slice(0, 4),
      valAxis: { labelSizePt: 18 },
      catAxis: { labelSizePt: 18 },
    })
    m.series = m.series.map((s, k) => ({
      ...s,
      name: `Series ${k + 1}`,
      values: s.values.slice(0, 4),
    }))
    const node = draw(m, [120, 90])
    expect(node.bars).toHaveLength(0)
    expect(months(m, [120, 90])).toMatchObject({ angle: 45, texts: ['January', 'March'] })
  })
})
