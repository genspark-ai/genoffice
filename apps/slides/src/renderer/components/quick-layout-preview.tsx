import type { ReactNode } from 'react'
import type { QuickLayout, QuickLayoutFamily } from '../chart-quick-layouts'
import { AXIS, C1, C2, GRID } from './ChartTypeDialog'

const W = 56
const H = 36
const PAPER = '#FFFFFF'
const INK = '#7F7F7F'
const SERIES = [
  { color: C1, values: [0.45, 0.75, 0.6] },
  { color: C2, values: [0.3, 0.5, 0.85] },
]
const LAST = 2

/** A chart in small with the parts a quick layout gives it, each where the layout puts it */
export function QuickLayoutPreview({
  layout,
  family,
}: {
  layout: QuickLayout
  family: QuickLayoutFamily
}) {
  const els: ReactNode[] = []
  const rect = (x: number, y: number, w: number, h: number, fill: string) =>
    els.push(<rect key={els.length} x={x} y={y} width={w} height={h} fill={fill} />)
  const line = (points: ReadonlyArray<readonly [number, number]>, stroke: string, width = 0.8) =>
    els.push(
      <polyline
        key={els.length}
        points={points.map((p) => p.join(',')).join(' ')}
        fill="none"
        stroke={stroke}
        strokeWidth={width}
      />,
    )
  const shape = (d: string, fill: string, opacity?: number) =>
    els.push(<path key={els.length} d={d} fill={fill} opacity={opacity} />)
  const dot = (x: number, y: number, r: number, fill: string) =>
    els.push(<circle key={els.length} cx={x} cy={y} r={r} fill={fill} />)

  // ---- what stands round the plot takes its room first ----
  let [left, top, right, bottom] = [5, 4, W - 4, H - 4]
  const sideways = family === 'bar'
  if (layout.title) {
    rect(W / 2 - 9, top - 1, 18, 2, INK)
    top += 4
  }
  const key = (x: number, y: number, color: string) => rect(x, y, 3, 2, color)
  if (layout.legendPos === 'r' || layout.legendPos === 'l') {
    const x = layout.legendPos === 'r' ? right - 3 : left - 1
    key(x, H / 2 - 3, C1)
    key(x, H / 2 + 1, C2)
    if (layout.legendPos === 'r') right -= 6
    else left += 6
  } else if (layout.legendPos !== 'none') {
    const y = layout.legendPos === 't' ? top - 1 : bottom - 1
    key(W / 2 - 5, y, C1)
    key(W / 2 + 2, y, C2)
    if (layout.legendPos === 't') top += 4
    else bottom -= 4
  }
  const [underTitle, sideTitle] = sideways
    ? [layout.valAxisTitle, layout.catAxisTitle]
    : [layout.catAxisTitle, layout.valAxisTitle]
  if (underTitle) {
    rect((left + right) / 2 - 5, bottom - 0.5, 10, 1.5, INK)
    bottom -= 4
  }
  if (sideTitle) {
    rect(left - 2, (top + bottom) / 2 - 4, 1.5, 8, INK)
    left += 3
  }
  if (layout.dataTable) {
    const y = bottom - 7
    for (const dy of [0, 3.5, 7])
      line(
        [
          [left, y + dy],
          [right, y + dy],
        ],
        AXIS,
      )
    for (let i = 0; i <= 3; i++) {
      const x = left + ((right - left) * i) / 3
      line(
        [
          [x, y],
          [x, y + 7],
        ],
        AXIS,
      )
    }
    bottom = y
  }
  const [w, h] = [right - left, bottom - top]
  const spec = layout.labels
  const labelled = (series: number, point: number) =>
    !!spec &&
    (spec.on === 'all' ||
      (spec.on === 'lastSeries' && series === SERIES.length - 1) ||
      (spec.on === 'lastPoint' && point === LAST))
  // a label that also gives a name is longer
  const labelW = spec && (spec.seriesName || spec.categoryName) ? 5 : 2.5

  if (family === 'pie' || family === 'doughnut') {
    const [cx, cy, r] = [left + w / 2, top + h / 2, Math.min(w, h) / 2]
    dot(cx, cy, r, C1)
    shape(`M ${cx} ${cy} V ${cy - r} A ${r} ${r} 0 0 1 ${cx + r * 0.866} ${cy + r / 2} Z`, C2)
    if (family === 'doughnut') dot(cx, cy, (r * (layout.holeSizePct ?? 75)) / 100, PAPER)
    if (spec) {
      // a percentage is a short mark, a value a long one, a name a line over it
      const mark = spec.percent ? 2.5 : spec.value ? 4 : 0
      for (const x of [cx - r - 6, cx + r + 1]) {
        if (spec.categoryName) rect(x, cy - 2, 5, 1.4, INK)
        if (mark) rect(x, cy + 0.6, mark, 1.4, INK)
      }
    }
  } else {
    // a category's place and a value, each 0..1, on the page
    const at = (c: number, v: number): [number, number] =>
      sideways ? [left + w * v, bottom - h * c] : [left + w * c, bottom - h * v]
    const across = (v: number, stroke: string) => line([at(0, v), at(1, v)], stroke, 0.6)
    if (layout.minorGridlines) for (const v of [1 / 6, 1 / 2, 5 / 6]) across(v, GRID)
    if (layout.gridlines) for (const v of [1 / 3, 2 / 3, 1]) across(v, AXIS)
    const upright = (c: number, stroke: string) => line([at(c, 0), at(c, 1)], stroke, 0.6)
    if (layout.catMinorGridlines) for (const c of [1 / 6, 1 / 2, 5 / 6]) upright(c, GRID)
    if (layout.catGridlines) for (const c of [1 / 3, 2 / 3, 1]) upright(c, AXIS)
    if (!layout.valAxisHidden) line([at(0, 0), at(0, 1)], INK)
    if (!layout.catAxisHidden && !layout.catAxisLineHidden) line([at(0, 0), at(1, 0)], INK)
    const tick = (c: number, v: number, down: boolean) => {
      const [x, y] = at(c, v)
      line([[x, y], down ? [x, y + 1.5] : [x - 1.5, y]], INK)
    }
    if (layout.valAxisTickOut) for (const v of [0, 1 / 3, 2 / 3, 1]) tick(0, v, sideways)
    if (layout.catAxisTickOut) for (const c of [0, 1 / 3, 2 / 3, 1]) tick(c, 0, !sideways)

    const middle = (i: number) => (i + 0.5) / 3
    const label = (s: number, i: number, c: number, v: number) => {
      if (!labelled(s, i)) return
      const inside = spec?.pos === 'inEnd'
      const [x, y] = at(c, v)
      const [dx, dy] =
        spec?.pos === 'r'
          ? [1.5, -0.7]
          : spec?.pos === 'ctr'
            ? [-labelW / 2, -0.7]
            : sideways
              ? [inside ? -labelW - 0.6 : 0.8, -0.7]
              : [-labelW / 2, inside ? 0.8 : -2.2]
      rect(x + dx, y + dy, labelW, 1.4, inside ? PAPER : INK)
    }
    const bars = (shown: typeof SERIES) => {
      const overlap = (layout.overlapPct ?? 0) / 100
      const wide = shown.length - overlap * (shown.length - 1)
      const thick = 1 / 3 / (wide + (layout.gapWidthPct ?? 150) / 100)
      shown.forEach(({ color, values }, s) =>
        values.forEach((v, i) => {
          const c = middle(i) - (thick * wide) / 2 + s * thick * (1 - overlap)
          const [a, b] = [at(c, 0), at(c + thick, v)]
          rect(
            Math.min(a[0], b[0]),
            Math.min(a[1], b[1]),
            Math.abs(a[0] - b[0]),
            Math.abs(a[1] - b[1]),
            color,
          )
        }),
      )
      // over every bar, so none hides the label of another
      shown.forEach(({ values }, s) =>
        values.forEach((v, i) =>
          label(s, i, middle(i) - (thick * wide) / 2 + s * thick * (1 - overlap) + thick / 2, v),
        ),
      )
    }
    const curve = (s: number) => {
      const { color, values } = SERIES[s]!
      line(
        values.map((v, i) => at(middle(i), v)),
        color,
        1.4,
      )
    }
    const labels = () =>
      SERIES.forEach(({ values }, s) => values.forEach((v, i) => label(s, i, middle(i), v)))
    const tops = SERIES[0]!.values.map((v, i) => Math.max(v, SERIES[1]!.values[i]!))
    const lows = SERIES[0]!.values.map((v, i) => Math.min(v, SERIES[1]!.values[i]!))
    const spans = (floor: number[]) =>
      tops.forEach((v, i) => line([at(middle(i), floor[i]!), at(middle(i), v)], INK, 0.6))

    if (family === 'line') {
      if (layout.dropLines) spans([0, 0, 0])
      if (layout.hiLowLines) spans(lows)
      curve(0)
      curve(1)
      labels()
    } else if (family === 'area') {
      for (const { color, values } of SERIES) {
        const over = values.map((v, i) => at(i / 2, v).join(' '))
        shape(
          `M ${at(0, 0).join(' ')} L ${over.join(' L ')} L ${at(1, 0).join(' ')} Z`,
          color,
          0.75,
        )
      }
      if (layout.dropLines) tops.forEach((v, i) => line([at(i / 2, 0), at(i / 2, v)], INK, 0.6))
      SERIES.forEach(({ values }, s) => values.forEach((v, i) => label(s, i, 0.1 + i * 0.4, v / 2)))
    } else if (family === 'scatter') {
      SERIES.forEach(({ color, values }) =>
        values.forEach((v, i) => dot(...at(middle(i), v), 1.3, color)),
      )
      labels()
    } else if (family === 'stock') {
      spans(lows)
      lows.forEach((v, i) => {
        const close = (v + tops[i]!) / 2
        const [x, y] = at(middle(i), close)
        rect(x, y - 0.6, 3, 1.2, C1)
        label(0, i, middle(i), tops[i]!)
      })
    } else if (family === 'combo') {
      bars([SERIES[0]!])
      curve(1)
      SERIES[1]!.values.forEach((v, i) => label(1, i, middle(i), v))
    } else bars(SERIES)
  }
  return (
    <svg className="rb-layout-chart" width={W} height={H} viewBox={`0 0 ${W} ${H}`} aria-hidden>
      <rect width={W} height={H} fill={PAPER} />
      {els}
    </svg>
  )
}
