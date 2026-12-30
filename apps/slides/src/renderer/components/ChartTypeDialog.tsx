/**
 * Change chart type dialog: PowerPoint's categories as a list, the kinds of the picked one as
 * SVG thumbnail cards.
 * Single click selects, double click applies directly; OK calls back onConfirm.
 */
import { useRef, useState, type ReactNode } from 'react'
import {
  CHART_CATEGORIES,
  CHART_KIND_LABELS,
  isChartexKind,
  type ChartPresetDef,
} from '../insert-presets'
import type { ChartStyleInfo } from '@genoffice/pptx-render'
import { useI18n, type StringKey } from '../i18n/locale'
import { useModalDialog } from './modal-dialog'

type ChartKind = ChartPresetDef['kind']

const KINDS = CHART_KIND_LABELS.map(([kind, label]) => ({ kind, label }))

/** A bubble or stock chart reads its columns by position: rows and columns cannot be swapped */
export const readsColumnsByPosition = (kind: string | undefined): boolean =>
  kind === 'bubble' || kind === 'bubble3D' || kind === 'stockHLC' || kind === 'stockOHLC'

// a flat and a 3-D bubble chart read the same columns
const dataShape = (kind: ChartKind): ChartKind | 'rows' =>
  kind === 'bubble3D' ? 'bubble' : readsColumnsByPosition(kind) ? kind : 'rows'

/** A surface is coloured by value band: it takes neither series colours nor data labels */
export const isSurfaceKind = (kind: string | undefined): boolean =>
  kind === 'surface3D' ||
  kind === 'surfaceWireframe3D' ||
  kind === 'contour' ||
  kind === 'contourWireframe'

/** A chart changes type within its own part format: the kinds of the 2014 extension
 *  among themselves, the classic kinds among themselves */
export function chartKindsFor(current: ChartKind | undefined): ChartKind[] {
  const all = KINDS.map((k) => k.kind)
  if (current == null) return all
  // a bubble or a stock chart reads its columns by position, so only a chart that already
  // is one keeps the entry; any of them can become a kind that takes plain rows
  return all.filter(
    (k) =>
      isChartexKind(k) === isChartexKind(current) &&
      (dataShape(k) === 'rows' || dataShape(k) === dataShape(current)),
  )
}

/**
 * What Change Chart Type shows for a chart, wherever it is opened from: the entry the chart
 * is now (none when no entry describes it) and the entries it can become.
 */
export function chartTypeChoice(info: ChartStyleInfo | null | undefined): {
  current: ChartKind | undefined
  entries: Array<{ kind: ChartKind; label: StringKey }>
  /** The same entries under PowerPoint's categories and sub-headings; empty ones are left out */
  categories: Array<{
    title: StringKey
    groups: Array<{ title: StringKey; kinds: Array<{ kind: ChartKind; label: StringKey }> }>
  }>
} {
  const current = info?.presetKind
  const family = info && info.kind !== 'unknown' && info.kind !== 'surface' ? info.kind : undefined
  const kinds = chartKindsFor(current ?? family)
  const categories = CHART_CATEGORIES.map((category) => ({
    title: category.title,
    groups: category.groups
      .map((group) => ({
        title: group.title,
        kinds: group.kinds
          .filter(([kind]) => kinds.includes(kind))
          .map(([kind, label]) => ({ kind, label })),
      }))
      .filter((group) => group.kinds.length > 0),
  })).filter((category) => category.groups.length > 0)
  return { current, entries: KINDS.filter((k) => kinds.includes(k.kind)), categories }
}

export const C1 = '#4472C4'
export const C2 = '#ED7D31'
const C3 = '#A5A5A5'
export const AXIS = '#B9BEC6'
export const GRID = '#E4E7EB'

/** Front, top and side colour of an extruded mark, per series */
const FACES_3D = [
  [C1, '#6B8FD4', '#2F5496'],
  [C2, '#F4A46E', '#B85A1D'],
  [C3, '#C4C4C4', '#7A7A7A'],
] as const

/** The marks a 3-D kind's thumbnail draws: a list of values per series, stacked end on end
 *  in one row or standing in `rows` behind one another */
const STAGE_3D = {
  bar3DStacked: {
    marks: [
      [0.4, 0.55, 0.3, 0.45],
      [0.3, 0.35, 0.4, 0.25],
    ],
    horizontal: false,
    rows: 1,
  },
  bar3DPercentStacked: {
    marks: [
      [0.4, 0.6, 0.3, 0.5],
      [0.6, 0.4, 0.7, 0.5],
    ],
    horizontal: false,
    rows: 1,
  },
  bar3DStandard: {
    marks: [
      [0.5, 0.75, 0.4, 0.6],
      [0.8, 0.55, 0.7, 0.9],
    ],
    horizontal: false,
    rows: 2,
  },
  barH3D: { marks: [[0.85, 0.55, 0.7, 0.4]], horizontal: true, rows: 1 },
  barH3DStacked: {
    marks: [
      [0.5, 0.3, 0.45, 0.2],
      [0.3, 0.2, 0.2, 0.15],
    ],
    horizontal: true,
    rows: 1,
  },
  barH3DPercentStacked: {
    marks: [
      [0.6, 0.35, 0.7, 0.5],
      [0.4, 0.65, 0.3, 0.5],
    ],
    horizontal: true,
    rows: 1,
  },
  line3D: { marks: [], horizontal: false, rows: 2 },
  area3D: {
    marks: [
      [0.35, 0.5, 0.3, 0.45],
      [0.6, 0.85, 0.7, 0.9],
    ],
    horizontal: false,
    rows: 2,
  },
  area3DStacked: {
    marks: [
      [0.3, 0.45, 0.35, 0.5],
      [0.6, 0.8, 0.65, 0.85],
    ],
    horizontal: false,
    rows: 1,
  },
  area3DPercentStacked: {
    marks: [
      [0.4, 0.6, 0.35, 0.5],
      [1, 1, 1, 1],
    ],
    horizontal: false,
    rows: 1,
  },
} as const satisfies Record<
  string,
  { marks: readonly (readonly number[])[]; horizontal: boolean; rows: number }
>

/** SVG chart-kind thumbnail, shared by this dialog and the Insert-tab chart gallery. */
export function ChartKindThumb({ kind, width = 96 }: { kind: ChartKind; width?: number }) {
  const W = 96
  const H = 60
  const plot = { x: 9, y: 7, w: W - 18, h: H - 15 }
  const bottom = plot.y + plot.h
  const els: ReactNode[] = []
  const cartesian =
    kind !== 'pie' &&
    kind !== 'pie3D' &&
    kind !== 'doughnut' &&
    kind !== 'radar' &&
    !isSurfaceKind(kind) &&
    kind !== 'treemap' &&
    kind !== 'sunburst' &&
    kind !== 'funnel'

  if (cartesian) {
    for (let i = 1; i <= 2; i++) {
      const y = plot.y + (plot.h * i) / 3
      els.push(
        <line
          key={`g${i}`}
          x1={plot.x}
          y1={y}
          x2={plot.x + plot.w}
          y2={y}
          stroke={GRID}
          strokeWidth={1}
        />,
      )
    }
    els.push(
      <path
        key="axis"
        d={`M ${plot.x} ${plot.y} V ${bottom} H ${plot.x + plot.w}`}
        fill="none"
        stroke={AXIS}
        strokeWidth={1.2}
      />,
    )
  }

  const px = (t: number) => plot.x + plot.w * t
  const py = (v: number) => bottom - plot.h * v

  if (kind === 'treemap') {
    const cells: Array<[number, number, number, number, string]> = [
      [0, 0, 0.55, 1, C1],
      [0.55, 0, 0.45, 0.55, C2],
      [0.55, 0.55, 0.27, 0.45, C3],
      [0.82, 0.55, 0.18, 0.45, C1],
    ]
    cells.forEach(([x, y, w, h, fill], i) =>
      els.push(
        <rect
          key={`tm${i}`}
          x={plot.x + plot.w * x + 0.5}
          y={plot.y + plot.h * y + 0.5}
          width={plot.w * w - 1}
          height={plot.h * h - 1}
          fill={fill}
        />,
      ),
    )
  } else if (kind === 'sunburst') {
    const r = H / 2 - 6
    const ring = 2 * Math.PI * (r - 4)
    els.push(
      <circle
        key="sb1"
        cx={W / 2}
        cy={H / 2}
        r={r - 4}
        fill="none"
        stroke={C1}
        strokeWidth={8}
        strokeDasharray={`${ring * 0.45} ${ring * 0.03} ${ring * 0.3} ${ring * 0.03} ${ring * 0.16} ${ring * 0.03}`}
      />,
    )
    els.push(<circle key="sb2" cx={W / 2} cy={H / 2} r={r - 10} fill={C2} />)
    els.push(<circle key="sb3" cx={W / 2} cy={H / 2} r={(r - 10) * 0.45} fill="var(--surface)" />)
  } else if (kind === 'funnel') {
    ;[1, 0.78, 0.56, 0.36, 0.2].forEach((w, i) =>
      els.push(
        <rect
          key={`fn${i}`}
          x={plot.x + (plot.w * (1 - w)) / 2}
          y={plot.y + (plot.h / 5) * i + 1}
          width={plot.w * w}
          height={plot.h / 5 - 2}
          fill={C1}
        />,
      ),
    )
  } else if (kind === 'histogram' || kind === 'pareto') {
    const vals = kind === 'histogram' ? [0.3, 0.6, 0.9, 0.55, 0.25] : [0.9, 0.6, 0.4, 0.25, 0.15]
    const slot = plot.w / vals.length
    vals.forEach((v, i) =>
      els.push(
        <rect
          key={`hb${i}`}
          x={plot.x + i * slot + 0.5}
          y={py(v)}
          width={slot - 1}
          height={plot.h * v}
          fill={C1}
        />,
      ),
    )
    if (kind === 'pareto') {
      const cum = [0.39, 0.65, 0.83, 0.93, 1]
      els.push(
        <polyline
          key="pl"
          points={cum.map((v, i) => `${plot.x + (i + 0.5) * slot},${py(v * 0.95)}`).join(' ')}
          fill="none"
          stroke={C2}
          strokeWidth={2}
        />,
      )
    }
  } else if (kind === 'boxWhisker') {
    const boxes: Array<[number, number, number, number, number, string]> = [
      [0.28, 0.15, 0.35, 0.65, 0.85, C1],
      [0.72, 0.3, 0.45, 0.75, 0.95, C2],
    ]
    boxes.forEach(([t, lo, q1, q3, hi, fill], i) => {
      const x = px(t)
      els.push(
        <path
          key={`bw${i}`}
          d={`M ${x} ${py(lo)} V ${py(hi)} M ${x - 5} ${py(lo)} h 10 M ${x - 5} ${py(hi)} h 10`}
          stroke={AXIS}
          strokeWidth={1.2}
          fill="none"
        />,
      )
      els.push(
        <rect
          key={`bb${i}`}
          x={x - 9}
          y={py(q3)}
          width={18}
          height={plot.h * (q3 - q1)}
          fill={fill}
        />,
      )
    })
  } else if (kind === 'waterfall') {
    const spans: Array<[number, number, string]> = [
      [0, 0.5, C1],
      [0.5, 0.8, C1],
      [0.55, 0.8, C2],
      [0.55, 0.7, C1],
      [0, 0.7, C3],
    ]
    const slot = plot.w / spans.length
    spans.forEach(([from, to, fill], i) =>
      els.push(
        <rect
          key={`wf${i}`}
          x={plot.x + i * slot + 2}
          y={py(to)}
          width={slot - 4}
          height={plot.h * (to - from)}
          fill={fill}
        />,
      ),
    )
  } else if (kind === 'bar' || kind.startsWith('comboBarLine')) {
    const vals = kind === 'bar' ? [0.55, 0.85, 0.45, 0.7] : [0.5, 0.75, 0.4, 0.62]
    const slot = plot.w / vals.length
    const barW = 10
    vals.forEach((v, i) => {
      const x = plot.x + i * slot + (slot - (kind === 'bar' ? barW * 2 : barW)) / 2
      els.push(<rect key={`b${i}`} x={x} y={py(v)} width={barW} height={plot.h * v} fill={C1} />)
      if (kind === 'bar')
        els.push(
          <rect
            key={`b${i}2`}
            x={x + barW}
            y={py(v * 0.6)}
            width={barW}
            height={plot.h * v * 0.6}
            fill={C2}
          />,
        )
    })
    if (kind.startsWith('comboBarLine')) {
      const pts = vals.map((v, i) => `${plot.x + (i + 0.5) * slot},${py(Math.min(v + 0.22, 0.95))}`)
      els.push(<polyline key="cl" points={pts.join(' ')} fill="none" stroke={C2} strokeWidth={2} />)
      // PowerPoint's own combos draw the line bare
      const marked = kind === 'comboBarLine' ? vals : []
      marked.forEach((v, i) =>
        els.push(
          <circle
            key={`cd${i}`}
            cx={plot.x + (i + 0.5) * slot}
            cy={py(Math.min(v + 0.22, 0.95))}
            r={2}
            fill={C2}
          />,
        ),
      )
      // the secondary axis the line is measured on
      if (kind !== 'comboBarLinePrimary')
        els.push(
          <line
            key="ax2"
            x1={plot.x + plot.w}
            y1={plot.y}
            x2={plot.x + plot.w}
            y2={bottom}
            stroke={AXIS}
            strokeWidth={1.2}
          />,
        )
    }
  } else if (kind === 'comboAreaColumn') {
    // two stacked bands with a column over each category
    const low = [0.25, 0.4, 0.3, 0.45]
    const high = [0.5, 0.7, 0.55, 0.8]
    const slot = plot.w / low.length
    const at = (i: number) => plot.x + (i + 0.5) * slot
    const band = (top: number[], base: number[]) =>
      [
        ...top.map((v, i) => `${at(i)},${py(v)}`),
        ...base.map((v, i) => `${at(i)},${py(v)}`).reverse(),
      ].join(' ')
    els.push(<polygon key="a2" points={band(high, low)} fill={C2} />)
    els.push(
      <polygon
        key="a1"
        points={band(
          low,
          low.map(() => 0),
        )}
        fill={C1}
      />,
    )
    const barW = 8
    ;[0.35, 0.6, 0.45, 0.65].forEach((v, i) =>
      els.push(
        <rect
          key={`c${i}`}
          x={at(i) - barW / 2}
          y={py(v)}
          width={barW}
          height={plot.h * v}
          fill={C3}
        />,
      ),
    )
  } else if (kind in STAGE_3D) {
    // every mark is a front face with its top and its side leaning away by `d`
    const { marks, horizontal, rows } = STAGE_3D[kind as keyof typeof STAGE_3D]
    const d = 4
    const box = (key: string, x: number, y: number, w: number, h: number, c: number) => {
      const [front, top, side] = FACES_3D[c % FACES_3D.length]!
      els.push(
        <path key={`${key}t`} d={`M ${x} ${y} h ${w} l ${d} ${-d} h ${-w} Z`} fill={top} />,
        <path
          key={`${key}s`}
          d={`M ${x + w} ${y} l ${d} ${-d} v ${h} l ${-d} ${d} Z`}
          fill={side}
        />,
        <rect key={`${key}f`} x={x} y={y} width={w} height={h} fill={front} />,
      )
    }
    const room = { w: plot.w - d * rows, h: plot.h - d * rows }
    if (kind === 'line3D') {
      ;[
        [0.5, 0.75, 0.55, 0.85],
        [0.3, 0.2, 0.45, 0.35],
      ].forEach((vals, r) => {
        const off = (1 - r) * d * 1.5
        const at = vals.map((v, i) => [
          plot.x + off + (room.w * (i + 0.5)) / vals.length,
          bottom - off - room.h * v,
        ])
        const [front, top] = FACES_3D[1 - r]!
        for (let i = 0; i + 1 < at.length; i++) {
          const [a, b] = [at[i]!, at[i + 1]!]
          els.push(
            <path
              key={`r${r}${i}`}
              d={`M ${a[0]} ${a[1]} L ${b[0]} ${b[1]} l ${d} ${-d} L ${a[0]! + d} ${a[1]! - d} Z`}
              fill={b[1]! < a[1]! ? front : top}
            />,
          )
        }
      })
    } else if (kind.startsWith('area3D')) {
      // a stack is drawn from its top band down, so each band stays in front of the one above
      const bands = marks.map((vals, r) => ({ vals, r }))
      if (rows === 1) bands.reverse()
      bands.forEach(({ vals, r }) => {
        const back = rows > 1 ? (marks.length - 1 - r) * d * 1.5 : 0
        const c = rows > 1 ? marks.length - 1 - r : r
        const [front, top, side] = FACES_3D[c]!
        const at = vals.map((v, i) => [
          plot.x + back + (room.w * i) / (vals.length - 1),
          bottom - back - room.h * v,
        ])
        const floor =
          bottom - back - (rows > 1 || r === 0 ? 0 : room.h * marks[0]![vals.length - 1]!)
        const last = at[at.length - 1]!
        els.push(
          <path
            key={`ar${r}`}
            d={`M ${at.map((q) => `${q[0]} ${q[1]}`).join(' L ')} l ${d} ${-d} L ${at
              .map((q) => `${q[0]! + d} ${q[1]! - d}`)
              .reverse()
              .join(' L ')} Z`}
            fill={top}
          />,
          <path
            key={`as${r}`}
            d={`M ${last[0]} ${last[1]} l ${d} ${-d} V ${floor - d} l ${-d} ${d} Z`}
            fill={side}
          />,
          <path
            key={`af${r}`}
            d={`M ${at.map((q) => `${q[0]} ${q[1]}`).join(' L ')} V ${bottom - back} H ${at[0]![0]} Z`}
            fill={front}
          />,
        )
      })
    } else {
      const n = marks[0]!.length
      const slot = (horizontal ? room.h : room.w) / n
      const thick = Math.min(slot * 0.6, 11)
      // the back rows first; a stack grows from the axis
      const order = rows > 1 ? [...marks.keys()].reverse() : [...marks.keys()]
      for (let i = 0; i < n; i++) {
        let from = 0
        for (const r of order) {
          const v = marks[r]![i]!
          const back = rows > 1 ? r * d * 1.5 : 0
          const across = (horizontal ? n - 1 - i : i) * slot + (slot - thick) / 2
          if (horizontal)
            box(
              `b${r}${i}`,
              plot.x + back + room.w * from,
              plot.y + d * rows - back + across,
              room.w * v,
              thick,
              r,
            )
          else
            box(
              `b${r}${i}`,
              plot.x + back + across,
              bottom - back - room.h * (from + v),
              thick,
              room.h * v,
              r,
            )
          if (rows === 1) from += v
        }
      }
    }
  } else if (kind === 'bar3D') {
    const vals = [0.55, 0.85, 0.45, 0.7]
    const slot = plot.w / vals.length
    const barW = 12
    const d = 4
    vals.forEach((v, i) => {
      const x = plot.x + i * slot + (slot - barW) / 2
      const y = py(v)
      const h = plot.h * v
      els.push(
        <path key={`t${i}`} d={`M ${x} ${y} h ${barW} l ${d} ${-d} h ${-barW} Z`} fill="#6B8FD4" />,
      )
      els.push(
        <path
          key={`f${i}`}
          d={`M ${x + barW} ${y} l ${d} ${-d} v ${h} l ${-d} ${d} Z`}
          fill="#2F5496"
        />,
      )
      els.push(<rect key={`b${i}`} x={x} y={y} width={barW} height={h} fill={C1} />)
    })
  } else if (kind === 'barStacked' || kind === 'barPercentStacked') {
    const vals: Array<[number, number]> =
      kind === 'barStacked'
        ? [
            [0.4, 0.3],
            [0.55, 0.35],
            [0.3, 0.4],
            [0.45, 0.25],
          ]
        : [
            [0.4, 0.6],
            [0.6, 0.4],
            [0.3, 0.7],
            [0.5, 0.5],
          ]
    const slot = plot.w / vals.length
    const barW = 13
    vals.forEach(([a, b], i) => {
      const x = plot.x + i * slot + (slot - barW) / 2
      els.push(<rect key={`s${i}a`} x={x} y={py(a)} width={barW} height={plot.h * a} fill={C1} />)
      els.push(
        <rect key={`s${i}b`} x={x} y={py(a + b)} width={barW} height={plot.h * b} fill={C2} />,
      )
    })
  } else if (kind === 'barHStacked' || kind === 'barHPercentStacked') {
    const pairs: Array<[number, number]> =
      kind === 'barHStacked'
        ? [
            [0.5, 0.3],
            [0.3, 0.2],
            [0.45, 0.2],
            [0.2, 0.15],
          ]
        : [
            [0.6, 0.4],
            [0.35, 0.65],
            [0.7, 0.3],
            [0.5, 0.5],
          ]
    const slot = plot.h / pairs.length
    pairs.forEach(([a, b], i) => {
      const y = plot.y + i * slot + (slot - 8) / 2
      els.push(<rect key={`hs${i}a`} x={plot.x} y={y} width={plot.w * a} height={8} fill={C1} />)
      els.push(<rect key={`hs${i}b`} x={px(a)} y={y} width={plot.w * b} height={8} fill={C2} />)
    })
  } else if (kind === 'barH') {
    const vals = [0.85, 0.55, 0.7, 0.4]
    const slot = plot.h / vals.length
    const barW = 8
    vals.forEach((v, i) => {
      const y = plot.y + i * slot + (slot - barW) / 2
      els.push(
        <rect
          key={`h${i}`}
          x={plot.x}
          y={y}
          width={plot.w * v}
          height={barW}
          fill={i % 2 ? C2 : C1}
        />,
      )
    })
  } else if (kind.startsWith('line')) {
    const markers = !kind.endsWith('NoMarkers')
    const family = kind.replace(/(No)?Markers$/, '')
    const mk = (vals: number[], color: string, key: string) => {
      const pts = vals.map((v, i) => [px((i + 0.5) / vals.length), py(v)] as const)
      els.push(
        <polyline
          key={key}
          points={pts.map((p) => p.join(',')).join(' ')}
          fill="none"
          stroke={color}
          strokeWidth={2}
        />,
      )
      if (markers)
        pts.forEach((p, i) =>
          els.push(<circle key={`${key}d${i}`} cx={p[0]} cy={p[1]} r={2} fill={color} />),
        )
    }
    if (family === 'line') {
      mk([0.25, 0.6, 0.45, 0.85], C1, 'l1')
      mk([0.12, 0.32, 0.6, 0.5], C2, 'l2')
    } else {
      // the upper line is the running total: level across the top when it is 100%
      mk([0.2, 0.3, 0.25, 0.4], C1, 'l1')
      mk(family === 'lineStacked' ? [0.5, 0.7, 0.6, 0.9] : [0.95, 0.95, 0.95, 0.95], C2, 'l2')
    }
  } else if (kind === 'area' || kind === 'areaStacked' || kind === 'areaPercentStacked') {
    const mk = (vals: number[], color: string, key: string) => {
      const pts = vals.map((v, i) => `${px(i / (vals.length - 1))},${py(v)}`)
      els.push(
        <path
          key={key}
          d={`M ${plot.x} ${bottom} L ${pts.join(' L ')} L ${plot.x + plot.w} ${bottom} Z`}
          fill={color}
          opacity={0.75}
        />,
      )
    }
    if (kind === 'area') {
      mk([0.4, 0.7, 0.5, 0.85, 0.6], C1, 'a1')
      mk([0.2, 0.35, 0.28, 0.5, 0.32], C2, 'a2')
    } else {
      mk(kind === 'areaStacked' ? [0.55, 0.8, 0.65, 0.95, 0.7] : [1, 1, 1, 1, 1], C2, 'a1')
      mk([0.25, 0.4, 0.3, 0.5, 0.35], C1, 'a2')
    }
  } else if (kind.startsWith('scatter')) {
    const line = kind !== 'scatterMarkers'
    const dots = kind === 'scatter' || kind.endsWith('Markers')
    const smooth = kind === 'scatterSmoothMarkers' || kind === 'scatterSmooth'
    const d1: Array<[number, number]> = [
      [0.12, 0.25],
      [0.28, 0.45],
      [0.45, 0.4],
      [0.62, 0.65],
      [0.82, 0.85],
    ]
    const d2: Array<[number, number]> = [
      [0.2, 0.1],
      [0.4, 0.22],
      [0.58, 0.35],
      [0.78, 0.5],
    ]
    for (const [pts, color, key] of [
      [d1, C1, 's1'],
      [d2, C2, 's2'],
    ] as const) {
      if (line) {
        const at = pts.map(([x, y]) => [px(x), py(y)] as const)
        // a smooth line bends through the midpoints; a straight one joins the points
        const d = smooth
          ? at.reduce(
              (path, [x, y], i) =>
                i === 0 ? `M ${x} ${y}` : `${path} Q ${at[i - 1]![0]} ${y} ${x} ${y}`,
              '',
            )
          : `M ${at.map((p) => p.join(' ')).join(' L ')}`
        els.push(<path key={`${key}l`} d={d} fill="none" stroke={color} strokeWidth={1.5} />)
      }
      if (dots)
        pts.forEach(([x, y], i) =>
          els.push(<circle key={`${key}${i}`} cx={px(x)} cy={py(y)} r={2.6} fill={color} />),
        )
    }
  } else if (kind === 'bubble' || kind === 'bubble3D') {
    const dots: Array<[number, number, number]> = [
      [0.2, 0.35, 5],
      [0.5, 0.7, 9],
      [0.8, 0.3, 7],
    ]
    dots.forEach(([x, y, r], i) => {
      els.push(
        <circle key={`b${i}`} cx={px(x)} cy={py(y)} r={r} fill={i % 2 ? C2 : C1} opacity={0.85} />,
      )
      // a sphere: the light sits up and left of its centre
      if (kind === 'bubble3D')
        els.push(
          <circle
            key={`bl${i}`}
            cx={px(x) - r * 0.3}
            cy={py(y) - r * 0.35}
            r={r * 0.4}
            fill={FACES_3D[i % 2]![1]}
          />,
          <circle
            key={`bh${i}`}
            cx={px(x) - r * 0.36}
            cy={py(y) - r * 0.42}
            r={r * 0.16}
            fill={GRID}
          />,
        )
    })
  } else if (kind === 'stockHLC' || kind === 'stockOHLC') {
    const days: Array<[number, number, number, number]> = [
      [0.8, 0.2, 0.35, 0.6],
      [0.9, 0.35, 0.7, 0.45],
      [0.75, 0.15, 0.3, 0.55],
      [0.95, 0.4, 0.5, 0.8],
    ]
    days.forEach(([high, low, open, close], i) => {
      const x = px((i + 0.5) / days.length)
      els.push(
        <line
          key={`w${i}`}
          x1={x}
          y1={py(high)}
          x2={x}
          y2={py(low)}
          stroke={AXIS}
          strokeWidth={1.4}
        />,
      )
      if (kind === 'stockOHLC')
        els.push(
          <rect
            key={`c${i}`}
            x={x - 4}
            y={py(Math.max(open, close))}
            width={8}
            height={plot.h * Math.abs(close - open)}
            fill={close >= open ? C1 : C2}
          />,
        )
      else
        els.push(
          <line
            key={`c${i}`}
            x1={x}
            y1={py(close)}
            x2={x + 5}
            y2={py(close)}
            stroke={C1}
            strokeWidth={2}
          />,
        )
    })
  } else if (kind === 'surface3D' || kind === 'surfaceWireframe3D') {
    // a sheet seen from the front and above, in three value bands
    const sheets: Array<[string, string]> = [
      ['10,44 34,50 58,30 34,26', C1],
      ['34,50 60,54 84,40 58,30', C2],
      ['34,26 58,30 84,40 62,12', C3],
    ]
    sheets.forEach(([points, color], i) =>
      els.push(
        <polygon
          key={`sf${i}`}
          points={points}
          fill={kind === 'surface3D' ? color : 'none'}
          stroke={color}
          strokeWidth={kind === 'surface3D' ? 0.6 : 1.4}
        />,
      ),
    )
  } else if (kind === 'contour' || kind === 'contourWireframe') {
    const filled = kind === 'contour'
    const rings: Array<[number, number, number, number, string]> = [
      [W / 2, H / 2, 38, 24, C1],
      [W / 2 - 4, H / 2 + 1, 25, 15, C2],
      [W / 2 - 8, H / 2 + 2, 11, 7, C3],
    ]
    rings.forEach(([cx, cy, rx, ry, color], i) =>
      els.push(
        i === 0 ? (
          <rect
            key="ct0"
            x={plot.x}
            y={plot.y}
            width={plot.w}
            height={plot.h}
            fill={filled ? color : 'none'}
            stroke={color}
            strokeWidth={1.2}
          />
        ) : (
          <ellipse
            key={`ct${i}`}
            cx={cx}
            cy={cy}
            rx={rx}
            ry={ry}
            fill={filled ? color : 'none'}
            stroke={color}
            strokeWidth={1.4}
          />
        ),
      ),
    )
  } else if (kind === 'radar') {
    const cx = W / 2
    const cy = H / 2 + 1
    const R = H / 2 - 6
    const spoke = (i: number, r: number) => {
      const a = (-90 + i * 60) * (Math.PI / 180)
      return [cx + Math.cos(a) * r, cy + Math.sin(a) * r] as const
    }
    for (const r of [R, R * 0.55]) {
      const pts = Array.from({ length: 6 }, (_, i) => spoke(i, r).join(','))
      els.push(
        <polygon key={`w${r}`} points={pts.join(' ')} fill="none" stroke={GRID} strokeWidth={1} />,
      )
    }
    for (let i = 0; i < 6; i++) {
      const [x, y] = spoke(i, R)
      els.push(<line key={`sp${i}`} x1={cx} y1={cy} x2={x} y2={y} stroke={GRID} strokeWidth={1} />)
    }
    const data = [0.9, 0.6, 0.8, 0.55, 0.85, 0.65].map((v, i) => spoke(i, R * v).join(','))
    els.push(
      <polygon
        key="rd"
        points={data.join(' ')}
        fill={C1}
        fillOpacity={0.25}
        stroke={C1}
        strokeWidth={1.8}
      />,
    )
  } else if (kind === 'pie3D') {
    const cx = W / 2
    const cy = H / 2 - 3
    const rx = H / 2 - 8
    const ry = rx * 0.55
    const d = 7
    els.push(
      <path
        key="rim"
        d={`M ${cx - rx} ${cy} A ${rx} ${ry} 0 0 0 ${cx + rx} ${cy} v ${d} A ${rx} ${ry} 0 0 1 ${cx - rx} ${cy + d} Z`}
        fill="#2F5496"
      />,
    )
    els.push(<ellipse key="p1" cx={cx} cy={cy} rx={rx} ry={ry} fill={C1} />)
    const a = ((-90 + 120) * Math.PI) / 180
    els.push(
      <path
        key="p2"
        d={`M ${cx} ${cy} L ${cx} ${cy - ry} A ${rx} ${ry} 0 0 1 ${cx + Math.cos(a) * rx} ${cy + Math.sin(a) * ry} Z`}
        fill={C2}
      />,
    )
  } else {
    const cx = W / 2
    const cy = H / 2
    const r = H / 2 - 6
    els.push(<circle key="p1" cx={cx} cy={cy} r={r} fill={C1} />)
    const a = ((-90 + 120) * Math.PI) / 180
    els.push(
      <path
        key="p2"
        d={`M ${cx} ${cy} L ${cx} ${cy - r} A ${r} ${r} 0 0 1 ${cx + Math.cos(a) * r} ${cy + Math.sin(a) * r} Z`}
        fill={C2}
      />,
    )
    if (kind === 'doughnut')
      els.push(<circle key="ph" cx={cx} cy={cy} r={r * 0.5} fill="var(--surface, #fff)" />)
  }

  return (
    <svg width={width} height={(width * H) / W} viewBox={`0 0 ${W} ${H}`} aria-hidden>
      {els}
    </svg>
  )
}

interface Props {
  info: ChartStyleInfo | null | undefined
  /** Called only when the pick differs from the entry the chart already is */
  onConfirm: (kind: ChartKind) => void
  onClose: () => void
}

export function ChartTypeDialog({ info, onConfirm: confirm, onClose }: Props) {
  const { current, categories } = chartTypeChoice(info)
  const onConfirm = (kind: ChartKind) => (kind === current ? onClose() : confirm(kind))
  const { t } = useI18n()
  const { titleId, dialogProps } = useModalDialog(onClose)
  const [selected, setSelected] = useState(current)
  const body = useRef<HTMLDivElement>(null)
  const [shown, setShown] = useState(
    () =>
      categories.find((c) => c.groups.some((g) => g.kinds.some((k) => k.kind === current)))
        ?.title ?? categories[0]?.title,
  )

  return (
    <div className="modal-backdrop">
      <div className="modal dlg chart-type-dlg" {...dialogProps}>
        <h2 id={titleId}>{t('ribbonChangeChartType')}</h2>
        <div className="dlg-body chart-type-body" ref={body}>
          <div
            className="dlg-list chart-type-cats"
            role="tablist"
            aria-orientation="vertical"
            aria-labelledby={titleId}
          >
            {categories.map(({ title }) => (
              <button
                key={title}
                type="button"
                role="tab"
                aria-selected={shown === title}
                autoFocus={shown === title}
                className={shown === title ? 'active' : undefined}
                onClick={() => {
                  setShown(title)
                  if (body.current) body.current.scrollTop = 0
                }}
              >
                {t(title)}
              </button>
            ))}
          </div>
          <div className="chart-type-groups" role="tabpanel">
            {categories
              .find((c) => c.title === shown)
              ?.groups.map((group) => (
                <section key={group.title}>
                  <h3>{t(group.title)}</h3>
                  <div className="chart-type-grid">
                    {group.kinds.map((k) => (
                      <button
                        key={k.kind}
                        type="button"
                        aria-pressed={selected === k.kind}
                        className={`chart-type-card${selected === k.kind ? ' active' : ''}`}
                        onClick={() => setSelected(k.kind)}
                        onDoubleClick={() => onConfirm(k.kind)}
                      >
                        <ChartKindThumb kind={k.kind} />
                        <span>{t(k.label)}</span>
                      </button>
                    ))}
                  </div>
                </section>
              ))}
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('paneCancel')}</button>
          <button
            className="primary"
            disabled={!selected}
            onClick={() => selected && onConfirm(selected)}
          >
            {t('paneOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
