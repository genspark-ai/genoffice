import type { Point, Shape } from '../shared/board'
import type { Box } from './geometry'
import type { StringKey } from './i18n/strings-app'

interface Entry {
  label: StringKey
  width: number
  height: number
  color: string
  // its silhouette in the shapes panel, on a 48-unit square, where the drawn shape would not read
  icon?: string
}
export interface OutlineDef extends Entry {
  // the built-in object type this entry inserts, when it is not a library outline
  type?: 'rectangle' | 'ellipse' | 'diamond'
  path(w: number, h: number): string
  detail?(w: number, h: number): string
  // where connectors meet the shape; the box itself when absent
  outline?(w: number, h: number): Point[]
  text?(w: number, h: number): Box
  // its text is a name and the sections under it, parted by a line of dashes (sectionsOf)
  sections?: boolean
  // the text a new one is placed with
  sample?: string
}
export interface GlyphDef extends Entry {
  // drawn on a 48-unit square above the label: closed parts take the fill color, lines only the stroke
  glyph: { fill: string; lines?: string }
}
export type ShapeDef = OutlineDef | GlyphDef

export const GLYPH_GRID = 48
export const GLYPH_LABEL = 26

const n = (value: number) => +value.toFixed(2)
const poly = (points: Point[]) => `M${points.map((p) => `${n(p.x)} ${n(p.y)}`).join('L')}Z`
const arc = (cx: number, cy: number, rx: number, ry: number, from: number, to: number): Point[] =>
  Array.from({ length: 9 }, (_, i) => {
    const angle = ((from + ((to - from) * i) / 8) * Math.PI) / 180
    return { x: cx + rx * Math.cos(angle), y: cy + ry * Math.sin(angle) }
  })
const curve = (a: Point, c: Point, b: Point): Point[] =>
  [0.25, 0.5, 0.75].map((t) => ({
    x: (1 - t) * (1 - t) * a.x + 2 * t * (1 - t) * c.x + t * t * b.x,
    y: (1 - t) * (1 - t) * a.y + 2 * t * (1 - t) * c.y + t * t * b.y,
  }))
const inset = (w: number, h: number, x: number, y = 8): Box => ({
  x,
  y,
  width: Math.max(1, w - 2 * x),
  height: Math.max(1, h - 2 * y),
})
const polygon = (points: (w: number, h: number) => Point[]) => ({
  path: (w: number, h: number) => poly(points(w, h)),
  outline: points,
})

const flow = { width: 150, height: 100, color: '#ffffff' }
const symbol = { width: 96, height: 112, color: '#dbeafe' }

const block = { width: 150, height: 70, color: '#ffffff' }
const tall = { width: 70, height: 150, color: '#ffffff' }
const box = (w: number, h: number) => `M0 0H${n(w)}V${n(h)}H0Z`
// a block arrow pointing right in a box `w` by `h`, and where each of its points goes
const arrowHead = (w: number, h: number) => Math.min(w / 2, h * 0.6)
const blockArrow = (w: number, h: number): Point[] => {
  const a = arrowHead(w, h)
  return [
    { x: 0, y: h / 4 },
    { x: w - a, y: h / 4 },
    { x: w - a, y: 0 },
    { x: w, y: h / 2 },
    { x: w - a, y: h },
    { x: w - a, y: (3 * h) / 4 },
    { x: 0, y: (3 * h) / 4 },
  ]
}
export const header = (h: number) => Math.min(32, h / 3)
const titled = (w: number, h: number): Box => ({
  x: 6,
  y: 2,
  width: Math.max(1, w - 12),
  height: Math.max(1, header(h) - 4),
})

const wave = (h: number) => Math.min(h * 0.12, 12)
const lid = (h: number) => Math.min(h / 6, 16)
const dot = (x: number, y: number) => `M${x - 1} ${y}a1 1 0 1 0 2 0 1 1 0 0 0-2 0`
const gear = (() => {
  const at = (radius: number, degrees: number) => {
    const angle = (degrees * Math.PI) / 180
    return { x: 24 + radius * Math.cos(angle), y: 24 + radius * Math.sin(angle) }
  }
  const teeth = Array.from({ length: 8 }, (_, i) => i * 45).flatMap((a) => [
    at(14, a - 14),
    at(19.5, a - 8),
    at(19.5, a + 8),
    at(14, a + 14),
  ])
  return `${poly(teeth)}M24 17.5a6.5 6.5 0 1 0 0 13 6.5 6.5 0 0 0 0-13z`
})()

export const LIBRARY = {
  rectangle: {
    ...flow,
    label: 'toolRectangle',
    type: 'rectangle',
    path: (w, h) => `M0 0H${n(w)}V${n(h)}H0Z`,
  },
  rounded: {
    ...flow,
    label: 'shapeRounded',
    path: (w, h) => {
      const r = n(Math.min(16, w / 4, h / 4))
      return `M${r} 0H${n(w - r)}A${r} ${r} 0 0 1 ${n(w)} ${r}V${n(h - r)}A${r} ${r} 0 0 1 ${n(w - r)} ${n(h)}H${r}A${r} ${r} 0 0 1 0 ${n(h - r)}V${r}A${r} ${r} 0 0 1 ${r} 0Z`
    },
  },
  ellipse: {
    ...flow,
    label: 'toolEllipse',
    type: 'ellipse',
    path: (w, h) =>
      `M0 ${n(h / 2)}A${n(w / 2)} ${n(h / 2)} 0 1 1 ${n(w)} ${n(h / 2)}A${n(w / 2)} ${n(h / 2)} 0 1 1 0 ${n(h / 2)}Z`,
  },
  diamond: {
    ...flow,
    label: 'shapeDiamond',
    type: 'diamond',
    path: (w, h) => `M${n(w / 2)} 0L${n(w)} ${n(h / 2)}L${n(w / 2)} ${n(h)}L0 ${n(h / 2)}Z`,
  },
  triangle: {
    ...flow,
    height: 120,
    label: 'shapeTriangle',
    ...polygon((w, h) => [
      { x: w / 2, y: 0 },
      { x: w, y: h },
      { x: 0, y: h },
    ]),
    text: (w, h) => ({ x: w / 4, y: h / 2, width: w / 2, height: Math.max(1, h / 2 - 6) }),
  },
  process: {
    ...flow,
    label: 'shapeProcess',
    type: 'rectangle',
    path: (w, h) => `M0 0H${n(w)}V${n(h)}H0Z`,
  },
  decision: {
    ...flow,
    label: 'shapeDecision',
    type: 'diamond',
    path: (w, h) => `M${n(w / 2)} 0L${n(w)} ${n(h / 2)}L${n(w / 2)} ${n(h)}L0 ${n(h / 2)}Z`,
  },
  terminator: {
    ...flow,
    height: 64,
    label: 'shapeTerminator',
    path: (w, h) => {
      const r = n(Math.min(h, w) / 2)
      return `M${r} 0H${n(w - r)}A${r} ${n(h / 2)} 0 0 1 ${n(w - r)} ${n(h)}H${r}A${r} ${n(h / 2)} 0 0 1 ${r} 0Z`
    },
    outline: (w, h) => {
      const r = Math.min(h, w) / 2
      return [...arc(w - r, h / 2, r, h / 2, -90, 90), ...arc(r, h / 2, r, h / 2, 90, 270)]
    },
    text: (w, h) => inset(w, h, Math.min(h, w) / 4 + 6, 6),
  },
  data: {
    ...flow,
    label: 'shapeData',
    ...polygon((w, h) => {
      const s = Math.min(w / 4, h / 2)
      return [
        { x: s, y: 0 },
        { x: w, y: 0 },
        { x: w - s, y: h },
        { x: 0, y: h },
      ]
    }),
    text: (w, h) => inset(w, h, Math.min(w / 4, h / 2) + 2),
  },
  document: {
    ...flow,
    label: 'shapeDocument',
    path: (w, h) => {
      const a = wave(h)
      const b = n(h - a)
      return `M0 0H${n(w)}V${b}Q${n(w * 0.75)} ${n(h - 3 * a)} ${n(w / 2)} ${b}T0 ${b}Z`
    },
    outline: (w, h) => {
      const a = wave(h)
      const b = h - a
      const mid = { x: w / 2, y: b }
      return [
        { x: 0, y: 0 },
        { x: w, y: 0 },
        { x: w, y: b },
        ...curve({ x: w, y: b }, { x: w * 0.75, y: b - 2 * a }, mid),
        mid,
        ...curve(mid, { x: w / 4, y: b + 2 * a }, { x: 0, y: b }),
        { x: 0, y: b },
      ]
    },
    text: (w, h) => ({ x: 10, y: 6, width: Math.max(1, w - 20), height: h - 2 * wave(h) - 10 }),
  },
  predefined: {
    ...flow,
    label: 'shapePredefined',
    path: (w, h) => `M0 0H${n(w)}V${n(h)}H0Z`,
    detail: (w, h) => {
      const bar = n(Math.min(12, w / 8))
      return `M${bar} 0V${n(h)}M${n(w - bar)} 0V${n(h)}`
    },
    text: (w, h) => inset(w, h, Math.min(12, w / 8) + 6),
  },
  database: {
    ...flow,
    width: 120,
    height: 110,
    label: 'shapeDatabase',
    path: (w, h) => {
      const r = n(lid(h))
      return `M0 ${r}A${n(w / 2)} ${r} 0 0 1 ${n(w)} ${r}V${n(h - r)}A${n(w / 2)} ${r} 0 0 1 0 ${n(h - r)}Z`
    },
    detail: (w, h) => `M0 ${n(lid(h))}A${n(w / 2)} ${n(lid(h))} 0 0 0 ${n(w)} ${n(lid(h))}`,
    outline: (w, h) => [
      ...arc(w / 2, lid(h), w / 2, lid(h), 180, 360),
      ...arc(w / 2, h - lid(h), w / 2, lid(h), 0, 180),
    ],
    text: (w, h) => ({
      x: 8,
      y: 2 * lid(h) + 2,
      width: Math.max(1, w - 16),
      height: Math.max(1, h - 3 * lid(h) - 4),
    }),
  },
  manualInput: {
    ...flow,
    label: 'shapeManualInput',
    ...polygon((w, h) => [
      { x: 0, y: Math.min(h * 0.3, 28) },
      { x: w, y: 0 },
      { x: w, y: h },
      { x: 0, y: h },
    ]),
    text: (w, h) => {
      const top = Math.min(h * 0.3, 28)
      return { x: 10, y: top, width: Math.max(1, w - 20), height: Math.max(1, h - top - 6) }
    },
  },
  preparation: {
    ...flow,
    label: 'shapePreparation',
    ...polygon((w, h) => {
      const c = Math.min(w / 5, h / 2)
      return [
        { x: c, y: 0 },
        { x: w - c, y: 0 },
        { x: w, y: h / 2 },
        { x: w - c, y: h },
        { x: c, y: h },
        { x: 0, y: h / 2 },
      ]
    }),
    text: (w, h) => inset(w, h, Math.min(w / 5, h / 2) * 0.7 + 4),
  },
  connector: {
    ...flow,
    width: 64,
    height: 64,
    label: 'shapeConnector',
    type: 'ellipse',
    path: (w, h) =>
      `M0 ${n(h / 2)}A${n(w / 2)} ${n(h / 2)} 0 1 1 ${n(w)} ${n(h / 2)}A${n(w / 2)} ${n(h / 2)} 0 1 1 0 ${n(h / 2)}Z`,
  },
  offPage: {
    ...flow,
    width: 100,
    height: 100,
    label: 'shapeOffPage',
    ...polygon((w, h) => {
      const c = Math.min(h * 0.35, w / 2)
      return [
        { x: 0, y: 0 },
        { x: w, y: 0 },
        { x: w, y: h - c },
        { x: w / 2, y: h },
        { x: 0, y: h - c },
      ]
    }),
    text: (w, h) => ({
      x: 8,
      y: 6,
      width: Math.max(1, w - 16),
      height: Math.max(1, h - Math.min(h * 0.35, w / 2) - 6),
    }),
  },
  delay: {
    ...flow,
    label: 'shapeDelay',
    path: (w, h) => {
      const r = n(Math.min(w, h) / 2)
      return `M0 0H${n(w - r)}A${r} ${n(h / 2)} 0 0 1 ${n(w - r)} ${n(h)}H0Z`
    },
    outline: (w, h) => {
      const r = Math.min(w, h) / 2
      return [{ x: 0, y: 0 }, ...arc(w - r, h / 2, r, h / 2, -90, 90), { x: 0, y: h }]
    },
    text: (w, h) => ({
      x: 10,
      y: 8,
      width: Math.max(1, w - 14 - Math.min(w, h) / 4),
      height: Math.max(1, h - 16),
    }),
  },
  display: {
    ...flow,
    label: 'shapeDisplay',
    path: (w, h) => {
      const c = n(Math.min(w / 5, h / 2))
      return `M${c} 0H${n(w - c)}A${c} ${n(h / 2)} 0 0 1 ${n(w - c)} ${n(h)}H${c}L0 ${n(h / 2)}Z`
    },
    outline: (w, h) => {
      const c = Math.min(w / 5, h / 2)
      return [
        { x: c, y: 0 },
        ...arc(w - c, h / 2, c, h / 2, -90, 90),
        { x: c, y: h },
        { x: 0, y: h / 2 },
      ]
    },
    text: (w, h) => inset(w, h, Math.min(w / 5, h / 2) * 0.7 + 4),
  },
  hexagon: {
    ...flow,
    label: 'shapeHexagon',
    ...polygon((w, h) => {
      const c = Math.min(w / 4, h / 2)
      return [
        { x: c, y: 0 },
        { x: w - c, y: 0 },
        { x: w, y: h / 2 },
        { x: w - c, y: h },
        { x: c, y: h },
        { x: 0, y: h / 2 },
      ]
    }),
    text: (w, h) => inset(w, h, Math.min(w / 4, h / 2) * 0.7 + 4),
  },
  trapezoid: {
    ...flow,
    label: 'shapeTrapezoid',
    ...polygon((w, h) => {
      const s = Math.min(w / 5, h / 2)
      return [
        { x: s, y: 0 },
        { x: w - s, y: 0 },
        { x: w, y: h },
        { x: 0, y: h },
      ]
    }),
    text: (w, h) => inset(w, h, Math.min(w / 5, h / 2) + 2),
  },
  pentagon: {
    ...flow,
    width: 120,
    height: 110,
    label: 'shapePentagon',
    ...polygon((w, h) => [
      { x: w / 2, y: 0 },
      { x: w, y: h * 0.38 },
      { x: w * 0.81, y: h },
      { x: w * 0.19, y: h },
      { x: 0, y: h * 0.38 },
    ]),
    text: (w, h) => ({ x: w * 0.2, y: h * 0.32, width: w * 0.6, height: h * 0.6 }),
  },
  star: {
    ...flow,
    width: 120,
    height: 120,
    label: 'shapeStar',
    ...polygon((w, h) =>
      Array.from({ length: 10 }, (_, i) => {
        const angle = ((i * 36 - 90) * Math.PI) / 180
        const reach = i % 2 ? 0.4 : 1
        return {
          x: (w / 2) * (1 + reach * Math.cos(angle)),
          y: (h / 2) * (1 + reach * Math.sin(angle)),
        }
      }),
    ),
    text: (w, h) => ({ x: w * 0.25, y: h * 0.32, width: w * 0.5, height: h * 0.36 }),
  },
  cross: {
    ...flow,
    width: 100,
    height: 100,
    label: 'shapeCross',
    ...polygon((w, h) => [
      { x: w / 3, y: 0 },
      { x: (2 * w) / 3, y: 0 },
      { x: (2 * w) / 3, y: h / 3 },
      { x: w, y: h / 3 },
      { x: w, y: (2 * h) / 3 },
      { x: (2 * w) / 3, y: (2 * h) / 3 },
      { x: (2 * w) / 3, y: h },
      { x: w / 3, y: h },
      { x: w / 3, y: (2 * h) / 3 },
      { x: 0, y: (2 * h) / 3 },
      { x: 0, y: h / 3 },
      { x: w / 3, y: h / 3 },
    ]),
    text: (w, h) => ({ x: 6, y: h / 3, width: Math.max(1, w - 12), height: h / 3 }),
  },
  cube: {
    ...flow,
    width: 120,
    label: 'shapeCube',
    ...polygon((w, h) => {
      const d = Math.min(w, h) * 0.2
      return [
        { x: d, y: 0 },
        { x: w, y: 0 },
        { x: w, y: h - d },
        { x: w - d, y: h },
        { x: 0, y: h },
        { x: 0, y: d },
      ]
    }),
    detail: (w, h) => {
      const d = n(Math.min(w, h) * 0.2)
      return `M0 ${d}H${n(w - d)}V${n(h)}M${n(w - d)} ${d}L${n(w)} 0`
    },
    text: (w, h) => {
      const d = Math.min(w, h) * 0.2
      return { x: 6, y: d + 4, width: Math.max(1, w - d - 12), height: Math.max(1, h - d - 8) }
    },
  },
  callout: {
    ...flow,
    label: 'shapeCallout',
    ...polygon((w, h) => {
      const b = h - Math.min(h * 0.25, 24)
      return [
        { x: 0, y: 0 },
        { x: w, y: 0 },
        { x: w, y: b },
        { x: w * 0.45, y: b },
        { x: w * 0.25, y: h },
        { x: w * 0.28, y: b },
        { x: 0, y: b },
      ]
    }),
    text: (w, h) => ({
      x: 8,
      y: 6,
      width: Math.max(1, w - 16),
      height: Math.max(1, h - Math.min(h * 0.25, 24) - 12),
    }),
  },
  annotation: {
    ...flow,
    width: 120,
    label: 'shapeAnnotation',
    ...polygon((w, h) => {
      const f = Math.min(w, h) * 0.25
      return [
        { x: 0, y: 0 },
        { x: w - f, y: 0 },
        { x: w, y: f },
        { x: w, y: h },
        { x: 0, y: h },
      ]
    }),
    detail: (w, h) => {
      const f = n(Math.min(w, h) * 0.25)
      return `M${n(w - f)} 0V${f}H${n(w)}`
    },
    text: (w, h) => inset(w, h, 8, Math.min(w, h) * 0.25 * 0.5 + 4),
  },
  folder: {
    ...flow,
    label: 'shapeFolder',
    ...polygon((w, h) => {
      const t = Math.min(h * 0.2, 18)
      const tab = Math.min(w * 0.4, 70)
      return [
        { x: 0, y: 0 },
        { x: tab - Math.min(6, tab / 4), y: 0 },
        { x: tab, y: t },
        { x: w, y: t },
        { x: w, y: h },
        { x: 0, y: h },
      ]
    }),
    detail: (w, h) => `M0 ${n(Math.min(h * 0.2, 18))}H${n(Math.min(w * 0.4, 70))}`,
    text: (w, h) => {
      const t = Math.min(h * 0.2, 18)
      return { x: 8, y: t + 4, width: Math.max(1, w - 16), height: Math.max(1, h - t - 8) }
    },
  },
  step: {
    ...block,
    label: 'shapeStep',
    ...polygon((w, h) => {
      const c = Math.min(w / 4, h / 2)
      return [
        { x: 0, y: 0 },
        { x: w - c, y: 0 },
        { x: w, y: h / 2 },
        { x: w - c, y: h },
        { x: 0, y: h },
        { x: c, y: h / 2 },
      ]
    }),
    text: (w, h) => inset(w, h, Math.min(w / 4, h / 2) + 2, 6),
  },
  arrowRight: {
    ...block,
    label: 'shapeArrowRight',
    ...polygon(blockArrow),
    text: (w, h) => ({
      x: 6,
      y: h / 4 + 2,
      width: Math.max(1, w - arrowHead(w, h) / 2 - 12),
      height: Math.max(1, h / 2 - 4),
    }),
  },
  arrowLeft: {
    ...block,
    label: 'shapeArrowLeft',
    ...polygon((w, h) => blockArrow(w, h).map((p) => ({ x: w - p.x, y: p.y }))),
    text: (w, h) => ({
      x: arrowHead(w, h) / 2 + 6,
      y: h / 4 + 2,
      width: Math.max(1, w - arrowHead(w, h) / 2 - 12),
      height: Math.max(1, h / 2 - 4),
    }),
  },
  arrowUp: {
    ...tall,
    label: 'shapeArrowUp',
    ...polygon((w, h) => blockArrow(h, w).map((p) => ({ x: p.y, y: h - p.x }))),
    text: (w, h) => ({
      x: w / 4 + 2,
      y: arrowHead(h, w) / 2 + 6,
      width: Math.max(1, w / 2 - 4),
      height: Math.max(1, h - arrowHead(h, w) / 2 - 12),
    }),
  },
  arrowDown: {
    ...tall,
    label: 'shapeArrowDown',
    ...polygon((w, h) => blockArrow(h, w).map((p) => ({ x: p.y, y: p.x }))),
    text: (w, h) => ({
      x: w / 4 + 2,
      y: 6,
      width: Math.max(1, w / 2 - 4),
      height: Math.max(1, h - arrowHead(h, w) / 2 - 12),
    }),
  },
  arrowDouble: {
    ...block,
    label: 'shapeArrowDouble',
    ...polygon((w, h) => {
      const a = Math.min(w / 3, h * 0.6)
      return [
        { x: 0, y: h / 2 },
        { x: a, y: 0 },
        { x: a, y: h / 4 },
        { x: w - a, y: h / 4 },
        { x: w - a, y: 0 },
        { x: w, y: h / 2 },
        { x: w - a, y: h },
        { x: w - a, y: (3 * h) / 4 },
        { x: a, y: (3 * h) / 4 },
        { x: a, y: h },
      ]
    }),
    text: (w, h) => {
      const a = Math.min(w / 3, h * 0.6)
      return {
        x: a / 2 + 4,
        y: h / 4 + 2,
        width: Math.max(1, w - a - 8),
        height: Math.max(1, h / 2 - 4),
      }
    },
  },
  umlActor: {
    ...symbol,
    color: '#ffffff',
    label: 'shapeUmlActor',
    icon: 'M24 4a6.5 6.5 0 1 0 0 13 6.5 6.5 0 0 0 0-13zM22 17h4v5h10v4H26v6l9 10-3.2 2.6L24 35.5l-7.8 9.1L13 42l9-10v-6H12v-4h10z',
    glyph: {
      fill: 'M24 5a6 6 0 1 0 0 12 6 6 0 0 0 0-12z',
      lines: 'M24 17v15M12 23h24M24 32l-9 11M24 32l9 11',
    },
  },
  umlClass: {
    ...flow,
    width: 160,
    height: 120,
    label: 'shapeClass',
    sections: true,
    sample: 'Class\n---\n+ field: type\n---\n+ method(): type',
    path: box,
    detail: (w, h) => {
      const a = header(h)
      return `M0 ${n(a)}H${n(w)}M0 ${n(a + (h - a) / 2)}H${n(w)}`
    },
    text: titled,
  },
  entity: {
    ...flow,
    width: 160,
    height: 120,
    label: 'shapeEntity',
    sections: true,
    sample: 'Table\n---\nid\nname',
    path: box,
    detail: (w, h) => `M0 ${n(header(h))}H${n(w)}`,
    text: titled,
  },
  lifeline: {
    ...flow,
    width: 110,
    height: 260,
    label: 'shapeLifeline',
    icon: 'M10 5h28v12H10zM22.5 20h3v6h-3zM22.5 29h3v6h-3zM22.5 38h3v6h-3z',
    path: (w, h) => `M0 0H${n(w)}V${n(Math.min(40, h / 3))}H0Z`,
    // the line under the head, in dashes
    detail: (w, h) => {
      const from = Math.min(40, h / 3)
      const count = Math.min(400, Math.max(1, Math.floor((h - from) / 14)))
      return Array.from({ length: count }, (_, i) => {
        const top = from + i * 14
        return `M${n(w / 2)} ${n(top)}V${n(Math.min(top + 8, h))}`
      }).join('')
    },
    text: (w, h) => ({
      x: 4,
      y: 2,
      width: Math.max(1, w - 8),
      height: Math.max(1, Math.min(40, h / 3) - 4),
    }),
  },
  component: {
    ...flow,
    label: 'shapeComponent',
    path: (w, h) => {
      const t = n(Math.min(12, w / 8))
      return `M${t} 0H${n(w)}V${n(h)}H${t}Z`
    },
    detail: (w, h) => {
      const t = Math.min(12, w / 8)
      const tab = (y: number) => `M0 ${n(y)}H${n(2 * t)}V${n(y + h * 0.16)}H0Z`
      return tab(h * 0.2) + tab(h * 0.64)
    },
    text: (w, h) => inset(w, h, Math.min(12, w / 8) * 2 + 6),
  },
  startState: {
    width: 40,
    height: 40,
    color: '#1f2937',
    label: 'shapeStartState',
    path: (w, h) =>
      `M0 ${n(h / 2)}A${n(w / 2)} ${n(h / 2)} 0 1 1 ${n(w)} ${n(h / 2)}A${n(w / 2)} ${n(h / 2)} 0 1 1 0 ${n(h / 2)}Z`,
    outline: (w, h) => arc(w / 2, h / 2, w / 2, h / 2, 0, 320),
  },
  cloud: {
    ...symbol,
    label: 'shapeCloud',
    glyph: { fill: 'M14 38a9 9 0 0 1-1.5-17.9A12 12 0 0 1 35.6 17 10.6 10.6 0 0 1 35 38z' },
  },
  server: {
    ...symbol,
    label: 'shapeServer',
    glyph: {
      fill: 'M10 6h28v36H10z',
      lines: `M10 18h28M10 30h28${dot(15.5, 12)}${dot(15.5, 24)}${dot(15.5, 36)}M23 12h10M23 24h10M23 36h10`,
    },
  },
  user: {
    ...symbol,
    label: 'shapeUser',
    glyph: { fill: 'M24 6a8 8 0 1 0 0 16 8 8 0 0 0 0-16zM8 42c0-9 7-15 16-15s16 6 16 15z' },
  },
  laptop: {
    ...symbol,
    label: 'shapeLaptop',
    glyph: { fill: 'M10 10h28v21H10zM4 35h40l-3 5H7z' },
  },
  desktop: {
    ...symbol,
    label: 'shapeDesktop',
    glyph: { fill: 'M6 8h36v24H6z', lines: 'M24 32v8M15 40h18' },
  },
  mobile: {
    ...symbol,
    label: 'shapeMobile',
    glyph: {
      fill: 'M16 4h16a3 3 0 0 1 3 3v34a3 3 0 0 1-3 3H16a3 3 0 0 1-3-3V7a3 3 0 0 1 3-3z',
      lines: 'M21 38.5h6',
    },
  },
  router: {
    ...symbol,
    label: 'shapeRouter',
    glyph: {
      fill: 'M6 26h36v13H6z',
      lines: `M14 26V13M34 26V13${dot(13, 32.5)}${dot(19, 32.5)}${dot(25, 32.5)}M32 32.5h5`,
    },
  },
  switch: {
    ...symbol,
    label: 'shapeSwitch',
    glyph: {
      fill: 'M5 13h38v22H5z',
      lines: 'M12 20h13m-4-3.5 4 3.5-4 3.5M36 28H23m4-3.5-4 3.5 4 3.5',
    },
  },
  firewall: {
    ...symbol,
    label: 'shapeFirewall',
    glyph: {
      fill: 'M6 9h36v30H6z',
      lines: 'M6 19h36M6 29h36M24 9v10M15 19v10M33 19v10M24 29v10',
    },
  },
  globe: {
    ...symbol,
    label: 'shapeGlobe',
    glyph: {
      fill: 'M24 5a19 19 0 1 0 0 38 19 19 0 0 0 0-38z',
      lines: 'M5 24h38M24 5c-6 5-9 11.5-9 19s3 14 9 19M24 5c6 5 9 11.5 9 19s-3 14-9 19',
    },
  },
  storage: {
    ...symbol,
    label: 'shapeStorage',
    glyph: { fill: 'M12 10h24l7 16v12H5V26z', lines: `M5 26h38${dot(36, 32)}${dot(30, 32)}` },
  },
  queue: {
    ...symbol,
    label: 'shapeQueue',
    glyph: {
      fill: 'M3 16h32v16H3z',
      lines: 'M11 16v16M19 16v16M27 16v16M35 24h10m-3.5-3.5L45 24l-3.5 3.5',
    },
  },
  file: {
    ...symbol,
    label: 'shapeFile',
    glyph: { fill: 'M11 5h17l9 9v29H11z', lines: 'M28 5v9h9M17 24h14M17 30.5h14M17 37h8' },
  },
  lock: {
    ...symbol,
    label: 'shapeLock',
    glyph: { fill: 'M10 21h28v21H10z', lines: 'M16 21v-6a8 8 0 0 1 16 0v6M24 29v5' },
  },
  gear: { ...symbol, label: 'shapeGear', glyph: { fill: gear } },
} satisfies Record<string, ShapeDef>

export type ShapeName = keyof typeof LIBRARY

export const SHAPE_SECTIONS: { label: StringKey; shapes: ShapeName[] }[] = [
  {
    label: 'shapesBasic',
    shapes: [
      'rectangle',
      'rounded',
      'ellipse',
      'diamond',
      'triangle',
      'hexagon',
      'trapezoid',
      'pentagon',
      'star',
      'cross',
      'cube',
      'callout',
      'annotation',
      'folder',
    ],
  },
  {
    label: 'shapesArrows',
    shapes: ['arrowRight', 'arrowLeft', 'arrowUp', 'arrowDown', 'arrowDouble', 'step'],
  },
  {
    label: 'shapesFlowchart',
    shapes: [
      'process',
      'decision',
      'terminator',
      'data',
      'document',
      'predefined',
      'database',
      'manualInput',
      'preparation',
      'connector',
      'offPage',
      'delay',
      'display',
    ],
  },
  {
    label: 'shapesUml',
    shapes: ['umlActor', 'umlClass', 'entity', 'lifeline', 'component', 'folder', 'startState'],
  },
  {
    label: 'shapesNetwork',
    shapes: [
      'cloud',
      'server',
      'database',
      'user',
      'laptop',
      'desktop',
      'mobile',
      'router',
      'switch',
      'firewall',
      'globe',
      'storage',
      'queue',
      'file',
      'lock',
      'gear',
    ],
  },
]

export function libraryEntry(name: string | undefined): ShapeDef | undefined {
  return name !== undefined && Object.hasOwn(LIBRARY, name)
    ? (LIBRARY as Record<string, ShapeDef>)[name]
    : undefined
}

/** The library entry a rectangle is drawn as; none for a plain rectangle or an unknown name. */
export function shapeDef(shape: Shape): ShapeDef | undefined {
  if (shape.type !== 'rectangle') return
  const def = libraryEntry(shape.shape)
  return def && !('type' in def && def.type) ? def : undefined
}

export function glyphBox(width: number, height: number) {
  const room = Math.max(1, height - GLYPH_LABEL)
  const side = Math.min(width, room)
  return { x: (width - side) / 2, y: (room - side) / 2, scale: side / GLYPH_GRID }
}

/** The entry as it is placed from the shapes panel: with the text that shows what it holds. */
export function placedShape(name: ShapeName, id: string, box: Box): Shape {
  const def: ShapeDef = LIBRARY[name]
  const shape = libraryShape(name, id, box)
  return 'sample' in def && def.sample && 'text' in shape ? { ...shape, text: def.sample } : shape
}

export function libraryShape(name: ShapeName, id: string, box: Box): Shape {
  const def: ShapeDef = LIBRARY[name]
  const type = 'type' in def && def.type ? def.type : undefined
  return type && type !== 'rectangle'
    ? { ...box, id, type, color: def.color, text: '' }
    : {
        ...box,
        id,
        type: 'rectangle',
        color: def.color,
        text: '',
        ...(type ? {} : { shape: name }),
      }
}
