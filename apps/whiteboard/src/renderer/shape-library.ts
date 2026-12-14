import type { Point, Shape } from '../shared/board'
import type { Box } from './geometry'
import type { StringKey } from './i18n/strings-app'

interface Entry {
  label: StringKey
  width: number
  height: number
  color: string
}
export interface OutlineDef extends Entry {
  // the built-in object type this entry inserts, when it is not a library outline
  type?: 'rectangle' | 'ellipse' | 'diamond'
  path(w: number, h: number): string
  detail?(w: number, h: number): string
  // where connectors meet the shape; the box itself when absent
  outline?(w: number, h: number): Point[]
  text?(w: number, h: number): Box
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
  { label: 'shapesBasic', shapes: ['rectangle', 'rounded', 'ellipse', 'diamond', 'triangle'] },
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
