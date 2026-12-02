/**
 * SmartArt preset layout math, split from smartart.ts so the renderer can import
 * it for gallery previews without pulling in the archive/XML machinery (Node-only deps).
 */
import type { EmuRect } from './types'

export type SmartArtLayout =
  'list' | 'process' | 'cycle' | 'hierarchy' | 'pyramid' | 'matrix' | 'venn'

/** The layouts that are only ever a real diagram: no group of shapes is built for them */
export const DIAGRAM_ONLY_LAYOUTS = [
  'verticalBlockList',
  'horizontalBulletList',
  'verticalChevronList',
  'chevronList',
  'continuousBlockProcess',
  'pyramidList',
  'basicTimeline',
  'targetList',
  'basicTarget',
  'hierarchyList',
  'radialList',
  'verticalPictureAccentList',
  'continuousPictureList',
  'bendingPictureAccentList',
] as const
export type DiagramOnlyLayout = (typeof DIAGRAM_ONLY_LAYOUTS)[number]

/** Every layout a diagram can be asked for in */
export type SmartArtChoice = SmartArtLayout | DiagramOnlyLayout

export const isDiagramOnlyLayout = (layout: unknown): layout is DiagramOnlyLayout =>
  (DIAGRAM_ONLY_LAYOUTS as readonly unknown[]).includes(layout)

/**
 * The layouts that exist as a real diagram (a graphic frame with its own
 * parts) and the diagram layout each one is.
 */
export const REAL_DIAGRAM_LAYOUTS = {
  list: 'verticalBulletList',
  process: 'basicProcess',
  cycle: 'basicCycle',
  matrix: 'basicMatrix',
  venn: 'basicVenn',
  pyramid: 'basicPyramid',
  verticalBlockList: 'verticalBlockList',
  horizontalBulletList: 'horizontalBulletList',
  verticalChevronList: 'verticalChevronList',
  chevronList: 'chevronList',
  continuousBlockProcess: 'continuousBlockProcess',
  pyramidList: 'pyramidList',
  hierarchy: 'organizationChart',
  basicTimeline: 'basicTimeline',
  targetList: 'targetList',
  basicTarget: 'basicTarget',
  hierarchyList: 'hierarchyList',
  radialList: 'radialList',
  verticalPictureAccentList: 'verticalPictureAccentList',
  continuousPictureList: 'continuousPictureList',
  bendingPictureAccentList: 'bendingPictureAccentList',
} as const satisfies Partial<Record<SmartArtChoice, string>>

/** PowerPoint default theme accent series (colors picked in order) */
export const SMARTART_PALETTE = [
  '4472C4',
  'ED7D31',
  'A5A5A5',
  'FFC000',
  '5B9BD5',
  '70AD47',
  '264478',
  '9E480E',
]

/** A node with nested items; a plain string is a node without children. */
export interface SmartArtNode {
  text: string
  children?: SmartArtNode[]
}
export type SmartArtItem = string | SmartArtNode

export interface SmartArtChildShape {
  prst: string
  box: EmuRect
  text?: string
  /** Nested items shown as bullets under the node text (level 1 = direct child) */
  bullets?: Array<{ text: string; level: number }>
  color: string
  fontSize?: number
  /** Fill opacity 0..1 (venn overlaps); omitted = opaque */
  alpha?: number
}

/** Generate child shapes per layout (child coordinate space = the group's own resolution-independent coords, in EMU). */
export function layoutShapes(
  layout: SmartArtLayout,
  items: SmartArtItem[],
  cx: number,
  cy: number,
): SmartArtChildShape[] {
  const color = (i: number) => SMARTART_PALETTE[i % SMARTART_PALETTE.length]!
  if (layout === 'hierarchy' && items.some((it) => typeof it !== 'string')) {
    return layoutTree(items.map(toNode), cx, cy, color)
  }
  const n = Math.max(items.length, 1)
  const texts = items.map((it) => (typeof it === 'string' ? it : it.text))
  const out: SmartArtChildShape[] = []

  if (layout === 'list') {
    const gap = Math.round(cy * 0.04)
    const h = Math.round((cy - gap * (n - 1)) / n)
    texts.forEach((t, i) => {
      out.push({
        prst: 'roundRect',
        box: { x: 0, y: i * (h + gap), cx, cy: h },
        text: t,
        color: color(i),
      })
    })
  } else if (layout === 'process') {
    // Horizontal chevron flow: adjacent arrows overlap by 1/4 to interlock
    const overlap = 0.25
    const w = Math.round(cx / (n - (n - 1) * overlap))
    const h = Math.round(cy * 0.6)
    const y = Math.round((cy - h) / 2)
    texts.forEach((t, i) => {
      out.push({
        prst: i === 0 ? 'homePlate' : 'chevron',
        box: { x: Math.round(i * w * (1 - overlap)), y, cx: w, cy: h },
        text: t,
        color: color(i),
        fontSize: 12,
      })
    })
  } else if (layout === 'cycle') {
    // n ellipses distributed around a circle
    // past eight, neighbours on the ring would cover each other: size the nodes to the gap between them
    const k = 0.9 * Math.sin(Math.PI / n)
    const fit = n > 8 ? k / (1 + k) : 1
    const nodeW = Math.round(cx * Math.min(0.3, fit))
    const nodeH = Math.round(cy * Math.min(0.26, fit))
    const rx = (cx - nodeW) / 2
    const ry = (cy - nodeH) / 2
    texts.forEach((t, i) => {
      const ang = -Math.PI / 2 + (i * 2 * Math.PI) / n
      out.push({
        prst: 'ellipse',
        box: {
          x: Math.round(cx / 2 - nodeW / 2 + Math.cos(ang) * rx),
          y: Math.round(cy / 2 - nodeH / 2 + Math.sin(ang) * ry),
          cx: nodeW,
          cy: nodeH,
        },
        text: t,
        color: color(i),
        fontSize: 12,
      })
    })
  } else if (layout === 'pyramid') {
    // Stacked slices: triangle apex, trapezoid layers widening toward the base
    const h = Math.round(cy / n)
    texts.forEach((t, i) => {
      const w = Math.round((cx * (i + 1)) / n)
      out.push({
        prst: i === 0 ? 'triangle' : 'trapezoid',
        box: { x: Math.round((cx - w) / 2), y: i * h, cx: w, cy: h },
        text: t,
        color: color(i),
        fontSize: 12,
      })
    })
  } else if (layout === 'matrix') {
    // 2-column quadrant grid
    const gap = Math.round(Math.min(cx, cy) * 0.03)
    const rows = Math.ceil(n / 2)
    const w = Math.round((cx - gap) / 2)
    const h = Math.round((cy - gap * (rows - 1)) / rows)
    texts.forEach((t, i) => {
      out.push({
        prst: 'roundRect',
        box: { x: (i % 2) * (w + gap), y: Math.floor(i / 2) * (h + gap), cx: w, cy: h },
        text: t,
        color: color(i),
        fontSize: 12,
      })
    })
  } else if (layout === 'venn') {
    // Translucent circles overlapping around the center
    const m = n
    const s = Math.min(cx, cy)
    const k = 1.15 * Math.sin(Math.PI / m)
    const d = Math.round(m <= 4 ? s * 0.6 : Math.max((s * 2.4) / m, (k * s) / (1 + k)))
    const ringR = Math.round(m <= 4 ? s * 0.2 : (s - d) / 2)
    const start = m === 2 ? 0 : -Math.PI / 2
    texts.forEach((t, i) => {
      const ang = start + (i * 2 * Math.PI) / m
      out.push({
        prst: 'ellipse',
        box: {
          x: Math.round(cx / 2 - d / 2 + Math.cos(ang) * ringR),
          y: Math.round(cy / 2 - d / 2 + Math.sin(ang) * ringR),
          cx: d,
          cy: d,
        },
        text: t,
        color: color(i),
        fontSize: 12,
        alpha: 0.55,
      })
    })
  } else {
    // hierarchy: first item centered on top, the rest in the bottom row
    const top = texts[0]!
    const rest = texts.slice(1)
    const h = Math.round(cy * 0.32)
    const topW = Math.round(cx * 0.36)
    out.push({
      prst: 'roundRect',
      box: { x: Math.round((cx - topW) / 2), y: 0, cx: topW, cy: h },
      text: top,
      color: color(0),
    })
    if (rest.length) {
      const gap = Math.round(cx * 0.03)
      const w = Math.round((cx - gap * (rest.length - 1)) / rest.length)
      rest.forEach((t, i) => {
        // Vertical connector from top node to child (thin rect, avoids connector semantics)
        const nodeX = i * (w + gap)
        out.push({
          prst: 'rect',
          box: {
            x: Math.round(nodeX + w / 2 - cx * 0.002),
            y: h,
            cx: Math.max(Math.round(cx * 0.004), 9525),
            cy: Math.round(cy * 0.18),
          },
          color: 'A5A5A5',
        })
        out.push({
          prst: 'roundRect',
          box: { x: nodeX, y: Math.round(cy * 0.5), cx: w, cy: Math.round(cy * 0.5) },
          text: t,
          color: color(i + 1),
          fontSize: 12,
        })
      })
    }
  }
  // Past eight nodes the boxes get small: scale the type down with them
  const shrink = n > 8 ? 8 / n : 1
  let node = 0
  for (const shape of out) {
    if (shape.text === undefined) continue
    const item = items[node++]
    if (shrink < 1) shape.fontSize = Math.max(8, Math.round((shape.fontSize ?? 14) * shrink))
    if (item && typeof item !== 'string') {
      const bullets = flattenChildren(item.children, 1)
      if (bullets.length) shape.bullets = bullets
    }
  }
  return out
}

const toNode = (it: SmartArtItem): SmartArtNode => (typeof it === 'string' ? { text: it } : it)

function flattenChildren(
  children: SmartArtNode[] | undefined,
  level: number,
): Array<{ text: string; level: number }> {
  return (children ?? []).flatMap((c) => [
    { text: c.text, level },
    ...flattenChildren(c.children, level + 1),
  ])
}

const leafCount = (node: SmartArtNode): number =>
  node.children?.length ? node.children.reduce((sum, c) => sum + leafCount(c), 0) : 1
const treeDepth = (nodes: SmartArtNode[]): number =>
  nodes.reduce((d, node) => Math.max(d, 1 + treeDepth(node.children ?? [])), 0)

/** Org-chart tree: one row per level, each node centered over its leaves, elbow connectors from thin rects. */
function layoutTree(
  roots: SmartArtNode[],
  cx: number,
  cy: number,
  color: (i: number) => string,
): SmartArtChildShape[] {
  const leaves = roots.reduce((sum, r) => sum + leafCount(r), 0)
  const depth = treeDepth(roots)
  if (!leaves) return []
  const gap = Math.round(Math.min(cx * 0.03, cx / (leaves * 4)))
  const unit = (cx - gap * (leaves - 1)) / leaves
  const rowGapRatio = 0.45
  const rowH = Math.round(
    depth === 1 ? Math.min(cy, unit * 0.6) : cy / (depth + (depth - 1) * rowGapRatio),
  )
  const rowGap = depth === 1 ? 0 : Math.round(rowH * rowGapRatio)
  const top = depth === 1 ? Math.round((cy - rowH) / 2) : 0
  const line = Math.max(Math.round(cx * 0.004), 9525)
  const fontSize = Math.max(8, Math.min(14, Math.round((14 * 4) / Math.max(leaves, 4))))
  const lines: SmartArtChildShape[] = []
  const nodes: SmartArtChildShape[] = []
  const bar = (x: number, y: number, w: number, h: number) =>
    lines.push({
      prst: 'rect',
      box: { x: Math.round(x), y: Math.round(y), cx: w, cy: h },
      color: 'A5A5A5',
    })

  // Returns the node's center x
  const place = (node: SmartArtNode, level: number, left: number): number => {
    const span = leafCount(node) * (unit + gap) - gap
    const center = left + span / 2
    const y = top + level * (rowH + rowGap)
    nodes.push({
      prst: 'roundRect',
      box: { x: Math.round(center - unit / 2), y, cx: Math.round(unit), cy: rowH },
      text: node.text,
      color: color(level),
      fontSize,
    })
    const kids = node.children ?? []
    if (kids.length) {
      const midY = y + rowH + Math.round(rowGap / 2)
      let childLeft = left
      const centers = kids.map((kid) => {
        const c = place(kid, level + 1, childLeft)
        childLeft += leafCount(kid) * (unit + gap)
        return c
      })
      bar(center - line / 2, y + rowH, line, midY - (y + rowH))
      const first = centers[0]!
      const last = centers[centers.length - 1]!
      if (last > first)
        bar(first - line / 2, midY - line / 2, Math.round(last - first) + line, line)
      for (const c of centers) bar(c - line / 2, midY, line, y + rowH + rowGap - midY)
    }
    return center
  }
  let left = 0
  for (const root of roots) {
    place(root, 0, left)
    left += leafCount(root) * (unit + gap)
  }
  return [...lines, ...nodes]
}
