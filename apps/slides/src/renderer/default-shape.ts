/**
 * "Set as Default Shape": the fill/line that new gallery shapes start with.
 * PowerPoint stores it per deck; ours is per install (localStorage).
 */
import type { RenderNode } from '@genoffice/pptx-render'
import type { EditParagraph } from '../shared/ipc'

export interface DefaultShapeStyle {
  fillColor?: string
  stroke?: { color: string; widthPt: number }
}

/** Text in a new gallery shape starts centred both ways, as in PowerPoint */
export function shapeTextStart(): {
  bodyPr: { anchor: 'ctr' }
  paragraphs: EditParagraph[]
} {
  return { bodyPr: { anchor: 'ctr' }, paragraphs: [{ runs: [{ text: '' }], align: 'center' }] }
}

const KEY = 'ai-slides-default-shape'
const FACTORY: DefaultShapeStyle = { fillColor: '#C43E1C' }

// #RRGGBB or #RRGGBBAA (the alpha byte is how the format pane stores transparency)
const hex = (c: string | undefined) =>
  c && /^#?[0-9a-fA-F]{6}(?:[0-9a-fA-F]{2})?$/.test(c)
    ? c.startsWith('#')
      ? c
      : `#${c}`
    : undefined

export function defaultShapeStyle(): DefaultShapeStyle {
  try {
    const raw = localStorage.getItem(KEY)
    if (raw) return JSON.parse(raw) as DefaultShapeStyle
  } catch {
    /* unreadable entry: fall back to the factory style */
  }
  return FACTORY
}

/** Seedable style of a shape node; undefined for connectors and shapes with neither solid fill nor line. */
export function shapeStyleOf(node: RenderNode | undefined): DefaultShapeStyle | undefined {
  if (node?.type !== 'shape' || node.line) return undefined
  const fillColor = node.fill.kind === 'solid' ? hex(node.fill.color) : undefined
  const strokeColor = hex(node.stroke?.color)
  const stroke = strokeColor ? { color: strokeColor, widthPt: node.stroke!.widthPt } : undefined
  if (!fillColor && !stroke) return undefined
  return { ...(fillColor ? { fillColor } : {}), ...(stroke ? { stroke } : {}) }
}

export function saveDefaultShapeStyle(style: DefaultShapeStyle, key = KEY): void {
  try {
    localStorage.setItem(key, JSON.stringify(style))
  } catch {
    /* quota: the default is a convenience, not document data */
  }
}

const TEXT_BOX_KEY = 'ai-slides-default-text-box'

/** "Set as Default Text Box Style": the fill/line new text boxes start with (none until one is set) */
export function defaultTextBoxStyle(): DefaultShapeStyle {
  try {
    const raw = localStorage.getItem(TEXT_BOX_KEY)
    if (raw) return JSON.parse(raw) as DefaultShapeStyle
  } catch {
    /* unreadable entry: a plain text box */
  }
  return {}
}

/** A text box's fill and line; a plain one is a style too (it puts the default back to plain) */
export function textBoxStyleOf(node: RenderNode | undefined): DefaultShapeStyle | undefined {
  if (node?.type !== 'text' || !node.txBox) return undefined
  const fillColor = node.fill?.kind === 'solid' ? hex(node.fill.color) : undefined
  const strokeColor = hex(node.stroke?.color)
  return {
    ...(fillColor ? { fillColor } : {}),
    ...(strokeColor ? { stroke: { color: strokeColor, widthPt: node.stroke!.widthPt } } : {}),
  }
}

export const saveDefaultTextBoxStyle = (style: DefaultShapeStyle): void =>
  saveDefaultShapeStyle(style, TEXT_BOX_KEY)
