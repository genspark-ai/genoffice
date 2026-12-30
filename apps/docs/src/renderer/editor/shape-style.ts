import type { Editor } from '@tiptap/core'
import type { TextboxDisplay } from '@genoffice/docx-engine'
import { heldPictureToken } from './convert'
import { selectedBoxIndex } from './selected-box'
import type { ShapeGradient } from './shape-svg'

/** Shape Format > Shape Outline > Dashes, in menu order: a:prstDash values */
export const SHAPE_DASHES = [
  'solid',
  'sysDot',
  'sysDash',
  'dash',
  'dashDot',
  'lgDash',
  'lgDashDot',
  'lgDashDotDot',
] as const
export type ShapeDash = (typeof SHAPE_DASHES)[number]

export const SHAPE_ARROWS = ['none', 'end', 'start', 'both'] as const
export type ShapeArrows = (typeof SHAPE_ARROWS)[number]

export type ShapeFill =
  | { kind: 'solid'; hex: string | null }
  | { kind: 'gradient'; gradient: ShapeGradient }
  | { kind: 'picture'; dataUrl: string }

/** the one colour a gradient comes closest to, as the reader works it out */
const nearestHex = ({ stops }: ShapeGradient): string =>
  [0, 2, 4]
    .map((at) => {
      const sum = stops.reduce((n, stop) => n + parseInt(stop.color.slice(at, at + 2), 16), 0)
      return Math.round(sum / stops.length)
        .toString(16)
        .padStart(2, '0')
        .toUpperCase()
    })
    .join('')

/** a shape has one fill: the new one takes the place of whatever was there */
export function withShapeFill(box: TextboxDisplay, fill: ShapeFill): TextboxDisplay {
  const {
    fill: _fill,
    fillAlpha: _alpha,
    fillGradient: _gradient,
    fillImageDataUrl: _image,
    fillImageDuotone: _duotone,
    fillImageToken: _token,
    fillTile: _tile,
    ...rest
  } = box
  if (fill.kind === 'solid') return fill.hex ? { ...rest, fill: fill.hex } : rest
  if (fill.kind === 'picture')
    return { ...rest, fillImageDataUrl: fill.dataUrl, fillImageToken: heldPictureToken() }
  // as the file will say it: each stop by its colour
  const stops = fill.gradient.stops.map(({ pos, color, alpha }) => ({
    pos,
    color,
    ...(alpha !== undefined ? { alpha } : {}),
  }))
  const gradient = { ...fill.gradient, stops }
  return { ...rest, fill: nearestHex(gradient), fillGradient: gradient }
}

export function withShapeDash(box: TextboxDisplay, dash: ShapeDash): TextboxDisplay {
  const { borderDash: _look, borderDashStyle: _dash, ...rest } = box
  if (dash === 'solid') return rest
  return { ...rest, borderDash: /dot/i.test(dash) ? 'dotted' : 'dashed', borderDashStyle: dash }
}

const STRAIGHT: Record<string, ShapeArrows> = {
  line: 'none',
  lineArrow: 'end',
  lineArrowDouble: 'both',
}

/** arrows go on what has ends: the lines, and an arc */
export const takesArrows = (prst: string | null | undefined): boolean =>
  !!prst && (prst.startsWith('line') || prst === 'arc')

export function shapeArrowsOf(box: TextboxDisplay): ShapeArrows {
  const straight = STRAIGHT[box.prst ?? '']
  if (straight) return straight === 'end' && box.lineHeadOnly ? 'start' : straight
  return box.lineEnds === 'both'
    ? 'both'
    : box.lineEnds === 'head'
      ? 'start'
      : box.lineEnds === 'tail'
        ? 'end'
        : 'none'
}

/** flipH / flipV as the file has them (see TextboxDisplay.lineHeadOnly) */
export const fileFlips = (box: TextboxDisplay): { h: boolean; v: boolean } => ({
  h: !!box.flipH !== !!box.lineHeadOnly,
  v: !!box.flipV !== !!box.lineHeadOnly,
})

export function withShapeArrows(box: TextboxDisplay, arrows: ShapeArrows): TextboxDisplay {
  if (!takesArrows(box.prst)) return box
  if (!STRAIGHT[box.prst!]) {
    const { lineEnds: _ends, ...rest } = box
    const ends = { none: undefined, end: 'tail', start: 'head', both: 'both' } as const
    return ends[arrows] ? { ...rest, lineEnds: ends[arrows] } : rest
  }
  const { h, v } = fileFlips(box)
  const { flipH: _h, flipV: _v, lineHeadOnly: _head, ...rest } = box
  const headOnly = arrows === 'start'
  return {
    ...rest,
    prst: arrows === 'none' ? 'line' : arrows === 'both' ? 'lineArrowDouble' : 'lineArrow',
    ...(h !== headOnly ? { flipH: true } : {}),
    ...(v !== headOnly ? { flipV: true } : {}),
    ...(headOnly ? { lineHeadOnly: true } : {}),
  }
}

/** change the selected shape (the pressed one of a paragraph with several), as one step */
export function changeSelectedShape(
  editor: Editor,
  change: (box: TextboxDisplay) => TextboxDisplay,
): boolean {
  const boxes = editor.getAttributes('docProtected').textboxes as TextboxDisplay[] | null
  const index = selectedBoxIndex(editor.state)
  const box = Array.isArray(boxes) ? boxes[index] : undefined
  if (!box || box.picture) return false
  const next = change(box)
  return editor
    .chain()
    .focus()
    .updateAttributes('docProtected', { textboxes: boxes!.map((b, i) => (i === index ? next : b)) })
    .run()
}
