/**
 * Ink drawn during a slide show: pen and highlighter strokes kept per slide
 * for the rest of the show, a stroke eraser, and the conversion to the
 * editor's ink strokes when the presenter keeps them at the end.
 */
import type { StringKey } from './i18n/locale'
import type { InkStroke as EditorStroke } from './ink'

export type ShowInkTool = 'pen' | 'highlighter'

export interface ShowStroke {
  tool: ShowInkTool
  /** #rrggbb */
  color: string
  /** 0..1 of the slide's width and height, alternating x, y */
  points: number[]
  /** when the stroke began, epoch ms: kept ink records how long after the first each one came */
  at?: number
}

/** strokes by the slide's index in the deck */
export type ShowInk = Record<number, ShowStroke[]>

/** PowerPoint's Pen Color list, in its order. Ink is document data: the same in both themes. */
export const SHOW_PEN_COLORS: ReadonlyArray<{ label: StringKey; color: string }> = [
  { label: 'ribbonHueBlack', color: '#000000' },
  { label: 'ribbonHueWhite', color: '#ffffff' },
  { label: 'ribbonHueRed', color: '#ff0000' },
  { label: 'ribbonHueGreen', color: '#00ff00' },
  { label: 'ribbonHueBlue', color: '#0000ff' },
  { label: 'paneShowColorCyan', color: '#00ffff' },
  { label: 'paneShowColorMagenta', color: '#ff00ff' },
  { label: 'ribbonHueYellow', color: '#ffff00' },
  { label: 'paneShowColorGrey', color: '#808080' },
]
/** PowerPoint's Laser Color list */
export const SHOW_LASER_COLORS: ReadonlyArray<{ label: StringKey; color: string }> = [
  { label: 'ribbonHueRed', color: '#ff0000' },
  { label: 'ribbonHueGreen', color: '#00ff00' },
  { label: 'ribbonHueBlue', color: '#0000ff' },
]
/** what each tool starts with, and what Reset goes back to: a red pen, a yellow highlighter */
export const DEFAULT_INK_COLOR: Record<ShowInkTool, string> = {
  pen: '#ff0000',
  highlighter: '#ffff00',
}
export const DEFAULT_LASER_COLOR = '#ff0000'

/**
 * PowerPoint's tips: a 1.5 pt pen, and a highlighter 2.5 pt wide by 10 pt
 * high. As fractions of the slide's width, taking a 13.33 in slide.
 */
const SLIDE_WIDTH_PT = 960
export const PEN_WIDTH = 1.5 / SLIDE_WIDTH_PT
export const HIGHLIGHTER_TIP = { w: 2.5 / SLIDE_WIDTH_PT, h: 10 / SLIDE_WIDTH_PT }

/** how far from its path a stroke reaches, as a fraction of the slide's width */
const reachOf = (tool: ShowInkTool): number => (tool === 'pen' ? PEN_WIDTH : HIGHLIGHTER_TIP.h) / 2

export const strokesOf = (ink: ShowInk, slide: number | undefined): ShowStroke[] =>
  (slide == null ? undefined : ink[slide]) ?? []

/**
 * What counts as a stroke, for everything that draws, counts, mirrors,
 * erases or keeps ink: at least one point. A press that never moved is a dot
 * of the brush's size, as PowerPoint keeps it.
 */
export const isStroke = (stroke: ShowStroke): boolean => stroke.points.length >= 2

/** the strokes of a slide that are ink */
export const inkOf = (strokes: readonly ShowStroke[]): ShowStroke[] => strokes.filter(isStroke)

/**
 * A slide's ink as the objects Keep writes, lowest first: PowerPoint keeps the highlighter's
 * strokes in one ink object under the pen's, whichever was drawn first.
 */
export function inkObjectsOf(strokes: readonly ShowStroke[]): ShowStroke[][] {
  const kept = inkOf(strokes)
  return (['highlighter', 'pen'] as const)
    .map((tool) => kept.filter((s) => s.tool === tool))
    .filter((part) => part.length > 0)
}

export const hasInk = (ink: ShowInk): boolean =>
  Object.values(ink).some((strokes) => strokes.some(isStroke))

export function startStroke(
  ink: ShowInk,
  slide: number,
  tool: ShowInkTool,
  color: string,
  x: number,
  y: number,
  at?: number,
): ShowInk {
  const stroke: ShowStroke = { tool, color, points: [x, y], ...(at != null ? { at } : {}) }
  return { ...ink, [slide]: [...strokesOf(ink, slide), stroke] }
}

/** Adds a point to the slide's newest stroke. */
export function extendStroke(ink: ShowInk, slide: number, x: number, y: number): ShowInk {
  const strokes = strokesOf(ink, slide)
  const last = strokes.at(-1)
  if (!last) return ink
  return {
    ...ink,
    [slide]: [...strokes.slice(0, -1), { ...last, points: [...last.points, x, y] }],
  }
}

/**
 * The stroke eraser: the topmost stroke that passes within reach of the point
 * goes whole. `aspect` is the slide's height over its width, so the reach is
 * the same distance in both directions.
 */
export function eraseStrokeAt(
  strokes: ShowStroke[],
  x: number,
  y: number,
  aspect: number,
  reach = 0.012,
): ShowStroke[] {
  const near = (s: ShowStroke): boolean => {
    const pad = reach + reachOf(s.tool)
    const dist = (ax: number, ay: number, bx: number, by: number): number => {
      const dx = bx - ax
      const dy = (by - ay) * aspect
      const len = dx * dx + dy * dy
      const t = len ? Math.max(0, Math.min(1, ((x - ax) * dx + (y - ay) * aspect * dy) / len)) : 0
      return Math.hypot(x - (ax + t * dx), (y - (ay + t * (by - ay))) * aspect)
    }
    const p = s.points
    // a dot
    if (p.length === 2) return dist(p[0]!, p[1]!, p[0]!, p[1]!) <= pad
    for (let i = 2; i < p.length; i += 2) {
      if (dist(p[i - 2]!, p[i - 1]!, p[i]!, p[i + 1]!) <= pad) return true
    }
    return false
  }
  for (let i = strokes.length - 1; i >= 0; i--) {
    if (near(strokes[i]!)) return strokes.filter((_, k) => k !== i)
  }
  return strokes
}

/** Erase All Ink on Slide */
export function eraseSlide(ink: ShowInk, slide: number): ShowInk {
  if (!ink[slide]?.length) return ink
  const { [slide]: _gone, ...rest } = ink
  return rest
}

/**
 * The show's strokes as the editor's ink, in the px of a slide `widthPx` wide:
 * what Keep writes into the deck through the Draw tab's own path.
 */
export function editorStrokes(
  strokes: readonly ShowStroke[],
  widthPx: number,
  heightPx: number,
): EditorStroke[] {
  return inkOf(strokes).map((s) => {
    const points: EditorStroke['points'] = []
    for (let i = 0; i + 1 < s.points.length; i += 2) {
      points.push({ x: s.points[i]! * widthPx, y: s.points[i + 1]! * heightPx })
    }
    return {
      tool: s.tool,
      color: s.color.replace('#', ''),
      // the editor's highlighter has a round tip: it takes the height of PowerPoint's
      width: Math.max(1, (s.tool === 'pen' ? PEN_WIDTH : HIGHLIGHTER_TIP.h) * widthPx),
      points,
    }
  })
}
