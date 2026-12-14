import { textOf, withColor, type Shape } from '../shared/board'
import { layoutOf } from './shape-layout'

// the board's own ink and outline, as ShapeView draws them
const INK = '#253247'
const OUTLINE = '#334155'

export interface StylePatch {
  fontSize?: number
  bold?: boolean
  italic?: boolean
  align?: 'left' | 'center' | 'right'
  textColor?: string
  // the outline of a box; a line takes its colour from `color`
  stroke?: string
  strokeWidth?: number
  dash?: 'solid' | 'dash' | 'dot' | 'dashDot'
  noFill?: boolean
  // how much of the fill shows, from 0 to 1
  fillOpacity?: number
  ends?: 'none' | 'end' | 'both'
  head?: 'open' | 'triangle' | 'oval' | 'diamond'
  // a line's own line jumps over the board's: as the board, never, or always in one style
  jump?: 'board' | 'never' | 'arc' | 'gap' | 'square' | 'sharp'
}

/** Which parts of a look the object shows, so only those are offered and set. */
export function styleScope(shape: Shape) {
  const { type } = shape
  const line = type === 'arrow' || type === 'pen'
  const { glyph } = layoutOf(shape)
  // a lane and a pool title are always drawn in the board's own heading;
  // a connector has text to style once it has a label
  const text =
    Boolean(type === 'arrow' ? shape.label : textOf(shape) !== undefined) &&
    type !== 'lane' &&
    type !== 'pool'
  const outline = !line && !['note', 'comment', 'text', 'image'].includes(type)
  return {
    text,
    size: text && !glyph,
    align: text && !line,
    outline,
    width: line || (outline && type !== 'frame' && type !== 'lane' && !glyph),
    dash: line || (outline && type !== 'frame'),
    fill: !line && !['text', 'frame', 'image'].includes(type),
    arrow: type === 'arrow',
  }
}

export type StyleScope = ReturnType<typeof styleScope>

// The parts of an imported outline that show a fill with an opacity of their own.
const sheerParts = (shape: Shape) =>
  shape.type === 'rectangle' && shape.outline
    ? shape.outline.filter((part) => part.fill !== 'none' && part.opacity)
    : []

// How much of the fill shows; nothing when the parts that show one differ.
function sheerness(shape: Shape): number | undefined {
  const whole = shape.fillOpacity ?? 1
  if (shape.type !== 'rectangle' || !shape.outline) return whole
  const [first = whole, ...rest] = shape.outline
    .filter((part) => part.fill !== 'none' && part.opacity !== 0)
    .map((part) => part.opacity ?? whole)
  return rest.every((share) => share === first) ? first : undefined
}

export type Style = Required<Omit<StylePatch, 'fillOpacity'>> & { fillOpacity: number | undefined }

/** The look an object has now, with the board's defaults where it carries none. */
export function styleOf(shape: Shape): Style {
  const line = shape.type === 'arrow' || shape.type === 'pen'
  return {
    fontSize: shape.fontSize ?? (shape.type === 'arrow' ? 14 : layoutOf(shape).size),
    bold: shape.bold === true,
    italic: shape.italic === true,
    align: shape.align ?? (layoutOf(shape).centered ? 'center' : 'left'),
    textColor: shape.textColor ?? INK,
    stroke: shape.stroke ?? OUTLINE,
    strokeWidth: shape.strokeWidth ?? (line ? 3 : 1),
    dash: shape.dash ?? 'solid',
    noFill: shape.noFill === true,
    fillOpacity: sheerness(shape),
    ends: shape.type === 'arrow' ? (shape.ends ?? 'end') : 'end',
    head: shape.type === 'arrow' ? (shape.head ?? 'open') : 'open',
    jump: shape.type === 'arrow' ? (shape.jump ?? 'board') : 'board',
  }
}

/** The object with the parts of `patch` it shows; nothing when it shows none of them. */
export function withStyle(shape: Shape, patch: StylePatch): Shape | undefined {
  const can = styleScope(shape)
  const next: Record<string, unknown> = { ...shape }
  // an imported object carries its own size and a text block fitted to it
  const own = shape.roomy === true || shape.fontSize === undefined
  let changed = false
  const set = (allowed: boolean, key: keyof StylePatch, plain?: unknown) => {
    const value = patch[key]
    if (!allowed || value === undefined) return
    changed = true
    if (value === plain) delete next[key]
    else next[key] = value
  }
  set(can.size, 'fontSize')
  set(can.text, 'bold', false)
  set(can.text, 'italic', false)
  set(can.align, 'align')
  set(can.text, 'textColor')
  set(can.outline, 'stroke')
  set(can.width, 'strokeWidth')
  set(can.dash, 'dash', 'solid')
  set(can.fill, 'noFill', false)
  set(can.fill, 'fillOpacity', 1)
  // parts that showed an opacity of their own now show the object's
  if (
    can.fill &&
    patch.fillOpacity !== undefined &&
    shape.type === 'rectangle' &&
    sheerParts(shape).length
  )
    next.outline = shape.outline!.map((part) => {
      if (part.fill === 'none' || !part.opacity) return part
      const { opacity: _own, ...rest } = part
      return rest
    })
  set(can.arrow, 'ends', 'end')
  set(can.arrow, 'head', 'open')
  set(can.arrow, 'jump', 'board')
  const sized = can.size && patch.fontSize !== undefined
  const sided = shape.type === 'text' && can.align && patch.align !== undefined
  if (own && (sized || sided)) next.roomy = true
  return changed ? (next as Shape) : undefined
}

/** Every unlocked object named gets the look; the list itself when none of them shows it. */
export function restyle(shapes: Shape[], ids: ReadonlySet<string>, patch: StylePatch): Shape[] {
  let changed = false
  const next = shapes.map((shape) => {
    const styled = ids.has(shape.id) && !shape.locked ? withStyle(shape, patch) : undefined
    if (styled) changed = true
    return styled ?? shape
  })
  return changed ? next : shapes
}

/** A look taken from one object to give to others: its style, and its colour when it has a plain one. */
export interface Look {
  patch: StylePatch
  // what `color` paints on the object it came from
  color?: { value: string; of: 'line' | 'fill'; opacity?: number }
}

// Whether the object's own colour is what fills it: not when every part it draws has its own.
function ownFill(shape: Shape): boolean {
  if (shape.type !== 'rectangle' || !shape.outline) return true
  return shape.outline.some((part) => !part.fill && !part.gradient && part.opacity !== 0)
}

// Whether a part that takes the object's colour is graded or unseen, which a plain fill ends.
function graded(shape: Shape): boolean {
  return (
    shape.type === 'rectangle' &&
    Boolean(shape.outline?.some((part) => !part.fill && (part.gradient || part.opacity === 0)))
  )
}

/** The parts of its look the object shows; the ones it does not show are not carried over. */
export function lookOf(shape: Shape): Look {
  const can = styleScope(shape)
  const all = styleOf(shape)
  const patch: StylePatch = {}
  const take = <K extends keyof StylePatch>(allowed: boolean, key: K) => {
    if (allowed) patch[key] = all[key]
  }
  take(can.size, 'fontSize')
  take(can.text, 'bold')
  take(can.text, 'italic')
  take(can.align, 'align')
  take(can.text, 'textColor')
  take(can.outline, 'stroke')
  take(can.width, 'strokeWidth')
  take(can.dash, 'dash')
  take(can.fill, 'noFill')
  take(can.arrow, 'ends')
  take(can.arrow, 'head')
  take(can.arrow, 'jump')
  const line = shape.type === 'arrow' || shape.type === 'pen'
  if (line) return { patch, color: { value: shape.color, of: 'line' } }
  // an object already hollow shows that, whatever opacity its fill would have
  if (can.fill && !patch.noFill && shape.fillOpacity === 0) {
    // a fill nothing shows of is hollow; parts drawn in their own colours are hidden by it
    // as no hollow object's are, so such an object hands on no fill at all
    if (shape.type === 'rectangle' && shape.outline) {
      delete patch.noFill
      return { patch }
    }
    patch.noFill = true
  }
  // a graded or hollow fill, or one drawn by parts in their own colours, has no one colour to hand on
  if (!can.fill || patch.noFill || shape.gradient || !ownFill(shape)) return { patch }
  const opacity = shape.fillOpacity ?? 1
  return {
    patch,
    color: { value: shape.color, of: 'fill', ...(opacity < 1 ? { opacity } : {}) },
  }
}

/** Every unlocked object named gets the look; the list itself when it changes none of them. */
export function withLook(shapes: Shape[], ids: ReadonlySet<string>, look: Look): Shape[] {
  let changed = false
  const next = shapes.map((shape) => {
    if (!ids.has(shape.id) || shape.locked) return shape
    // only what differs is set, so an object that already has the look stays as it is
    const has = styleOf(shape)
    const differing = Object.fromEntries(
      Object.entries(look.patch).filter(([key, value]) => has[key as keyof StylePatch] !== value),
    ) as StylePatch
    let styled = withStyle(shape, differing) ?? shape
    const line = shape.type === 'arrow' || shape.type === 'pen'
    const takes = look.color?.of === 'line' ? line : !line && styleScope(shape).fill
    const sheer = look.color?.opacity
    if (
      look.color &&
      takes &&
      (styled.color !== look.color.value ||
        styled.gradient ||
        (!line && ((styled.fillOpacity ?? 1) !== (sheer ?? 1) || graded(styled))))
    ) {
      if (line) styled = { ...styled, color: look.color.value } as Shape
      else {
        const { fillOpacity: _sheer, ...solid } = withColor(styled, look.color.value)
        styled = (sheer === undefined ? solid : { ...solid, fillOpacity: sheer }) as Shape
      }
    }
    if (styled !== shape) changed = true
    return styled
  })
  return changed ? next : shapes
}
