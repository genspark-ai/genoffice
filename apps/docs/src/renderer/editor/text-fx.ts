import type { Editor } from '@tiptap/core'
import type {
  TextFill,
  TextFillRect,
  TextFxOwn,
  TextGlow,
  TextOutline,
  TextReflection,
  TextShadow,
} from '@genoffice/docx-engine'
import {
  glowAndShadowDecl,
  liveTextFill,
  parseFxOwnAttr,
  parseGlowAttr,
  parseReflectionAttr,
  parseTextShadowAttr,
  reflectionDecl,
  textFillAttr,
  textFillDecls,
} from './text-effects'
import { parseTextOutlineAttr, textOutlineDecl } from './text-outline'

/** the effects of the Text Effects dialog; null is "none" */
export interface TextFx {
  outline: TextOutline | null
  shadow: TextShadow | null
  glow: TextGlow | null
  reflection: TextReflection | null
}

/** document colours offered for an outline or a glow (hex without '#') */
export const FX_COLORS = [
  '000000',
  'FFFFFF',
  '4472C4',
  'ED7D31',
  'A5A5A5',
  'FFC000',
  '5B9BD5',
  '70AD47',
  'FF0000',
] as const

export const OUTLINE_WIDTHS_PT = [0.75, 1, 1.5, 2.25] as const
export const GLOW_SIZES_PT = [5, 8, 11, 18] as const

/** Word's outer shadows thrown below the text: soft, 60% transparent black */
const shadowTowards = (dirDeg: number): TextShadow => ({
  color: '000000',
  alpha: 0.6,
  blurPt: 4,
  distPt: 3,
  dirDeg,
})

export const SHADOW_PRESETS = [
  { id: 'right', shadow: shadowTowards(45) },
  { id: 'below', shadow: shadowTowards(90) },
  { id: 'left', shadow: shadowTowards(135) },
] as const

/** the glow of a size in a colour, as transparent as Word's glow presets */
export const glowOf = (color: string, radiusPt: number): TextGlow => ({
  color,
  radiusPt,
  alpha: 0.6,
})

const reflectionOf = (startAlpha: number, endPos: number): TextReflection => ({
  startAlpha,
  endPos,
  blurPt: 0.5,
  distPt: 0,
})

/** Word's reflections that touch the text: how much of it they show */
export const REFLECTION_PRESETS = [
  { id: 'tight', reflection: reflectionOf(0.52, 0.35) },
  { id: 'half', reflection: reflectionOf(0.5, 0.55) },
  { id: 'full', reflection: reflectionOf(0.5, 0.9) },
] as const

export type GradientFill = Extract<TextFill, { kind: 'gradient' }>

const channels = (hex: string): number[] => {
  const n = parseInt(hex, 16)
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255]
}

const hexOf = (rgb: number[]): string =>
  rgb
    .map((c) =>
      Math.round(Math.max(0, Math.min(255, c)))
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')
    .toUpperCase()

/** a colour made brighter (towards white) or darker by a percentage, as the reader draws lumMod / lumOff */
export function brightened(base: string, brightness: number): string {
  const share = Math.max(-100, Math.min(100, brightness)) / 100
  const mod = 1 - Math.abs(share)
  const off = share > 0 ? share : 0
  return hexOf(channels(base).map((c) => c * mod + 255 * off))
}

/** Word's Type of a gradient fill, in the order of its menu */
export const GRADIENT_TYPES = ['linear', 'radial', 'rectangular', 'path'] as const
export type GradientType = (typeof GRADIENT_TYPES)[number]

const TYPE_PATH: Record<Exclude<GradientType, 'linear'>, NonNullable<GradientFill['path']>> = {
  radial: 'circle',
  rectangular: 'rect',
  path: 'shape',
}

export function gradientTypeOf(fill: GradientFill): GradientType {
  return (
    GRADIENT_TYPES.find((type) => type !== 'linear' && TYPE_PATH[type] === fill.path) ?? 'linear'
  )
}

/** the gradient as another type; a radial and a rectangular one keep where they start */
export function withGradientType(fill: GradientFill, type: GradientType): GradientFill {
  if (type === gradientTypeOf(fill)) return fill
  const { path: _path, fillToRect, scaled: _scaled, ...rest } = fill
  if (type === 'linear') return rest
  return {
    ...rest,
    path: TYPE_PATH[type],
    ...(type !== 'path' && fill.path !== 'shape' && fillToRect ? { fillToRect } : {}),
  }
}

/** Word's Direction gallery of a linear gradient, in its order: the angle each swatch stands for */
export const LINEAR_DIRECTIONS = [
  { id: 'downRight', angleDeg: 45 },
  { id: 'down', angleDeg: 90 },
  { id: 'downLeft', angleDeg: 135 },
  { id: 'right', angleDeg: 0 },
  { id: 'left', angleDeg: 180 },
  { id: 'upRight', angleDeg: 315 },
  { id: 'up', angleDeg: 270 },
  { id: 'upLeft', angleDeg: 225 },
] as const

const corner = (right: boolean, bottom: boolean): TextFillRect => ({
  l: right ? 100000 : 0,
  t: bottom ? 100000 : 0,
  r: right ? 0 : 100000,
  b: bottom ? 0 : 100000,
})

/** where a radial or a rectangular gradient starts: a corner or the centre (no w14:fillToRect of its own) */
export const FOCUS_DIRECTIONS = [
  { id: 'fromBottomRight', rect: corner(true, true) },
  { id: 'fromBottomLeft', rect: corner(false, true) },
  { id: 'fromCenter', rect: null },
  { id: 'fromTopRight', rect: corner(true, false) },
  { id: 'fromTopLeft', rect: corner(false, false) },
] as const

export type GradientDirection =
  (typeof LINEAR_DIRECTIONS)[number]['id'] | (typeof FOCUS_DIRECTIONS)[number]['id']

/** the directions the gradient's type offers; a path gradient has none */
export function gradientDirectionsOf(fill: GradientFill): readonly GradientDirection[] {
  const type = gradientTypeOf(fill)
  if (type === 'path') return []
  return (type === 'linear' ? LINEAR_DIRECTIONS : FOCUS_DIRECTIONS).map((item) => item.id)
}

const sameRect = (a: TextFillRect | null | undefined, b: TextFillRect | null): boolean =>
  a && b ? a.l === b.l && a.t === b.t && a.r === b.r && a.b === b.b : !a && !b

/** the direction the gradient has, where it is one of the gallery's */
export function gradientDirectionOf(fill: GradientFill): GradientDirection | null {
  const type = gradientTypeOf(fill)
  if (type === 'path') return null
  if (type === 'linear')
    return LINEAR_DIRECTIONS.find((item) => item.angleDeg === fill.angleDeg)?.id ?? null
  return FOCUS_DIRECTIONS.find((item) => sameRect(fill.fillToRect, item.rect))?.id ?? null
}

/** a direction of the gallery put on the gradient; one its type does not offer changes nothing */
export function withGradientDirection(fill: GradientFill, id: GradientDirection): GradientFill {
  if (!gradientDirectionsOf(fill).includes(id)) return fill
  const linear = LINEAR_DIRECTIONS.find((item) => item.id === id)
  if (linear) return { ...fill, angleDeg: linear.angleDeg }
  const focus = FOCUS_DIRECTIONS.find((item) => item.id === id)
  const { fillToRect: _was, ...rest } = fill
  return focus?.rect ? { ...rest, fillToRect: focus.rect } : rest
}

/** the rows of Word's Preset gradients gallery; each has a column per accent colour of the theme */
export const GRADIENT_PRESETS = [
  'light',
  'topSpotlight',
  'medium',
  'bottomSpotlight',
  'radial',
] as const
export type GradientPreset = (typeof GRADIENT_PRESETS)[number]
export const GRADIENT_PRESET_ACCENTS = 6

const SPOTLIGHT_STOPS = [
  [0, 60],
  [0.46, 5],
  [1, -40],
] as const
const ABOVE: TextFillRect = { l: 50000, t: -80000, r: 50000, b: 180000 }
const BELOW: TextFillRect = { l: 50000, t: 130000, r: 50000, b: -30000 }

/** each preset as [place, brightness] stops of the accent colour and how they spread */
const PRESET_SHAPES: Record<
  GradientPreset,
  {
    stops: readonly (readonly [number, number])[]
    angleDeg?: number
    fillToRect?: TextFillRect
  }
> = {
  light: {
    stops: [
      [0, 95],
      [0.74, 55],
      [0.83, 55],
      [1, 70],
    ],
    angleDeg: 90,
  },
  topSpotlight: { stops: SPOTLIGHT_STOPS, fillToRect: ABOVE },
  medium: {
    stops: [
      [0, -33],
      [0.48, 3],
      [1, 40],
    ],
    angleDeg: 270,
  },
  bottomSpotlight: { stops: SPOTLIGHT_STOPS, fillToRect: BELOW },
  radial: {
    stops: [
      [0, 100],
      [0.35, 100],
      [1, 0],
    ],
    fillToRect: ABOVE,
  },
}

/** a preset gradient in an accent colour (hex without '#') */
export function gradientPresetOf(preset: GradientPreset, accent: string): GradientFill {
  const shape = PRESET_SHAPES[preset]
  const base = accent.toUpperCase()
  const stops = shape.stops.map(([pos, brightness]) =>
    brightness === 0
      ? { pos, color: base }
      : { pos, color: brightened(base, brightness), base, brightness },
  )
  return shape.fillToRect
    ? { kind: 'gradient', stops, angleDeg: 0, path: 'circle', fillToRect: shape.fillToRect }
    : { kind: 'gradient', stops, angleDeg: shape.angleDeg ?? 90 }
}

export const sameGradient = (a: TextFill | null, b: TextFill | null): boolean =>
  JSON.stringify(a) === JSON.stringify(b)

export const MIN_GRADIENT_STOPS = 2
export const MAX_GRADIENT_STOPS = 10

function midColor(a: string, b: string): string {
  const x = parseInt(a, 16)
  const y = parseInt(b, 16)
  return [16, 8, 0]
    .map((shift) =>
      Math.round((((x >> shift) & 255) + ((y >> shift) & 255)) / 2)
        .toString(16)
        .padStart(2, '0'),
    )
    .join('')
    .toUpperCase()
}

/** a stop more, halfway across the widest gap between two stops; `index` is where it went */
export function withAddedStop(fill: GradientFill): { fill: GradientFill; index: number } {
  const { stops } = fill
  if (stops.length >= MAX_GRADIENT_STOPS || stops.length === 0) return { fill, index: 0 }
  if (stops.length === 1) {
    const only = stops[0]
    const pos = only.pos < 1 ? 1 : 0
    const next = [...stops, { pos, color: only.color }].sort((p, q) => p.pos - q.pos)
    return { fill: { ...fill, stops: next }, index: pos === 1 ? 1 : 0 }
  }
  let at = 1
  for (let i = 2; i < stops.length; i++)
    if (stops[i].pos - stops[i - 1].pos > stops[at].pos - stops[at - 1].pos) at = i
  const stop = {
    pos: Math.round(((stops[at - 1].pos + stops[at].pos) / 2) * 100) / 100,
    color: midColor(stops[at - 1].color, stops[at].color),
  }
  return {
    fill: { ...fill, stops: [...stops.slice(0, at), stop, ...stops.slice(at)] },
    index: at,
  }
}

export function withoutStop(fill: GradientFill, index: number): GradientFill {
  if (fill.stops.length <= MIN_GRADIENT_STOPS || !fill.stops[index]) return fill
  return { ...fill, stops: fill.stops.filter((_, i) => i !== index) }
}

/** a stop changed; the stops stay in the order of their places, so `index` is where it is now */
export function withStop(
  fill: GradientFill,
  index: number,
  change: { pos?: number; color?: string; transparency?: number; brightness?: number },
): { fill: GradientFill; index: number } {
  const was = fill.stops[index]
  if (!was) return { fill, index }
  const { alpha: _alpha, base: wasBase, brightness: wasBrightness, ...rest } = was
  // a colour picked is a new colour: the brightness of the one it replaces goes with that one
  const base = change.color ? change.color.toUpperCase() : (wasBase ?? was.color)
  const brightness = Math.round(
    Math.max(-100, Math.min(100, change.color ? 0 : (change.brightness ?? wasBrightness ?? 0))),
  )
  const recoloured = change.color !== undefined || change.brightness !== undefined
  const share = Math.max(0, Math.min(1, change.pos ?? was.pos))
  const alpha =
    change.transparency !== undefined
      ? 1 - Math.max(0, Math.min(100, change.transparency)) / 100
      : was.alpha
  const stop = {
    ...rest,
    pos: Math.round(share * 100) / 100,
    ...(recoloured ? { color: brightened(base, brightness) } : {}),
    ...(alpha !== undefined && alpha < 1 ? { alpha: Math.round(alpha * 100) / 100 } : {}),
    ...(recoloured
      ? brightness !== 0
        ? { base, brightness }
        : {}
      : wasBase !== undefined
        ? { base: wasBase, brightness: wasBrightness }
        : {}),
  }
  const stops = fill.stops.map((s, i) => (i === index ? stop : s))
  const order = stops.map((_, i) => i).sort((p, q) => stops[p].pos - stops[q].pos || p - q)
  return { fill: { ...fill, stops: order.map((i) => stops[i]) }, index: order.indexOf(index) }
}

/** the angle of a linear gradient, clockwise from pointing right; the other types have none */
export function withGradientAngle(fill: GradientFill, angleDeg: number): GradientFill {
  if (fill.path || !Number.isFinite(angleDeg)) return fill
  return { ...fill, angleDeg: (((Math.round(angleDeg * 10) / 10) % 360) + 360) % 360 }
}

const NO_FX: TextFx = { outline: null, shadow: null, glow: null, reflection: null }

/** ready-made looks: a text colour with the effects that go with it */
export const TEXT_FX_PRESETS: readonly { id: string; color: string; fx: TextFx }[] = [
  { id: 'black-shadow', color: '000000', fx: { ...NO_FX, shadow: shadowTowards(45) } },
  { id: 'blue-shadow', color: '4472C4', fx: { ...NO_FX, shadow: shadowTowards(45) } },
  {
    id: 'orange-outline',
    color: 'ED7D31',
    fx: { ...NO_FX, outline: { color: 'ED7D31', widthPt: 0.75 } },
  },
  {
    id: 'white-outline-glow',
    color: 'FFFFFF',
    fx: { ...NO_FX, outline: { color: '4472C4', widthPt: 0.75 }, glow: glowOf('4472C4', 5) },
  },
  {
    id: 'white-outline-shadow',
    color: 'FFFFFF',
    fx: { ...NO_FX, outline: { color: '5B9BD5', widthPt: 0.75 }, shadow: shadowTowards(45) },
  },
  {
    id: 'blue-reflection',
    color: '5B9BD5',
    fx: { ...NO_FX, reflection: REFLECTION_PRESETS[1].reflection },
  },
]

/** the effects the text at the selection shows */
export function textFxOf(editor: Editor): TextFx {
  const attrs = editor.getAttributes('docTextStyle')
  return {
    outline: attrs.textOutline ? (parseTextOutlineAttr(String(attrs.textOutline)) ?? null) : null,
    shadow: attrs.textShadow ? (parseTextShadowAttr(String(attrs.textShadow)) ?? null) : null,
    glow: attrs.glow ? (parseGlowAttr(String(attrs.glow)) ?? null) : null,
    reflection: attrs.textReflection
      ? (parseReflectionAttr(String(attrs.textReflection)) ?? null)
      : null,
  }
}

/** the colour the text at the selection is filled with, hex without '#'; null for the automatic colour */
export function textFillOf(editor: Editor): string | null {
  const color = editor.getAttributes('docTextStyle').color as unknown
  const hex = typeof color === 'string' ? color.replace(/^#/, '').toUpperCase() : ''
  return /^[0-9A-F]{6}$/.test(hex) ? hex : null
}

/** the fill of the text at the selection where it is more than a colour: a gradient, a transparent colour, no fill */
export function textFillShownOf(editor: Editor): TextFill | null {
  const attrs = editor.getAttributes('docTextStyle')
  return liveTextFill(attrs.textFill, attrs.color) ?? null
}

export const sameTextFx = (a: TextFx, b: TextFx): boolean =>
  JSON.stringify([a.outline, a.shadow, a.glow, a.reflection]) ===
  JSON.stringify([b.outline, b.shadow, b.glow, b.reflection])

/** CSS declarations that draw the effects and the fill, for the dialog's preview */
export function textFxDecls(fx: TextFx, fill?: TextFill | null): string[] {
  const shadows = glowAndShadowDecl(fx.glow ?? undefined, fx.shadow ?? undefined)
  return [
    ...(fx.outline ? [textOutlineDecl(fx.outline)] : []),
    ...(shadows ? [shadows] : []),
    ...(fx.reflection ? [reflectionDecl(fx.reflection)] : []),
    ...(fill ? textFillDecls(fill).filter((decl) => !decl.startsWith('--dk-')) : []),
  ]
}

/**
 * Puts the effects on the selected text. All are written as the text's own:
 * one that is off is cleared on it, whatever its style says. `color` (hex
 * without '#') is a solid text fill: the text's colour, saved as Word saves
 * one. Without it the text keeps the fill it has. `fill` is a gradient over
 * that colour; null takes a gradient off.
 */
export function applyTextFx(
  editor: Editor,
  fx: TextFx,
  color?: string,
  fill?: TextFill | null,
): boolean {
  const was = parseFxOwnAttr(editor.getAttributes('docTextStyle').fxOwn)
  const base = color ?? textFillOf(editor) ?? undefined
  // a colour picked alone replaces a gradient, as in Word
  const gradient = fill !== undefined ? fill : color ? null : undefined
  const solid = color ?? (gradient !== undefined ? base : undefined) ?? was?.fill
  const own: TextFxOwn = {
    outline: fx.outline,
    shadow: fx.shadow,
    glow: fx.glow,
    reflection: fx.reflection,
    ...(solid !== undefined ? { fill: solid } : {}),
    ...(gradient !== undefined
      ? { textFill: gradient }
      : was?.textFill !== undefined
        ? { textFill: was.textFill }
        : {}),
  }
  return editor
    .chain()
    .focus()
    .setMark('docTextStyle', {
      textOutline: fx.outline ? JSON.stringify(fx.outline) : null,
      textShadow: fx.shadow ? JSON.stringify(fx.shadow) : null,
      glow: fx.glow ? JSON.stringify(fx.glow) : null,
      textReflection: fx.reflection ? JSON.stringify(fx.reflection) : null,
      fxOwn: JSON.stringify(own),
      ...(color ? { color } : {}),
      ...(gradient !== undefined
        ? { textFill: gradient ? textFillAttr(gradient, base ?? null) : null }
        : {}),
    })
    .run()
}

/** puts one of the ready-made looks on the selected text; false when there is no such look */
export function applyTextFxPreset(editor: Editor, id: string | undefined): boolean {
  const preset = TEXT_FX_PRESETS.find((item) => item.id === id)
  return preset ? applyTextFx(editor, preset.fx, preset.color) : false
}
