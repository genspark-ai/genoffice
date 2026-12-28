/**
 * Picture Format operations (the ribbon galleries and the Format Picture pane)
 * applied to a picture's formatting, written in the DOCX drawing order.
 */
import {
  attr,
  child,
  el,
  insertOrdered,
  local,
  num,
  parseEl,
  parseEls,
  removeAll,
  setAttr,
  toXml,
  type FxEl,
} from './el'
import { firstColor, rgbaHex } from './color'
import { cloneFormat, EFFECT_ORDER, type PictureFormat } from './format'
import {
  ARTISTIC_EFFECTS,
  BEVEL_PRESETS,
  effectsPresetXml,
  GLOW_SIZES,
  glowPresetXml,
  PICTURE_STYLE_PRESETS,
  recolorXml,
  reflectionPresetXml,
  SCENE_THREE_PT,
  shadowPresetXml,
  SOFT_EDGE_SIZES,
  type ShadowKind,
} from './presets'

export type PictureOp =
  /** sharpen (>0) or soften (<0), -1..1 */
  | { op: 'sharpen'; value: number }
  /** brightness and contrast, -1..1 each */
  | { op: 'brightContrast'; bright: number; contrast: number }
  /** saturation, 0..4 (1 = unchanged) */
  | { op: 'saturation'; value: number }
  /** colour temperature in kelvin (6500 = unchanged) */
  | { op: 'temperature'; value: number }
  /** recolor kind of presets.recolorXml, or 'none' */
  | { op: 'recolor'; kind: string }
  /** an a14 artistic effect name or 'none'; attrs are its options */
  | { op: 'artistic'; kind: string; attrs?: Record<string, number> }
  /** picture transparency 0..1 */
  | { op: 'transparency'; value: number }
  /** Set Transparent Color: RRGGBB, or '' to remove */
  | { op: 'transparentColor'; color: string }
  /** a picture style of the gallery */
  | { op: 'style'; index: number }
  | { op: 'lineNone' }
  /** RRGGBB or scheme:<slot>[:<lumMod>[:<lumOff>]] */
  | { op: 'lineColor'; color: string }
  /** points */
  | { op: 'lineWeight'; value: number }
  /** a:prstDash value */
  | { op: 'lineDash'; value: string }
  | { op: 'shadow'; kind: ShadowKind | 'none'; index?: number }
  | { op: 'reflection'; index: number | null }
  /** gallery glow: size index and scheme slot */
  | { op: 'glow'; index: number | null; slot?: string }
  | { op: 'softEdge'; index: number | null }
  | { op: 'bevel'; index: number | null }
  | { op: 'effectsPreset'; index: number }
  /** a preset camera; '' or 'none' = no 3-D rotation */
  | { op: 'camera'; preset: string }
  /** a custom 3-D rotation (degrees, X/Y/Z) and perspective (field of view, degrees) */
  | { op: 'cameraRotation'; x: number; y: number; z: number; perspective: number }
  | {
      op: 'shadowCustom'
      kind: 'outer' | 'inner' | 'none'
      color: string
      /** % */
      transparency: number
      /** % */
      size: number
      /** pt */
      blur: number
      /** degrees */
      angle: number
      /** pt */
      distance: number
    }
  | { op: 'glowCustom'; size: number; color: string; transparency: number }
  | { op: 'softEdgeCustom'; size: number }
  | { op: 'reflectionCustom'; transparency: number; size: number; distance: number; blur: number }
  | { op: 'bevelCustom'; preset: string; width: number; height: number }
  /** a preset geometry (Crop to Shape) */
  | { op: 'geometry'; prst: string }
  /** Reset Picture: every format back to none */
  | { op: 'reset' }

const round = (v: number): string => String(Math.round(v))

const RECOLOR_NAMES = ['a:grayscl', 'a:duotone', 'a:biLevel', 'a:lum', 'a:clrRepl'] as const
const SHADOW_NAMES = ['a:outerShdw', 'a:innerShdw', 'a:prstShdw'] as const

/** colour XML for RRGGBB or scheme:<slot>[:<lumMod>[:<lumOff>]] */
export function colorXml(spec: string, alphaPct = 100): string {
  const alpha = alphaPct < 100 ? `<a:alpha val="${round(alphaPct * 1000)}"/>` : ''
  if (spec.startsWith('scheme:')) {
    const [slot, lumMod, lumOff] = spec.slice(7).split(':')
    const mods =
      (lumMod ? `<a:lumMod val="${lumMod}"/>` : '') + (lumOff ? `<a:lumOff val="${lumOff}"/>` : '')
    return `<a:schemeClr val="${slot}">${mods}${alpha}</a:schemeClr>`
  }
  const hex = spec.replace('#', '').toUpperCase() || '000000'
  return alpha ? `<a:srgbClr val="${hex}">${alpha}</a:srgbClr>` : `<a:srgbClr val="${hex}"/>`
}

function setEffect(f: PictureFormat, remove: readonly string[], xml: string): void {
  const list = f.effectLst ?? el('a:effectLst')
  removeAll(list, remove)
  for (const e of parseEls(xml)) insertOrdered(list, e, EFFECT_ORDER)
  f.effectLst = list.c.length ? list : null
}

/** a14 effect slots: setting one replaces the others of its group */
function setImgEffect(
  f: PictureFormat,
  group: readonly string[],
  name: string | null,
  attrs: Record<string, number> = {},
): void {
  f.imgEffects = f.imgEffects.filter((e) => !group.includes(local(e)))
  if (!name) return
  const ATTR_ORDER = [
    'bright',
    'contrast',
    'sat',
    'colorTemp',
    'amount',
    'trans',
    'pressure',
    'pencilSize',
    'detail',
    'brushSize',
    'intensity',
    'numberOfShades',
    'radius',
    'smoothness',
    'scaling',
    'transparency',
    'crackSpacing',
    'gridSize',
    'visible',
    'numberOfShapes',
  ]
  const e = el(`a14:${name}`)
  for (const k of ATTR_ORDER) if (attrs[k] !== undefined) setAttr(e, k, round(attrs[k]!))
  // artistic effects (and background removal) apply before the corrections
  if (name.startsWith('artistic') || name === 'backgroundRemoval') f.imgEffects.unshift(e)
  else f.imgEffects.push(e)
}

function setBlipColor(f: PictureFormat, remove: readonly string[], xml: string): void {
  f.blipFx = f.blipFx.filter((e) => !remove.includes(e.n))
  f.blipFx.push(...parseEls(xml))
}

function ensureLine(f: PictureFormat): FxEl {
  if (!f.ln)
    f.ln = parseEl('<a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>')
  const ln = f.ln!
  if (child(ln, 'a:noFill')) {
    removeAll(ln, ['a:noFill'])
    ln.c.unshift(parseEl('<a:solidFill><a:srgbClr val="000000"/></a:solidFill>')!)
    if (!attr(ln, 'w')) setAttr(ln, 'w', '9525')
  }
  return ln
}

const sceneThreePt = (): FxEl => parseEl(SCENE_THREE_PT)!
const geomOf = (prst: string): FxEl => el('a:prstGeom', { prst: prst || 'rect' }, [el('a:avLst')])

/** schema order of a:sp3d children */
const SP3D_ORDER = ['a:bevelT', 'a:bevelB', 'a:extrusionClr', 'a:contourClr', 'a:extLst'] as const

/** sets (or clears) the top bevel, keeping the rest of the a:sp3d: contour, bottom bevel, extrusion and its attributes */
function setBevelTop(f: PictureFormat, bevel: FxEl | null): void {
  const sp = f.sp3d ?? el('a:sp3d')
  removeAll(sp, ['a:bevelT'])
  if (bevel) insertOrdered(sp, bevel, SP3D_ORDER)
  if (!sp.c.length && !sp.a.length) {
    f.sp3d = null
    return
  }
  f.sp3d = sp
  if (bevel) f.scene3d ??= sceneThreePt()
}

/** applies the operations to a copy of the formatting */
export function applyPictureOps(format: PictureFormat, ops: readonly PictureOp[]): PictureFormat {
  const f = cloneFormat(format)
  for (const o of ops) applyOne(f, o)
  return f
}

function applyOne(f: PictureFormat, o: PictureOp): void {
  switch (o.op) {
    case 'sharpen':
      setImgEffect(f, ['sharpenSoften'], o.value ? 'sharpenSoften' : null, {
        amount: o.value * 100000,
      })
      break
    case 'brightContrast': {
      const a: Record<string, number> = {}
      if (o.bright) a.bright = o.bright * 100000
      if (o.contrast) a.contrast = o.contrast * 100000
      setImgEffect(
        f,
        ['brightnessContrast'],
        o.bright || o.contrast ? 'brightnessContrast' : null,
        a,
      )
      break
    }
    case 'saturation':
      setImgEffect(f, ['saturation'], Math.abs(o.value - 1) < 1e-6 ? null : 'saturation', {
        sat: o.value * 100000,
      })
      break
    case 'temperature':
      setImgEffect(
        f,
        ['colorTemperature'],
        Math.abs(o.value - 6500) < 1 ? null : 'colorTemperature',
        { colorTemp: o.value },
      )
      break
    case 'recolor':
      setBlipColor(f, RECOLOR_NAMES, recolorXml(o.kind))
      break
    case 'artistic':
      setImgEffect(
        f,
        ARTISTIC_EFFECTS,
        o.kind && o.kind !== 'none' && (ARTISTIC_EFFECTS as readonly string[]).includes(o.kind)
          ? o.kind
          : null,
        o.attrs,
      )
      break
    case 'transparency':
      setBlipColor(
        f,
        ['a:alphaModFix'],
        o.value > 0 ? `<a:alphaModFix amt="${round((1 - o.value) * 100000)}"/>` : '',
      )
      break
    case 'transparentColor': {
      const c = o.color.replace('#', '').toUpperCase()
      setBlipColor(
        f,
        ['a:clrChange'],
        /^[0-9A-F]{6}$/.test(c)
          ? `<a:clrChange><a:clrFrom><a:srgbClr val="${c}"/></a:clrFrom><a:clrTo><a:srgbClr val="${c}"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>`
          : '',
      )
      break
    }
    case 'style': {
      const p = PICTURE_STYLE_PRESETS[o.index]
      if (!p) break
      f.geom = geomOf(p.geom)
      f.ln = parseEl(p.ln || '<a:ln><a:noFill/></a:ln>')
      f.effectLst = p.effects ? parseEl(`<a:effectLst>${p.effects}</a:effectLst>`) : null
      f.scene3d = p.scene3d ? parseEl(p.scene3d) : null
      f.sp3d = p.sp3d ? parseEl(p.sp3d) : null
      break
    }
    case 'lineNone':
      f.ln = parseEl('<a:ln><a:noFill/></a:ln>')
      break
    case 'lineColor': {
      const ln = ensureLine(f)
      removeAll(ln, ['a:noFill', 'a:solidFill', 'a:gradFill', 'a:pattFill'])
      ln.c.unshift(parseEl(`<a:solidFill>${colorXml(o.color)}</a:solidFill>`)!)
      break
    }
    case 'lineWeight':
      setAttr(ensureLine(f), 'w', round(o.value * 12700))
      break
    case 'lineDash': {
      const ln = ensureLine(f)
      removeAll(ln, ['a:prstDash'])
      const at = ln.c.reduce((p, c, i) => (c.n.endsWith('Fill') ? i + 1 : p), 0)
      ln.c.splice(at, 0, el('a:prstDash', { val: o.value }))
      break
    }
    case 'shadow':
      setEffect(f, SHADOW_NAMES, o.kind === 'none' ? '' : shadowPresetXml(o.kind, o.index ?? 0))
      break
    case 'reflection':
      setEffect(f, ['a:reflection'], o.index === null ? '' : reflectionPresetXml(o.index))
      break
    case 'glow':
      setEffect(
        f,
        ['a:glow'],
        o.index === null
          ? ''
          : glowPresetXml(GLOW_SIZES[o.index % GLOW_SIZES.length]!, o.slot ?? 'accent1'),
      )
      break
    case 'softEdge':
      setEffect(
        f,
        ['a:softEdge'],
        o.index === null
          ? ''
          : `<a:softEdge rad="${SOFT_EDGE_SIZES[o.index % SOFT_EDGE_SIZES.length]}"/>`,
      )
      break
    case 'bevel':
      if (o.index === null) {
        setBevelTop(f, null)
      } else {
        const prst = BEVEL_PRESETS[o.index % BEVEL_PRESETS.length]!
        setBevelTop(f, prst === 'circle' ? el('a:bevelT') : el('a:bevelT', { prst }))
      }
      break
    case 'effectsPreset': {
      const p = effectsPresetXml(o.index)
      f.effectLst = p.effects ? parseEl(`<a:effectLst>${p.effects}</a:effectLst>`) : null
      f.scene3d = p.scene3d ? parseEl(p.scene3d) : null
      f.sp3d = p.sp3d ? parseEl(p.sp3d) : null
      break
    }
    case 'camera':
    case 'cameraRotation':
      setCamera(f, o)
      break
    case 'shadowCustom':
      if (o.kind === 'none') {
        setEffect(f, SHADOW_NAMES, '')
      } else {
        const tag = o.kind === 'inner' ? 'a:innerShdw' : 'a:outerShdw'
        const extra =
          tag === 'a:outerShdw'
            ? ` sx="${round(o.size * 1000)}" sy="${round(o.size * 1000)}" algn="ctr" rotWithShape="0"`
            : ''
        const dir = round((((o.angle % 360) + 360) % 360) * 60000)
        setEffect(
          f,
          SHADOW_NAMES,
          `<${tag} blurRad="${round(o.blur * 12700)}" dist="${round(o.distance * 12700)}" dir="${dir}"${extra}>${colorXml(o.color, 100 - o.transparency)}</${tag}>`,
        )
      }
      break
    case 'glowCustom':
      setEffect(
        f,
        ['a:glow'],
        o.size > 0
          ? `<a:glow rad="${round(o.size * 12700)}">${colorXml(o.color, 100 - o.transparency)}</a:glow>`
          : '',
      )
      break
    case 'softEdgeCustom':
      setEffect(f, ['a:softEdge'], o.size > 0 ? `<a:softEdge rad="${round(o.size * 12700)}"/>` : '')
      break
    case 'reflectionCustom':
      setEffect(
        f,
        ['a:reflection'],
        o.size > 0
          ? `<a:reflection blurRad="${round(o.blur * 12700)}" stA="${round((100 - o.transparency) * 1000)}" endPos="${round(o.size * 1000)}" dist="${round(o.distance * 12700)}" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>`
          : '',
      )
      break
    case 'bevelCustom':
      if (o.width <= 0 && o.height <= 0) {
        setBevelTop(f, null)
      } else {
        const prst = o.preset && o.preset !== 'circle' ? ` prst="${o.preset}"` : ''
        setBevelTop(
          f,
          parseEl(
            `<a:bevelT w="${round(o.width * 12700)}" h="${round(o.height * 12700)}"${prst}/>`,
          ),
        )
      }
      break
    case 'geometry':
      f.geom = geomOf(o.prst)
      break
    case 'reset':
      f.geom = null
      f.ln = null
      f.effectLst = null
      f.scene3d = null
      f.sp3d = null
      f.blipFx = f.blipFx.filter(
        (e) =>
          !(RECOLOR_NAMES as readonly string[]).includes(e.n) &&
          e.n !== 'a:alphaModFix' &&
          e.n !== 'a:clrChange',
      )
      f.imgEffects = f.imgEffects.filter((e) => local(e) === 'backgroundRemoval')
      break
  }
}

const DEFAULT_LIGHT = '<a:lightRig rig="threePt" dir="t"/>'

function setCamera(
  f: PictureFormat,
  o: Extract<PictureOp, { op: 'camera' } | { op: 'cameraRotation' }>,
): void {
  let light = DEFAULT_LIGHT
  let prst = 'orthographicFront'
  let fov = ''
  const cam = child(f.scene3d, 'a:camera')
  const rig = child(f.scene3d, 'a:lightRig')
  if (rig) light = toXml(rig)
  if (cam && attr(cam, 'prst')) prst = attr(cam, 'prst')!
  let rot = ''
  if (o.op === 'cameraRotation') {
    const norm = (v: number) => round((((v % 360) + 360) % 360) * 60000)
    if (o.perspective <= 0) {
      prst = 'orthographicFront'
    } else {
      if (!prst.startsWith('perspective')) prst = 'perspectiveFront'
      fov = round(Math.min(o.perspective, 180) * 60000)
    }
    rot = `<a:rot lat="${norm(o.y)}" lon="${norm(o.x)}" rev="${norm(o.z)}"/>`
  } else {
    prst = o.preset && o.preset !== 'none' ? o.preset : 'orthographicFront'
  }
  const camXml =
    `<a:camera prst="${prst}"${fov ? ` fov="${fov}"` : ''}` + (rot ? `>${rot}</a:camera>` : '/>')
  if (prst === 'orthographicFront' && !rot && !f.sp3d && light === DEFAULT_LIGHT) {
    f.scene3d = null
    return
  }
  f.scene3d = parseEl(`<a:scene3d>${camXml}${light}</a:scene3d>`)
}

/** what the galleries highlight and the pane shows */
export interface PictureFormatState {
  sharpen: number
  bright: number
  contrast: number
  saturation: number
  temperature: number
  transparency: number
  /** recolor kind (presets.recolorXml), '' when none */
  recolor: string
  artistic: string
  geom: string
  hasLine: boolean
  lineWidthPt: number
  hasShadow: boolean
  hasGlow: boolean
  hasReflection: boolean
  hasSoftEdge: boolean
  hasBevel: boolean
  camera: string
  backgroundRemoved: boolean
}

export function pictureFormatState(f: PictureFormat | null | undefined): PictureFormatState {
  const st: PictureFormatState = {
    sharpen: 0,
    bright: 0,
    contrast: 0,
    saturation: 1,
    temperature: 6500,
    transparency: 0,
    recolor: '',
    artistic: 'none',
    geom: 'rect',
    hasLine: false,
    lineWidthPt: 0,
    hasShadow: false,
    hasGlow: false,
    hasReflection: false,
    hasSoftEdge: false,
    hasBevel: false,
    camera: '',
    backgroundRemoved: false,
  }
  if (!f) return st
  for (const e of f.imgEffects) {
    switch (local(e)) {
      case 'sharpenSoften':
        st.sharpen = num(e, 'amount', 0) / 100000
        break
      case 'brightnessContrast':
        st.bright = num(e, 'bright', 0) / 100000
        st.contrast = num(e, 'contrast', 0) / 100000
        break
      case 'saturation':
        st.saturation = num(e, 'sat', 100000) / 100000
        break
      case 'colorTemperature':
        st.temperature = num(e, 'colorTemp', 6500)
        break
      case 'backgroundRemoval':
        st.backgroundRemoved = true
        break
      default:
        st.artistic = local(e)
    }
  }
  for (const e of f.blipFx) {
    switch (local(e)) {
      case 'alphaModFix':
        st.transparency = 1 - num(e, 'amt', 100000) / 100000
        break
      case 'grayscl':
        st.recolor = 'grayscale'
        break
      case 'biLevel':
        st.recolor = `bw${Math.round(num(e, 'thresh', 50000) / 1000)}`
        break
      case 'lum':
        st.recolor = 'washout'
        break
      case 'duotone': {
        const [first] = e.c
        const scheme = e.c.find((k) => k.n === 'a:schemeClr')
        if (scheme) {
          st.recolor = `${first === scheme ? 'dark' : 'light'}:${attr(scheme, 'val')}`
        } else {
          const srgb = e.c.find((k) => k.n === 'a:srgbClr')
          const v = (attr(srgb, 'val') ?? '').toUpperCase()
          st.recolor = v === 'D9C3A5' ? 'sepia' : v ? `color:${v}` : 'duotone'
        }
        break
      }
    }
  }
  if (f.geom?.n === 'a:prstGeom') st.geom = attr(f.geom, 'prst') ?? 'rect'
  if (f.ln && !child(f.ln, 'a:noFill')) {
    st.hasLine = true
    st.lineWidthPt = num(f.ln, 'w', 9525) / 12700
  }
  const list = f.effectLst
  st.hasShadow = !!(
    child(list, 'a:outerShdw') ||
    child(list, 'a:innerShdw') ||
    child(list, 'a:prstShdw')
  )
  st.hasGlow = !!child(list, 'a:glow')
  st.hasReflection = !!child(list, 'a:reflection')
  st.hasSoftEdge = !!child(list, 'a:softEdge')
  st.hasBevel = !!child(f.sp3d, 'a:bevelT')
  st.camera = attr(child(f.scene3d, 'a:camera'), 'prst') ?? ''
  return st
}

/** the picture has formatting the plain <img> + CSS path cannot show */
export function needsEffectRendering(f: PictureFormat | null | undefined): boolean {
  if (!f) return false
  if (f.effectLst?.c.length || child(f.sp3d, 'a:bevelT') || child(f.sp3d, 'a:bevelB')) return true
  if (f.geom && !(f.geom.n === 'a:prstGeom' && attr(f.geom, 'prst') === 'rect')) return true
  const cam = child(f.scene3d, 'a:camera')
  if (
    cam &&
    (child(cam, 'a:rot') ||
      !/^(orthographicFront|perspectiveFront|)$/.test(attr(cam, 'prst') ?? ''))
  )
    return true
  if (
    f.ln &&
    !child(f.ln, 'a:noFill') &&
    (child(f.ln, 'a:prstDash') || attr(f.ln, 'cmpd') || !child(f.ln, 'a:solidFill'))
  )
    return true
  return f.blipFx.some((e) => !['a:lum', 'a:grayscl', 'a:biLevel'].includes(e.n))
}

/** the values the Format Picture pane edits, read from the formatting */
export interface PictureFormatDetails {
  line: { color: string; widthPt: number; dash: string } | null
  shadow: {
    kind: 'outer' | 'inner'
    color: string
    /** % */
    transparency: number
    /** % */
    size: number
    /** pt */
    blur: number
    /** degrees */
    angle: number
    /** pt */
    distance: number
  } | null
  glow: { color: string; sizePt: number; transparency: number } | null
  softEdgePt: number
  reflection: { transparency: number; size: number; distancePt: number; blurPt: number } | null
  bevel: { preset: string; widthPt: number; heightPt: number } | null
  rotation: { x: number; y: number; z: number; perspective: number }
}

const pt = (emu: number) => Math.round((emu / 12700) * 10) / 10
const deg = (v: number) => Math.round(v / 60000)

export function pictureFormatDetails(
  f: PictureFormat | null | undefined,
  scheme: Record<string, string>,
): PictureFormatDetails {
  const hexOf = (e: FxEl | undefined, fallback: string) => {
    const c = firstColor(e, scheme)
    return c ? rgbaHex(c) : fallback
  }
  const alphaPct = (e: FxEl | undefined) => {
    const c = firstColor(e, scheme)
    return c ? Math.round((1 - c.a) * 100) : 0
  }
  const out: PictureFormatDetails = {
    line: null,
    shadow: null,
    glow: null,
    softEdgePt: 0,
    reflection: null,
    bevel: null,
    rotation: { x: 0, y: 0, z: 0, perspective: 0 },
  }
  if (!f) return out
  if (f.ln && !child(f.ln, 'a:noFill')) {
    out.line = {
      color: hexOf(child(f.ln, 'a:solidFill'), '000000'),
      widthPt: pt(num(f.ln, 'w', 9525)),
      dash: attr(child(f.ln, 'a:prstDash'), 'val') ?? 'solid',
    }
  }
  const list = f.effectLst
  const sh = child(list, 'a:outerShdw') ?? child(list, 'a:innerShdw')
  if (sh) {
    out.shadow = {
      kind: sh.n === 'a:innerShdw' ? 'inner' : 'outer',
      color: hexOf(sh, '000000'),
      transparency: alphaPct(sh),
      size: Math.round(num(sh, 'sx', 100000) / 1000),
      blur: pt(num(sh, 'blurRad', 0)),
      angle: deg(num(sh, 'dir', 0)),
      distance: pt(num(sh, 'dist', 0)),
    }
  }
  const glow = child(list, 'a:glow')
  if (glow) {
    out.glow = {
      color: hexOf(glow, '4472C4'),
      sizePt: pt(num(glow, 'rad', 0)),
      transparency: alphaPct(glow),
    }
  }
  out.softEdgePt = pt(num(child(list, 'a:softEdge'), 'rad', 0))
  const refl = child(list, 'a:reflection')
  if (refl) {
    out.reflection = {
      transparency: Math.round(100 - num(refl, 'stA', 100000) / 1000),
      size: Math.round(num(refl, 'endPos', 100000) / 1000),
      distancePt: pt(num(refl, 'dist', 0)),
      blurPt: pt(num(refl, 'blurRad', 0)),
    }
  }
  const bevel = child(f.sp3d, 'a:bevelT')
  if (bevel) {
    out.bevel = {
      preset: attr(bevel, 'prst') ?? 'circle',
      widthPt: pt(num(bevel, 'w', 76200)),
      heightPt: pt(num(bevel, 'h', 76200)),
    }
  }
  const cam = child(f.scene3d, 'a:camera')
  const rot = child(cam, 'a:rot')
  if (rot) {
    out.rotation = {
      x: deg(num(rot, 'lon', 0)),
      y: deg(num(rot, 'lat', 0)),
      z: deg(num(rot, 'rev', 0)),
      perspective: 0,
    }
  }
  if ((attr(cam, 'prst') ?? '').startsWith('perspective'))
    out.rotation.perspective = deg(num(cam, 'fov', 2700000))
  return out
}
