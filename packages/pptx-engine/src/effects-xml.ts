/**
 * XML for DrawingML effects: the children of <a:effectLst>, and <a:scene3d> / <a:sp3d>.
 * Shared by the shape properties (p:spPr), run properties (a:rPr) and text body (a:bodyPr).
 */
import { topLevelChildren } from './generate'
import type { Scene3D } from './types'

export interface ShadowPatch {
  color: string
  blurRad: number
  dist: number
  dirDeg: number
  inner?: boolean
  sx?: number
  sy?: number
  kxDeg?: number
  kyDeg?: number
  algn?: string
  /** black written as <a:prstClr val="black">, the way PowerPoint's shadow gallery names it */
  blackAsPreset?: boolean
  /** outer shadow only: true leaves rotWithShape out (it turns with the shape), as PowerPoint's presets do */
  rotWithShape?: boolean
}

export interface GlowPatch {
  /** #RRGGBB(AA); with `scheme` it is that theme colour as the deck has it, before the saturation */
  color: string
  radius: number
  /** theme colour name (accent1…): written as a:schemeClr with PowerPoint's satMod 175% */
  scheme?: string
}

export interface ReflectionPatch {
  blurRad: number
  startA: number
  endPos: number
  dist: number
  /** opacity where the reflection ends (0..1); 0.003 when left out, 0 writes no endA */
  endA?: number
}

/** The saturation PowerPoint's glow gallery puts on a theme colour */
export const GLOW_SAT_MOD = 175000

/** Angles in 60,000ths of a degree, as the file has them */
export interface Rot3d {
  lat: number
  lon: number
  rev: number
}

/** The 3-D part of an effects patch; null clears, undefined leaves untouched. */
export interface Shape3dPatch {
  /** <a:scene3d><a:camera prst>; null is the flat camera (orthographicFront) */
  camera?: { prst: string; rot?: Rot3d; fov?: number } | null
  /** <a:scene3d><a:lightRig rig dir>; null is the three-point rig a scene starts with */
  lightRig?: { rig: string; dir?: string; rot?: Rot3d } | null
  /** <a:sp3d><a:bevelT>: ST_BevelPresetType with width/height in EMU (76200 each when left out) */
  bevel?: { prst: string; w?: number; h?: number } | null
  /** <a:sp3d><a:bevelB>, the same way */
  bevelBottom?: { prst: string; w?: number; h?: number } | null
  /** <a:sp3d prstMaterial>; null goes back to the default (warmMatte) */
  material?: string | null
  /** <a:sp3d extrusionH> (EMU); null or 0 is no depth */
  extrusion?: number | null
  /** <a:sp3d><a:extrusionClr> (#RRGGBB); null leaves the walls the shape's own colour */
  extrusionColor?: string | null
  /** <a:sp3d contourW> with <a:contourClr>; a width of 0 writes the colour alone; null removes both */
  contour?: { w: number; color: string } | null
}

export const SHAPE_3D_KEYS = [
  'camera',
  'lightRig',
  'bevel',
  'bevelBottom',
  'material',
  'extrusion',
  'extrusionColor',
  'contour',
] as const

export const has3dPatch = (p: Shape3dPatch): boolean =>
  SHAPE_3D_KEYS.some((k) => p[k] !== undefined)

/**
 * An alpha byte in 1000ths of a percent. A byte that is a whole percent rounded to 255ths
 * goes back to that percent, so a preset's 30% is written 30000 and not 30196.
 */
function alphaOfByte(byte: number): number {
  const pct = Math.round((byte / 255) * 100)
  return Math.round((pct / 100) * 255) === byte ? pct * 1000 : Math.round((byte / 255) * 100000)
}

/** #RRGGBB / #RRGGBBAA → <a:srgbClr> (alpha channel becomes an <a:alpha> child in 1000ths of a percent). */
export function effectColorXml(hex: string): string {
  const t = (hex ?? '').trim()
  const m = /^#?([0-9a-fA-F]{6})([0-9a-fA-F]{2})?$/.exec(t)
  const val = (m?.[1] ?? '000000').toUpperCase()
  const alpha = m?.[2] != null ? alphaOfByte(parseInt(m[2], 16)) : 100000
  return alpha < 100000
    ? `<a:srgbClr val="${val}"><a:alpha val="${alpha}"/></a:srgbClr>`
    : `<a:srgbClr val="${val}"/>`
}

/** ECMA-376 effectLst child order (children must be re-emitted in schema order). */
const EFFECT_ORDER = [
  'blur',
  'fillOverlay',
  'glow',
  'innerShdw',
  'outerShdw',
  'prstShdw',
  'reflection',
  'softEdge',
]

export interface EffectLstPatch {
  shadow?: ShadowPatch | null
  glow?: GlowPatch | null
  reflection?: ReflectionPatch | null
  softEdge?: number | null
}

/**
 * The children of an <a:effectLst> after a patch: touched effects are rewritten, the
 * rest keep their bytes, and all are re-emitted in schema order. '' when none is left.
 */
export function patchEffectLstInner(lstInner: string | undefined, patch: EffectLstPatch): string {
  const children = new Map<string, string>()
  if (lstInner) {
    const childRe = /<a:(\w+)\b(?:[^>]*?\/>|[^>]*>[\s\S]*?<\/a:\1>)/g
    for (let m = childRe.exec(lstInner); m; m = childRe.exec(lstInner)) children.set(m[1]!, m[0])
  }
  if (patch.shadow !== undefined) {
    children.delete('outerShdw')
    children.delete('innerShdw')
    children.delete('prstShdw')
    if (patch.shadow !== null) {
      const s = patch.shadow
      const dir = Math.round((((s.dirDeg % 360) + 360) % 360) * 60000)
      // PowerPoint leaves the defaults out: no blur, no distance, direction 0
      const base = [
        s.blurRad ? ` blurRad="${Math.max(0, Math.round(s.blurRad))}"` : '',
        s.dist ? ` dist="${Math.max(0, Math.round(s.dist))}"` : '',
        dir ? ` dir="${dir}"` : '',
      ].join('')
      const srgb = effectColorXml(s.color)
      const clr =
        s.blackAsPreset && srgb.startsWith('<a:srgbClr val="000000"')
          ? srgb
              .replace(/a:srgbClr val="000000"/, 'a:prstClr val="black"')
              .replace(/srgbClr>$/, 'prstClr>')
          : srgb
      if (s.inner) {
        children.set('innerShdw', `<a:innerShdw${base}>${clr}</a:innerShdw>`)
      } else {
        // CT_OuterShadowEffect attribute order: blurRad dist dir sx sy kx ky algn rotWithShape
        const persp = [
          s.sx != null && s.sx !== 1 ? ` sx="${Math.round(s.sx * 100000)}"` : '',
          s.sy != null && s.sy !== 1 ? ` sy="${Math.round(s.sy * 100000)}"` : '',
          s.kxDeg ? ` kx="${Math.round(s.kxDeg * 60000)}"` : '',
          s.kyDeg ? ` ky="${Math.round(s.kyDeg * 60000)}"` : '',
          s.algn ? ` algn="${s.algn}"` : '',
        ].join('')
        children.set(
          'outerShdw',
          `<a:outerShdw${base}${persp}${s.rotWithShape ? '' : ' rotWithShape="0"'}>${clr}</a:outerShdw>`,
        )
      }
    }
  }
  if (patch.glow !== undefined) {
    if (patch.glow === null) children.delete('glow')
    else {
      const g = patch.glow
      const rad = Math.max(0, Math.round(g.radius))
      const srgb = effectColorXml(g.color)
      // the theme colour keeps the alpha, after the saturation as PowerPoint orders them
      const clr =
        g.scheme && NAME_RE.test(g.scheme)
          ? `<a:schemeClr val="${g.scheme}"><a:satMod val="${GLOW_SAT_MOD}"/>${/<a:alpha [^>]*\/>/.exec(srgb)?.[0] ?? ''}</a:schemeClr>`
          : srgb
      children.set('glow', `<a:glow rad="${rad}">${clr}</a:glow>`)
    }
  }
  if (patch.reflection !== undefined) {
    if (patch.reflection === null) children.delete('reflection')
    else {
      const r = patch.reflection
      // CT_ReflectionEffect attr order: blurRad stA … endA endPos dist dir … sy … algn rotWithShape.
      // sy=-100% is the vertical flip; endA is 0.3% in most of PowerPoint's presets.
      const endA = Math.max(0, Math.min(100000, Math.round((r.endA ?? 0.003) * 100000)))
      const attrs = [
        r.blurRad ? ` blurRad="${Math.max(0, Math.round(r.blurRad))}"` : '',
        ` stA="${Math.max(0, Math.min(100000, Math.round(r.startA * 100000)))}"`,
        endA ? ` endA="${endA}"` : '',
        ` endPos="${Math.max(0, Math.min(100000, Math.round(r.endPos * 100000)))}"`,
        r.dist ? ` dist="${Math.max(0, Math.round(r.dist))}"` : '',
        ' dir="5400000" sy="-100000" algn="bl" rotWithShape="0"',
      ].join('')
      children.set('reflection', `<a:reflection${attrs}/>`)
    }
  }
  if (patch.softEdge !== undefined) {
    if (patch.softEdge === null) children.delete('softEdge')
    else children.set('softEdge', `<a:softEdge rad="${Math.max(0, Math.round(patch.softEdge))}"/>`)
  }
  return [...children.entries()]
    .sort(
      (a, b) =>
        (EFFECT_ORDER.indexOf(a[0]) + 1 || EFFECT_ORDER.length + 1) -
        (EFFECT_ORDER.indexOf(b[0]) + 1 || EFFECT_ORDER.length + 1),
    )
    .map(([, frag]) => frag)
    .join('')
}

const NAME_RE = /^[A-Za-z0-9]+$/

const DEFAULT_CAMERA = '<a:camera prst="orthographicFront"/>'
const DEFAULT_RIG = '<a:lightRig rig="threePt" dir="t"/>'

/**
 * The scene a shape gets with its first bevel or depth: the front camera and the
 * three-point rig, neither with a rotation stated. PowerPoint drops that scene with the
 * last of the 3-D shape; any other scene (a preset's camera with its rotation of zero, a
 * rig of its own) stays, over an empty <a:sp3d/>. The file and the model ask this alike.
 */
export function isDefaultScene(s: {
  cameraPreset: string
  cameraRot?: Rot3d
  cameraFov?: number
  lightRig?: string
  lightDir?: string
  lightRot?: Rot3d
}): boolean {
  return (
    s.cameraPreset === 'orthographicFront' &&
    !s.cameraRot &&
    !s.cameraFov &&
    (s.lightRig ?? 'threePt') === 'threePt' &&
    (s.lightDir ?? 't') === 't' &&
    !s.lightRot
  )
}

const rotXml = (r: Rot3d) =>
  `<a:rot lat="${Math.round(r.lat)}" lon="${Math.round(r.lon)}" rev="${Math.round(r.rev)}"/>`

function split(xml: string): { open: string; kids: Array<{ name: string; xml: string }> } {
  const openEnd = xml.indexOf('>') + 1
  if (xml.endsWith('/>') && openEnd === xml.length) {
    return { open: xml.slice(0, -2).trimEnd() + '>', kids: [] }
  }
  const innerEnd = xml.lastIndexOf('</')
  return {
    open: xml.slice(0, openEnd),
    kids: topLevelChildren(xml, openEnd, innerEnd).map((c) => ({
      name: c.name,
      xml: xml.slice(c.start, c.end),
    })),
  }
}

function setAttr(open: string, name: string, value: string | null): string {
  const cleared = open.replace(new RegExp(`\\s+${name}="[^"]*"`), '')
  return value == null ? cleared : cleared.replace(/>$/, ` ${name}="${value}">`)
}

const SP3D_ATTR_ORDER = ['z', 'extrusionH', 'contourW', 'prstMaterial']
const SP3D_CHILD_ORDER = ['a:bevelT', 'a:bevelB', 'a:extrusionClr', 'a:contourClr', 'a:extLst']

/**
 * <a:scene3d> and <a:sp3d> after a patch, as PowerPoint pairs them: a shape with an
 * sp3d always has a scene3d (flat camera, three-point rig when it had none), and a flat
 * camera with nothing left in sp3d drops both. Untouched parts keep their bytes.
 */
export function patch3dXml(
  scene3dXml: string | undefined,
  sp3dXml: string | undefined,
  patch: Shape3dPatch,
): { scene3d: string; sp3d: string } {
  const scene = scene3dXml ? split(scene3dXml) : { open: '<a:scene3d>', kids: [] }
  let camera = scene.kids.find((k) => k.name === 'a:camera')?.xml
  let rig = scene.kids.find((k) => k.name === 'a:lightRig')?.xml
  const sceneRest = scene.kids
    .filter((k) => k.name !== 'a:camera' && k.name !== 'a:lightRig')
    .map((k) => k.xml)
    .join('')
  if (patch.camera !== undefined) {
    const c = patch.camera
    const fov = c?.fov ? ` fov="${Math.max(0, Math.round(c.fov))}"` : ''
    camera =
      c && NAME_RE.test(c.prst)
        ? c.rot
          ? `<a:camera prst="${c.prst}"${fov}>${rotXml(c.rot)}</a:camera>`
          : `<a:camera prst="${c.prst}"${fov}/>`
        : DEFAULT_CAMERA
  }
  if (patch.lightRig === null) rig = DEFAULT_RIG
  else if (patch.lightRig && NAME_RE.test(patch.lightRig.rig)) {
    const l = patch.lightRig
    const dir = l.dir && NAME_RE.test(l.dir) ? l.dir : 't'
    rig = l.rot
      ? `<a:lightRig rig="${l.rig}" dir="${dir}">${rotXml(l.rot)}</a:lightRig>`
      : `<a:lightRig rig="${l.rig}" dir="${dir}"/>`
  }

  const sp = sp3dXml ? split(sp3dXml) : { open: '<a:sp3d>', kids: [] }
  let open = sp.open
  const kids = new Map(sp.kids.map((k) => [k.name, k.xml]))
  for (const [tag, b] of [
    ['a:bevelT', patch.bevel],
    ['a:bevelB', patch.bevelBottom],
  ] as const) {
    if (b === undefined) continue
    if (!b || !NAME_RE.test(b.prst)) kids.delete(tag)
    else {
      const w = Math.max(0, Math.round(b.w ?? 76200))
      const h = Math.max(0, Math.round(b.h ?? 76200))
      kids.set(
        tag,
        `<${tag}${w !== 76200 ? ` w="${w}"` : ''}${h !== 76200 ? ` h="${h}"` : ''}${
          b.prst !== 'circle' ? ` prst="${b.prst}"` : ''
        }/>`,
      )
    }
  }
  if (patch.material !== undefined) {
    open = setAttr(
      open,
      'prstMaterial',
      patch.material && NAME_RE.test(patch.material) ? patch.material : null,
    )
  }
  if (patch.extrusion !== undefined) {
    const d = Math.max(0, Math.round(patch.extrusion ?? 0))
    open = setAttr(open, 'extrusionH', d ? String(d) : null)
  }
  if (patch.extrusionColor !== undefined) {
    if (patch.extrusionColor)
      kids.set(
        'a:extrusionClr',
        `<a:extrusionClr>${effectColorXml(patch.extrusionColor)}</a:extrusionClr>`,
      )
    else kids.delete('a:extrusionClr')
  }
  if (patch.contour !== undefined) {
    const w = Math.max(0, Math.round(patch.contour?.w ?? 0))
    open = setAttr(open, 'contourW', w ? String(w) : null)
    if (patch.contour)
      kids.set(
        'a:contourClr',
        `<a:contourClr>${effectColorXml(patch.contour!.color)}</a:contourClr>`,
      )
    else kids.delete('a:contourClr')
  }
  // attributes back in schema order
  const attrs = [...open.matchAll(/\s+([\w:]+)="([^"]*)"/g)].map((m) => [m[1]!, m[2]!] as const)
  attrs.sort(
    (a, b) => (SP3D_ATTR_ORDER.indexOf(a[0]) + 1 || 99) - (SP3D_ATTR_ORDER.indexOf(b[0]) + 1 || 99),
  )
  const spInner = [...kids.entries()]
    .sort(
      (a, b) =>
        (SP3D_CHILD_ORDER.indexOf(a[0]) + 1 || 99) - (SP3D_CHILD_ORDER.indexOf(b[0]) + 1 || 99),
    )
    .map(([, x]) => x)
    .join('')
  const spOpen = `<a:sp3d${attrs.map(([n, v]) => ` ${n}="${v}"`).join('')}`
  const sp3d = spInner ? `${spOpen}>${spInner}</a:sp3d>` : attrs.length ? `${spOpen}/>` : ''

  const cam = camera ?? DEFAULT_CAMERA
  const light = rig ?? DEFAULT_RIG
  const attr = (xml: string, name: string) =>
    new RegExp(`\\s${name}="([^"]*)"`).exec(xml.slice(0, xml.indexOf('>')))?.[1]
  const rotOf = (xml: string): Rot3d | undefined => {
    const tag = /<a:rot\b[^>]*>/.exec(xml)?.[0]
    const n = (name: string) => Number(attr(tag ?? '', name) ?? 0)
    return tag ? { lat: n('lat'), lon: n('lon'), rev: n('rev') } : undefined
  }
  const fov = attr(cam, 'fov')
  const dflt = isDefaultScene({
    cameraPreset: attr(cam, 'prst') ?? '',
    cameraRot: rotOf(cam),
    ...(fov ? { cameraFov: Number(fov) } : {}),
    lightRig: attr(light, 'rig'),
    lightDir: attr(light, 'dir'),
    lightRot: rotOf(light),
  })
  if (dflt && !sp3d && !sceneRest) return { scene3d: '', sp3d: '' }
  return {
    scene3d: `${scene.open}${cam}${light}${sceneRest}</a:scene3d>`,
    // the 3-D shape emptied under a scene that stays is left as an empty element
    sp3d: sp3d || (sp3dXml ? '<a:sp3d/>' : ''),
  }
}

/** The parsed scene after the same patch (what a reopen reads back), undefined when none is left. */
export function patchScene3dModel(
  cur: Scene3D | undefined,
  patch: Shape3dPatch,
): Scene3D | undefined {
  const next: Scene3D = cur
    ? { ...cur }
    : { cameraPreset: 'orthographicFront', lightRig: 'threePt', lightDir: 't' }
  if (patch.camera !== undefined) {
    next.cameraPreset = patch.camera?.prst ?? 'orthographicFront'
    if (patch.camera?.rot) next.cameraRot = { ...patch.camera.rot }
    else delete next.cameraRot
    if (patch.camera?.fov) next.cameraFov = patch.camera.fov
    else delete next.cameraFov
  }
  if (patch.lightRig === null) {
    next.lightRig = 'threePt'
    next.lightDir = 't'
    delete next.lightRot
  } else if (patch.lightRig) {
    next.lightRig = patch.lightRig.rig
    next.lightDir = patch.lightRig.dir ?? 't'
    if (patch.lightRig.rot) next.lightRot = { ...patch.lightRig.rot }
    else delete next.lightRot
  }
  if (patch.bevel !== undefined) {
    if (patch.bevel)
      next.bevelTop = {
        wEmu: Math.max(0, Math.round(patch.bevel.w ?? 76200)),
        hEmu: Math.max(0, Math.round(patch.bevel.h ?? 76200)),
        preset: patch.bevel.prst,
      }
    else delete next.bevelTop
  }
  if (patch.bevelBottom !== undefined) {
    if (patch.bevelBottom)
      next.bevelBottom = {
        wEmu: Math.max(0, Math.round(patch.bevelBottom.w ?? 76200)),
        hEmu: Math.max(0, Math.round(patch.bevelBottom.h ?? 76200)),
        preset: patch.bevelBottom.prst,
      }
    else delete next.bevelBottom
  }
  if (patch.material !== undefined) {
    if (patch.material) next.material = patch.material
    else delete next.material
  }
  if (patch.extrusion !== undefined) {
    if (patch.extrusion) next.extrusionEmu = Math.max(0, Math.round(patch.extrusion))
    else delete next.extrusionEmu
  }
  if (patch.extrusionColor !== undefined) {
    if (patch.extrusionColor) next.extrusionColor = patch.extrusionColor
    else delete next.extrusionColor
  }
  if (patch.contour !== undefined) {
    // a width of 0 leaves only the colour in the file: nothing is drawn, the colour is kept
    const w = Math.max(0, Math.round(patch.contour?.w ?? 0))
    if (patch.contour) next.contour = { wEmu: w, color: patch.contour.color }
    else delete next.contour
  }
  const flat = isDefaultScene(next)
  const has3d =
    next.bevelTop ||
    next.bevelBottom ||
    next.material ||
    next.extrusionEmu ||
    next.zEmu ||
    next.extrusionColor ||
    next.contour
  // a contour colour alone keeps the sp3d in the file
  return flat && !has3d && !patch.contour ? undefined : next
}
