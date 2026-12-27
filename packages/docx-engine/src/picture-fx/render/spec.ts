/**
 * Everything needed to draw one picture as the format specifies, read from its
 * PictureFormat plus the frame (extent, rotation, flips, crop).
 */
import { attr, child, children, local, num, type FxEl } from '../el'
import { firstColor, parseColor, type Rgba } from '../color'
import type { PictureFormat } from '../format'
import type { Img } from './img'

export interface BlipFx {
  kind: string
  num: Record<string, number>
  colors: Rgba[]
}

export interface Line {
  /** EMU */
  w: number
  color: Rgba
  cap: string
  join: string
  align: string
  dash: string
  cmpd: string
}

export interface Shadow {
  blur: number
  dist: number
  dir: number
  sx: number
  sy: number
  kx: number
  ky: number
  algn: string
  color: Rgba
  rotWithShape: boolean
}

export interface Glow {
  rad: number
  color: Rgba
}

export interface Reflection {
  blur: number
  stA: number
  stPos: number
  endA: number
  endPos: number
  dist: number
  dir: number
  fadeDir: number
  sx: number
  sy: number
  kx: number
  ky: number
  algn: string
  rotWithShape: boolean
}

export interface Bevel {
  w: number
  h: number
  prst: string
}

export interface Scene {
  camera: string
  lightRig: string
  lightDir: string
  /** 60000ths of a degree */
  lightRev: number
  hasCamRot: boolean
  camLat: number
  camLon: number
  camRev: number
  fov: number
}

export interface Spec {
  src: Img
  cropL: number
  cropT: number
  cropR: number
  cropB: number
  /** EMU */
  extW: number
  extH: number
  /** degrees clockwise */
  rot: number
  flipH: boolean
  flipV: boolean
  geom: string
  adj: Record<string, number>
  blipFx: BlipFx[]
  line: Line | null
  softEdge: number
  glow: Glow | null
  outer: Shadow | null
  inner: Shadow | null
  refl: Reflection | null
  bevelT: Bevel | null
  bevelB: Bevel | null
  material: string
  contourW: number
  contourColor: Rgba
  extrusionH: number
  extrusionColor: Rgba
  scene: Scene
}

export interface FrameInfo {
  /** EMU */
  extW: number
  extH: number
  /** degrees clockwise */
  rot?: number
  flipH?: boolean
  flipV?: boolean
  /** srcRect fractions */
  crop?: { l: number; t: number; r: number; b: number }
}

const BLACK: Rgba = { r: 0, g: 0, b: 0, a: 1 }
const NONE: Rgba = { r: 0, g: 0, b: 0, a: 0 }

function numAttrs(e: FxEl): Record<string, number> {
  const m: Record<string, number> = {}
  for (const [k, v] of e.a) {
    const n = Number(v)
    if (v !== '' && Number.isFinite(n)) m[k] = n
  }
  return m
}

const boolAttr = (e: FxEl, name: string, def: boolean): boolean => {
  const v = attr(e, name)
  return v === undefined ? def : v === '1' || v === 'true'
}

function parseLine(ln: FxEl | null, scheme: Record<string, string>): Line | null {
  if (!ln || child(ln, 'a:noFill')) return null
  const sf = child(ln, 'a:solidFill')
  // gradient and pattern outlines are left to the regular renderer
  if (!sf) return null
  return {
    w: num(ln, 'w', 9525),
    color: firstColor(sf, scheme) ?? BLACK,
    cap: attr(ln, 'cap') ?? '',
    align: attr(ln, 'algn') ?? '',
    cmpd: attr(ln, 'cmpd') ?? '',
    dash: attr(child(ln, 'a:prstDash'), 'val') ?? '',
    join: child(ln, 'a:round')
      ? 'round'
      : child(ln, 'a:bevel')
        ? 'bevel'
        : child(ln, 'a:miter')
          ? 'miter'
          : '',
  }
}

function parseShadow(e: FxEl, scheme: Record<string, string>): Shadow {
  return {
    blur: num(e, 'blurRad', 0),
    dist: num(e, 'dist', 0),
    dir: num(e, 'dir', 0),
    sx: num(e, 'sx', 100000),
    sy: num(e, 'sy', 100000),
    kx: num(e, 'kx', 0),
    ky: num(e, 'ky', 0),
    algn: attr(e, 'algn') || 'b',
    rotWithShape: boolAttr(e, 'rotWithShape', true),
    color: firstColor(e, scheme) ?? BLACK,
  }
}

export interface BuildOptions {
  /**
   * apply the a14 picture corrections/artistic effects: true when src is the
   * original picture (the imgLayer), false when it is the rendered blip
   */
  withImgEffects: boolean
}

export function buildSpec(
  src: Img,
  f: PictureFormat,
  frame: FrameInfo,
  scheme: Record<string, string>,
  opts: BuildOptions,
): Spec {
  const s: Spec = {
    src,
    cropL: frame.crop?.l ?? 0,
    cropT: frame.crop?.t ?? 0,
    cropR: frame.crop?.r ?? 0,
    cropB: frame.crop?.b ?? 0,
    extW: frame.extW,
    extH: frame.extH,
    rot: frame.rot ?? 0,
    flipH: !!frame.flipH,
    flipV: !!frame.flipV,
    geom: 'rect',
    adj: {},
    blipFx: [],
    line: parseLine(f.ln, scheme),
    softEdge: 0,
    glow: null,
    outer: null,
    inner: null,
    refl: null,
    bevelT: null,
    bevelB: null,
    material: '',
    contourW: 0,
    contourColor: NONE,
    extrusionH: 0,
    extrusionColor: NONE,
    scene: {
      camera: '',
      lightRig: '',
      lightDir: '',
      lightRev: 0,
      hasCamRot: false,
      camLat: 0,
      camLon: 0,
      camRev: 0,
      fov: 0,
    },
  }
  if (f.geom?.n === 'a:prstGeom') {
    s.geom = attr(f.geom, 'prst') ?? 'rect'
    for (const gd of children(child(f.geom, 'a:avLst'), 'a:gd')) {
      const m = /^val\s+(-?\d+(?:\.\d+)?)$/.exec((attr(gd, 'fmla') ?? '').trim())
      if (m) s.adj[attr(gd, 'name') ?? ''] = Number(m[1])
    }
  }
  for (const e of f.effectLst?.c ?? []) {
    switch (local(e)) {
      case 'outerShdw':
        s.outer = parseShadow(e, scheme)
        break
      case 'innerShdw':
        s.inner = parseShadow(e, scheme)
        break
      case 'prstShdw': {
        const sh = parseShadow(e, scheme)
        sh.blur = 0
        s.outer = sh
        break
      }
      case 'glow':
        s.glow = { rad: num(e, 'rad', 0), color: firstColor(e, scheme) ?? NONE }
        break
      case 'softEdge':
        s.softEdge = num(e, 'rad', 0)
        break
      case 'reflection':
        s.refl = {
          blur: num(e, 'blurRad', 0),
          stA: num(e, 'stA', 100000),
          stPos: num(e, 'stPos', 0),
          endA: num(e, 'endA', 0),
          endPos: num(e, 'endPos', 100000),
          dist: num(e, 'dist', 0),
          dir: num(e, 'dir', 5400000),
          fadeDir: num(e, 'fadeDir', 5400000),
          sx: num(e, 'sx', 100000),
          sy: num(e, 'sy', 100000),
          kx: num(e, 'kx', 0),
          ky: num(e, 'ky', 0),
          algn: attr(e, 'algn') ?? '',
          rotWithShape: boolAttr(e, 'rotWithShape', true),
        }
        break
    }
  }
  const cam = child(f.scene3d, 'a:camera')
  if (cam) {
    s.scene.camera = attr(cam, 'prst') ?? ''
    s.scene.fov = num(cam, 'fov', 0)
    const r = child(cam, 'a:rot')
    if (r) {
      s.scene.hasCamRot = true
      s.scene.camLat = num(r, 'lat', 0)
      s.scene.camLon = num(r, 'lon', 0)
      s.scene.camRev = num(r, 'rev', 0)
    }
  }
  const rig = child(f.scene3d, 'a:lightRig')
  if (rig) {
    s.scene.lightRig = attr(rig, 'rig') ?? ''
    s.scene.lightDir = attr(rig, 'dir') ?? ''
    s.scene.lightRev = num(child(rig, 'a:rot'), 'rev', 0)
  }
  if (f.sp3d) {
    const s3 = f.sp3d
    s.material = attr(s3, 'prstMaterial') ?? ''
    s.contourW = num(s3, 'contourW', 0)
    s.extrusionH = num(s3, 'extrusionH', 0)
    const bevel = (b: FxEl | undefined): Bevel | null =>
      b ? { w: num(b, 'w', 76200), h: num(b, 'h', 76200), prst: attr(b, 'prst') ?? '' } : null
    s.bevelT = bevel(child(s3, 'a:bevelT'))
    s.bevelB = bevel(child(s3, 'a:bevelB'))
    s.extrusionColor = firstColor(child(s3, 'a:extrusionClr'), scheme) ?? NONE
    s.contourColor = firstColor(child(s3, 'a:contourClr'), scheme) ?? NONE
  }
  if (opts.withImgEffects) {
    for (const e of f.imgEffects) s.blipFx.push({ kind: local(e), num: numAttrs(e), colors: [] })
  }
  for (const e of f.blipFx) {
    const bf: BlipFx = { kind: local(e), num: numAttrs(e), colors: [] }
    switch (bf.kind) {
      case 'duotone':
        for (const c of e.c) {
          const col = parseColor(c, scheme)
          if (col) bf.colors.push(col)
        }
        break
      case 'clrChange': {
        const from = firstColor(child(e, 'a:clrFrom'), scheme)
        const to = firstColor(child(e, 'a:clrTo'), scheme)
        if (from) bf.colors.push(from)
        if (to) bf.colors.push(to)
        bf.num.useA = attr(e, 'useA') === '0' ? 0 : 1
        break
      }
      case 'clrRepl': {
        const c = firstColor(e, scheme)
        if (c) bf.colors.push(c)
        break
      }
    }
    s.blipFx.push(bf)
  }
  return s
}
