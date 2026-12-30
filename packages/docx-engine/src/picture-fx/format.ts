/**
 * Picture formatting as stored in the DOCX part: the formatting children of the
 * picture's pic:spPr, the colour elements of its a:blip, and the a14 picture
 * corrections / artistic effects with the original picture they apply to.
 *
 * The parts are kept as XML element trees, so formatting this editor does
 * not draw or edit still round-trips untouched.
 */
import {
  attr,
  child,
  children,
  clone,
  el,
  find,
  insertOrdered,
  parseEl,
  removeAll,
  toXml,
  type FxEl,
} from './el'

export interface PictureFormat {
  /** a:prstGeom or a:custGeom; null = rectangle */
  geom: FxEl | null
  ln: FxEl | null
  effectLst: FxEl | null
  scene3d: FxEl | null
  sp3d: FxEl | null
  /** colour elements of a:blip, in order (lum, duotone, alphaModFix…), extLst excluded */
  blipFx: FxEl[]
  /**
   * Corrections and artistic effects (a14:imgEffect children, in
   * order). The picture as it looks after them is kept in the blip and the
   * picture they started from in the layer.
   */
  imgEffects: FxEl[]
  /** r:embed of a14:imgLayer: the picture before imgEffects ('' when none) */
  layerEmbed: string
}

export const EMPTY_PICTURE_FORMAT: PictureFormat = {
  geom: null,
  ln: null,
  effectLst: null,
  scene3d: null,
  sp3d: null,
  blipFx: [],
  imgEffects: [],
  layerEmbed: '',
}

/** schema order of pic:spPr children */
export const SPPR_ORDER = [
  'a:xfrm',
  'a:custGeom',
  'a:prstGeom',
  'a:noFill',
  'a:solidFill',
  'a:gradFill',
  'a:blipFill',
  'a:pattFill',
  'a:grpFill',
  'a:ln',
  'a:effectLst',
  'a:effectDag',
  'a:scene3d',
  'a:sp3d',
  'a:extLst',
] as const

/** schema order of a:effectLst children */
export const EFFECT_ORDER = [
  'a:blur',
  'a:fillOverlay',
  'a:glow',
  'a:innerShdw',
  'a:outerShdw',
  'a:prstShdw',
  'a:reflection',
  'a:softEdge',
] as const

const A14_NS = 'http://schemas.microsoft.com/office/drawing/2010/main'
const IMG_PROPS_URI = '{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}'

function picOf(drawingXml: string): string | null {
  return /<pic:pic\b[\s\S]*?<\/pic:pic>/.exec(drawingXml)?.[0] ?? null
}

/** reads the formatting of the first picture in a drawing's XML */
export function pictureFormatOf(drawingXml: string): PictureFormat | null {
  const picXml = picOf(drawingXml)
  if (!picXml) return null
  const pic = parseEl(picXml)
  if (!pic) return null
  const sp = child(pic, 'pic:spPr')
  const blip = find(child(pic, 'pic:blipFill'), 'a:blip')
  const layer = find(blip, 'a14:imgLayer')
  // the legacy effect container holds the same effect elements as a:effectLst
  const effectDag = child(sp, 'a:effectDag')
  return {
    geom: child(sp, 'a:prstGeom') ?? child(sp, 'a:custGeom') ?? null,
    ln: child(sp, 'a:ln') ?? null,
    effectLst:
      child(sp, 'a:effectLst') ??
      (effectDag ? el('a:effectLst', {}, effectDag.c.map(clone)) : null),
    scene3d: child(sp, 'a:scene3d') ?? null,
    sp3d: child(sp, 'a:sp3d') ?? null,
    blipFx: (blip?.c ?? []).filter((k) => k.n !== 'a:extLst'),
    imgEffects: children(layer, 'a14:imgEffect').flatMap((ie) => ie.c),
    layerEmbed: attr(layer, 'r:embed') ?? '',
  }
}

export const formatKey = (f: PictureFormat | null | undefined): string =>
  f
    ? [
        f.geom,
        f.ln,
        f.effectLst,
        f.scene3d,
        f.sp3d,
        ...f.blipFx,
        '|',
        ...f.imgEffects,
        f.layerEmbed,
      ]
        .map((e) => (e === null ? '-' : typeof e === 'string' ? e : toXml(e)))
        .join('')
    : ''

export const cloneFormat = (f: PictureFormat): PictureFormat => ({
  geom: f.geom && clone(f.geom),
  ln: f.ln && clone(f.ln),
  effectLst: f.effectLst && clone(f.effectLst),
  scene3d: f.scene3d && clone(f.scene3d),
  sp3d: f.sp3d && clone(f.sp3d),
  blipFx: f.blipFx.map(clone),
  imgEffects: f.imgEffects.map(clone),
  layerEmbed: f.layerEmbed,
})

/** the element's opening tag and its full extent inside xml, starting at `from` */
function elementSpan(xml: string, name: string, from = 0): [number, number] | null {
  const open = new RegExp(`<${name}\\b[^>]*?(/?)>`, 'g')
  open.lastIndex = from
  const m = open.exec(xml)
  if (!m) return null
  if (m[1] === '/') return [m.index, m.index + m[0].length]
  const close = `</${name}>`
  // these elements do not nest in themselves
  const end = xml.indexOf(close, m.index)
  return end < 0 ? null : [m.index, end + close.length]
}

/**
 * Writes `f` into the first picture of a drawing's XML. The picture's own
 * a:xfrm and fills stay as they are; `layerEmbed` names the layer picture
 * (set by the caller when the bytes change).
 */
export function writePictureFormat(drawingXml: string, f: PictureFormat): string {
  const picSpan = elementSpan(drawingXml, 'pic:pic')
  if (!picSpan) return drawingXml
  let pic = drawingXml.slice(picSpan[0], picSpan[1])

  // pic:spPr
  const spSpan = elementSpan(pic, 'pic:spPr')
  if (spSpan) {
    const sp = parseEl(pic.slice(spSpan[0], spSpan[1]))
    if (sp) {
      removeAll(sp, [
        'a:prstGeom',
        'a:custGeom',
        'a:ln',
        'a:effectLst',
        'a:effectDag',
        'a:scene3d',
        'a:sp3d',
      ])
      for (const part of [f.geom ?? rectGeom(), f.ln, f.effectLst, f.scene3d, f.sp3d]) {
        if (part) insertOrdered(sp, clone(part), SPPR_ORDER)
      }
      pic = pic.slice(0, spSpan[0]) + toXml(sp) + pic.slice(spSpan[1])
    }
  }

  // a:blip
  const blipSpan = elementSpan(pic, 'a:blip')
  if (blipSpan) {
    const blip = parseEl(pic.slice(blipSpan[0], blipSpan[1]))
    if (blip) {
      const extLst = child(blip, 'a:extLst') ?? el('a:extLst')
      // drop our imgProps extension; other extensions stay
      extLst.c = extLst.c.filter((e) => attr(e, 'uri') !== IMG_PROPS_URI)
      if (f.imgEffects.length && f.layerEmbed) {
        const layer = el(
          'a14:imgLayer',
          { 'r:embed': f.layerEmbed },
          f.imgEffects.map((e) => el('a14:imgEffect', {}, [clone(e)])),
        )
        const props = el('a14:imgProps', { 'xmlns:a14': A14_NS }, [layer])
        extLst.c.unshift(el('a:ext', { uri: IMG_PROPS_URI }, [props]))
      }
      blip.c = [...f.blipFx.map(clone), ...(extLst.c.length ? [extLst] : [])]
      pic = pic.slice(0, blipSpan[0]) + toXml(blip) + pic.slice(blipSpan[1])
    }
  }
  return drawingXml.slice(0, picSpan[0]) + pic + drawingXml.slice(picSpan[1])
}

export const rectGeom = (): FxEl => el('a:prstGeom', { prst: 'rect' }, [el('a:avLst')])

/** whether the picture carries any formatting beyond a plain rectangle */
export function hasPictureFormatting(f: PictureFormat): boolean {
  const plainGeom =
    !f.geom ||
    (f.geom.n === 'a:prstGeom' &&
      attr(f.geom, 'prst') === 'rect' &&
      !f.geom.c.some((c) => c.c.length > 0))
  return !!(
    !plainGeom ||
    f.ln ||
    f.effectLst ||
    f.scene3d ||
    f.sp3d ||
    f.blipFx.length ||
    f.imgEffects.length
  )
}

/** identity of the pixel corrections (a14 effects): their result is stored in the blip */
export const imgEffectsKey = (f: PictureFormat | null | undefined): string =>
  f?.imgEffects.length ? f.imgEffects.map(toXml).join('') : ''
