/** Picture adjustments written into a `<p:pic>` fragment: recolor, brightness/contrast, outline, reset. */
import { topLevelChildren } from './generate'

export type PictureRecolor =
  | { kind: 'grayscale' }
  | { kind: 'sepia' }
  | { kind: 'washout' }
  /** thresh: the black/white cut, 0..1 */
  | { kind: 'blackWhite'; thresh: number }
  /** accent 0 is the row's lead in PowerPoint: Text color 2 (dark), Background color 2 (light) */
  | { kind: 'dark' | 'light'; accent: 0 | 1 | 2 | 3 | 4 | 5 | 6 }
  /** More Variations: the Dark two-tone in a colour of the user's own (#RRGGBB) */
  | { kind: 'custom'; color: string }

export interface PictureOutline {
  /** EMU */
  w: number
  /** #RRGGBB */
  color: string
  cap?: 'sq' | 'rnd'
  cmpd?: 'dbl' | 'thickThin' | 'thinThick' | 'tri'
  /** <a:prstDash val="solid"/> stated, as PowerPoint's black frames have it */
  dash?: 'solid'
  /** false leaves <a:miter> out (the round-capped frame has none) */
  miter?: boolean
}

export interface PictureBackFill {
  /** #RRGGBB */
  color: string
  /** <a:shade val>, 0..1; left out, the colour as it is */
  shade?: number
}

/** PowerPoint's artistic effects, by the a14 element each is stored as */
export const ARTISTIC_EFFECTS = [
  'artisticMarker',
  'artisticPencilGrayscale',
  'artisticPencilSketch',
  'artisticLineDrawing',
  'artisticChalkSketch',
  'artisticPaintStrokes',
  'artisticPaintBrush',
  'artisticGlowDiffused',
  'artisticBlur',
  'artisticLightScreen',
  'artisticWatercolorSponge',
  'artisticFilmGrain',
  'artisticMosiaicBubbles',
  'artisticGlass',
  'artisticCement',
  'artisticTexturizer',
  'artisticCrisscrossEtching',
  'artisticPastelsSmooth',
  'artisticPlasticWrap',
  'artisticCutout',
  'artisticPhotocopy',
  'artisticGlowEdges',
] as const
export type ArtisticEffect = (typeof ARTISTIC_EFFECTS)[number]

/**
 * The image effects of the blip's imgProps extension that this app sets. The
 * main blip holds the picture with them applied. PowerPoint keeps the picture
 * without them in the layer, as JPEG XR, and removes a layer in any other
 * format when it saves; this app has no JPEG XR encoder, so it writes the layer
 * with its effects and no image, and keeps the unchanged picture behind an
 * extension of its own on the blip, which PowerPoint carries through a save.
 */
export interface PictureImageEffects {
  /** 1 is 100% */
  saturation?: number
  /** kelvin; 6500 leaves the picture as it is */
  colorTemp?: number
  /** trans: how much of the unchanged picture shows through, 0..1 */
  artistic?: { name: ArtisticEffect; trans?: number }
}

export const hasImageEffects = (fx: PictureImageEffects | null | undefined): boolean =>
  !!fx &&
  ((fx.saturation != null && fx.saturation !== 1) ||
    (fx.colorTemp != null && fx.colorTemp !== 6500) ||
    !!fx.artistic)

export interface PictureXmlPatch {
  /**
   * null removes this app's image effects. `blipRid` re-points the main blip,
   * `layerRid` names the unchanged picture; `burnIn` drops the effects that picture already shows.
   */
  imgEffects?: {
    effects: PictureImageEffects | null
    blipRid?: string
    layerRid?: string
    burnIn?: boolean
  }
  /** Set Transparent Color: #RRGGBB, or null to take it back */
  transparent?: string | null
  /** Brightness / contrast, -1..1 each; null (or both zero) removes it */
  lum?: { bright: number; contrast: number } | null
  /** null is No Recolor */
  recolor?: PictureRecolor | null
  /** null removes the outline */
  /** 'none' states <a:ln><a:noFill/></a:ln>; null takes the outline away */
  outline?: PictureOutline | 'none' | null
  /** the spPr's own solid fill behind the picture; null takes it away */
  backFill?: PictureBackFill | null
  /** Drop what the picture tools add: blip adjustments, outline, 3-D */
  reset?: true
  /** Drop the crop and take this size (EMU) */
  size?: { cx: number; cy: number }
}

/** What Recolor > Washout writes */
export const WASHOUT_LUM = { bright: 0.7, contrast: -0.7 }

const el = (name: string) =>
  new RegExp(`<a:${name}\\b[^>]*/>|<a:${name}\\b[^>]*>[\\s\\S]*?</a:${name}>`, 'g')

const RECOLOR_TAGS = ['grayscl', 'duotone', 'biLevel']
const BLIP_ADJUST_TAGS = [...RECOLOR_TAGS, 'lum', 'alphaModFix', 'clrChange']

const per100k = (v: number) => Math.round(Math.max(-1, Math.min(1, v)) * 100000)

function lumXml(lum: { bright: number; contrast: number }): string {
  const bright = per100k(lum.bright)
  const contrast = per100k(lum.contrast)
  if (!bright && !contrast) return ''
  return `<a:lum${bright ? ` bright="${bright}"` : ''}${contrast ? ` contrast="${contrast}"` : ''}/>`
}

function recolorXml(recolor: PictureRecolor): string {
  switch (recolor.kind) {
    case 'grayscale':
      return '<a:grayscl/>'
    case 'sepia':
      return (
        '<a:duotone><a:prstClr val="black"/><a:srgbClr val="D9C3A5">' +
        '<a:tint val="50000"/><a:satMod val="180000"/></a:srgbClr></a:duotone>'
      )
    case 'washout':
      return lumXml(WASHOUT_LUM)
    case 'blackWhite':
      return `<a:biLevel thresh="${Math.round(Math.max(0, Math.min(1, recolor.thresh)) * 100000)}"/>`
    case 'dark':
      return (
        `<a:duotone><a:prstClr val="black"/><a:schemeClr val="${recolor.accent ? `accent${recolor.accent}` : 'tx2'}">` +
        '<a:tint val="45000"/><a:satMod val="400000"/></a:schemeClr></a:duotone>'
      )
    case 'custom':
      // More Variations maps dark pixels (including a black line-art icon's
      // strokes) to the picked colour and light pixels to white. Keeping both
      // stops as srgbClr preserves dark→light order in parseDuotone; a black
      // first stop left inserted icons black (genoffice#3520 item 1).
      return (
        `<a:duotone><a:srgbClr val="${(/^#?([0-9a-fA-F]{6})/.exec(recolor.color)?.[1] ?? '000000').toUpperCase()}"/>` +
        '<a:srgbClr val="FFFFFF"/></a:duotone>'
      )
    case 'light':
      return (
        `<a:duotone><a:schemeClr val="${recolor.accent ? `accent${recolor.accent}` : 'bg2'}">` +
        '<a:shade val="45000"/><a:satMod val="135000"/></a:schemeClr><a:prstClr val="white"/></a:duotone>'
      )
  }
}

const isWashout = (inner: string) =>
  new RegExp(
    `<a:lum\\b(?=[^>]*\\bbright="${per100k(WASHOUT_LUM.bright)}")(?=[^>]*\\bcontrast="${per100k(WASHOUT_LUM.contrast)}")`,
  ).test(inner)

const IMG_PROPS_LUM = /<a14:brightnessContrast\b[^>]*?(?:\/>|>[\s\S]*?<\/a14:brightnessContrast>)/

/**
 * A picture PowerPoint corrected carries the values in its imgProps extension,
 * which PowerPoint shows over <a:lum>: there the correction is kept in that one
 * place, so the file never says two things.
 */
function patchImgPropsLum(ext: string, lum: { bright: number; contrast: number } | null): string {
  const bright = lum ? per100k(lum.bright) : 0
  const contrast = lum ? per100k(lum.contrast) : 0
  const next =
    bright || contrast ? `<a14:brightnessContrast bright="${bright}" contrast="${contrast}"/>` : ''
  return ext
    .replace(IMG_PROPS_LUM, next)
    .replace(/<a14:imgEffect>\s*<\/a14:imgEffect>|<a14:imgEffect\/>/g, '')
}

const IMG_PROPS_EXT =
  /<a:ext\b[^>]*\buri="\{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B\}"[^>]*>[\s\S]*?<\/a:ext>/
const OWN_EFFECT = /^(?:artistic\w+|colorTemperature|saturation)$/
/** the blip extension that names the picture before its image effects */
export const ORIGINAL_EXT_URI = '{6F8B7C1E-52D4-4B0A-9C3E-1D2F3A4B5C6D}'
const NS_ORIGINAL = 'http://genspark.ai/office/drawing/2026/main'
const ORIGINAL_EXT =
  /<a:ext\b[^>]*\buri="\{6F8B7C1E-52D4-4B0A-9C3E-1D2F3A4B5C6D\}"[^>]*>[\s\S]*?<\/a:ext>/

/** The relationship id of the unchanged picture a blip names, in this app's extension */
export function originalPictureRid(blipXml: string): string | undefined {
  return /\br:embed="([^"]*)"/.exec(ORIGINAL_EXT.exec(blipXml)?.[0] ?? '')?.[1]
}
const effectRank = (name: string) =>
  name === 'backgroundRemoval'
    ? 0
    : name.startsWith('artistic')
      ? 1
      : name === 'sharpenSoften'
        ? 2
        : name === 'colorTemperature'
          ? 3
          : name === 'saturation'
            ? 4
            : 5

function imageEffectsXml(fx: PictureImageEffects): Array<[string, string]> {
  const out: Array<[string, string]> = []
  if (fx.artistic && ARTISTIC_EFFECTS.includes(fx.artistic.name)) {
    const trans = Math.round(Math.max(0, Math.min(1, fx.artistic.trans ?? 0)) * 100000)
    out.push([fx.artistic.name, `<a14:${fx.artistic.name}${trans ? ` trans="${trans}"` : ''}/>`])
  }
  if (fx.colorTemp != null && fx.colorTemp !== 6500) {
    const k = Math.round(Math.max(1500, Math.min(11500, fx.colorTemp)))
    out.push(['colorTemperature', `<a14:colorTemperature colorTemp="${k}"/>`])
  }
  if (fx.saturation != null && fx.saturation !== 1) {
    const sat = Math.round(Math.max(0, Math.min(4, fx.saturation)) * 100000)
    out.push(['saturation', `<a14:saturation sat="${sat}"/>`])
  }
  return out
}

/** The image effects in a blip's extension list, read back from what `patchImgEffects` and PowerPoint write */
export function readImageEffects(blipInner: string): PictureImageEffects | null {
  const ext = IMG_PROPS_EXT.exec(blipInner)?.[0]
  if (!ext) return null
  const fx: PictureImageEffects = {}
  for (const m of ext.matchAll(/<a14:(\w+)\b([^>]*)/g)) {
    const attr = (name: string) => {
      const v = new RegExp(`\\b${name}="(-?\\d+)"`).exec(m[2]!)?.[1]
      return v == null ? undefined : parseInt(v, 10)
    }
    const name = m[1]!
    if (name === 'saturation') fx.saturation = (attr('sat') ?? 100000) / 100000
    else if (name === 'colorTemperature') fx.colorTemp = attr('colorTemp') ?? 6500
    else if ((ARTISTIC_EFFECTS as readonly string[]).includes(name)) {
      const trans = attr('trans')
      fx.artistic = { name: name as ArtisticEffect, ...(trans ? { trans: trans / 100000 } : {}) }
    }
  }
  return hasImageEffects(fx) ? fx : null
}

/** True when the layer would be left holding effects that are not this app's */
export function keepsOtherImageEffects(pic: string, burnIn: boolean): boolean {
  const ext = IMG_PROPS_EXT.exec(pic)?.[0] ?? ''
  return [...ext.matchAll(/<a14:imgEffect>\s*<a14:(\w+)/g)].some((m) =>
    burnIn ? m[1] === 'brightnessContrast' : !OWN_EFFECT.test(m[1]!),
  )
}

function patchImgEffects(ext: string, p: NonNullable<PictureXmlPatch['imgEffects']>): string {
  const had = IMG_PROPS_EXT.exec(ext)
  const kept: Array<[string, string]> = []
  for (const m of (had?.[0] ?? '').matchAll(/<a14:imgEffect>\s*([\s\S]*?)\s*<\/a14:imgEffect>/g)) {
    const name = /<a14:(\w+)/.exec(m[1]!)?.[1]
    if (!name || OWN_EFFECT.test(name)) continue
    if (p.burnIn && name !== 'brightnessContrast') continue
    kept.push([name, m[1]!])
  }
  const all = [...kept, ...(p.effects ? imageEffectsXml(p.effects) : [])].sort(
    (a, b) => effectRank(a[0]) - effectRank(b[0]),
  )
  const own = ORIGINAL_EXT.exec(ext)
  const layerRid =
    p.layerRid ??
    originalPictureRid(ext) ??
    /<a14:imgLayer\b[^>]*\br:embed="([^"]*)"/.exec(had?.[0] ?? '')?.[1]
  const next =
    all.length && layerRid
      ? '<a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}">' +
        '<a14:imgProps xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">' +
        `<a14:imgLayer>${all.map(([, xml]) => `<a14:imgEffect>${xml}</a14:imgEffect>`).join('')}` +
        '</a14:imgLayer></a14:imgProps></a:ext>' +
        `<a:ext uri="${ORIGINAL_EXT_URI}"><go:original xmlns:go="${NS_ORIGINAL}" r:embed="${layerRid}"/></a:ext>`
      : ''
  // the two extensions are written as one run, where the first of them was
  const at = Math.min(had?.index ?? Infinity, own?.index ?? Infinity)
  const rest = [had, own]
    .filter((m): m is RegExpExecArray => !!m)
    .sort((x, y) => y.index - x.index)
    .reduce((xml, m) => xml.slice(0, m.index) + xml.slice(m.index + m[0].length), ext)
  let out: string
  if (Number.isFinite(at)) {
    const cut = Math.min(at, rest.length)
    out = rest.slice(0, cut) + next + rest.slice(cut)
  } else if (!next) out = ext
  else if (ext) out = ext.replace(/<a:extLst\b[^>]*>/, (open) => open + next)
  else out = `<a:extLst>${next}</a:extLst>`
  return out.replace(/<a:extLst\b[^>]*>\s*<\/a:extLst>|<a:extLst\b[^>]*\/>/, '')
}

/** What Set Transparent Color writes: that colour, and the same colour at no opacity */
function transparentXml(color: string): string {
  const hex = (/^#?([0-9a-fA-F]{6})/.exec(color)?.[1] ?? 'FFFFFF').toUpperCase()
  return (
    `<a:clrChange><a:clrFrom><a:srgbClr val="${hex}"/></a:clrFrom>` +
    `<a:clrTo><a:srgbClr val="${hex}"><a:alpha val="0"/></a:srgbClr></a:clrTo></a:clrChange>`
  )
}

/** The blip's own adjustment children sit before its extLst, in any order */
function patchBlip(xml: string, patch: PictureXmlPatch): string | null {
  const m = /<a:blip\b([^>]*?)(\/>|>([\s\S]*?)<\/a:blip>)/.exec(xml)
  if (!m) return null
  const extAt = (m[3] ?? '').indexOf('<a:extLst')
  let own = extAt < 0 ? (m[3] ?? '') : m[3]!.slice(0, extAt)
  let ext = extAt < 0 ? '' : m[3]!.slice(extAt)
  const inImgProps = IMG_PROPS_LUM.test(ext)
  const drop = (tags: string[]) => {
    for (const tag of tags) own = own.replace(el(tag), '')
  }
  if (patch.reset) {
    drop(BLIP_ADJUST_TAGS)
    ext = patchImgPropsLum(ext, null)
  }
  if (patch.recolor !== undefined) {
    if (isWashout(own)) drop(['lum'])
    drop(RECOLOR_TAGS)
    if (patch.recolor) {
      if (patch.recolor.kind === 'washout') {
        drop(['lum'])
        ext = patchImgPropsLum(ext, null)
      }
      own = recolorXml(patch.recolor) + own
    }
  }
  if (patch.lum !== undefined) {
    drop(['lum'])
    if (inImgProps) ext = patchImgPropsLum(ext, patch.lum)
    else if (patch.lum) own = lumXml(patch.lum) + own
  }
  if (patch.transparent !== undefined) {
    drop(['clrChange'])
    if (patch.transparent) own = transparentXml(patch.transparent) + own
  }
  let attrs = m[1]!
  if (patch.imgEffects) {
    ext = patchImgEffects(ext, patch.imgEffects)
    const rid = patch.imgEffects.blipRid
    if (rid) attrs = attrs.replace(/\br:embed="[^"]*"/, `r:embed="${rid}"`)
  }
  const inner = own + ext
  const blip = inner ? `<a:blip${attrs}>${inner}</a:blip>` : `<a:blip${attrs}/>`
  return xml.slice(0, m.index) + blip + xml.slice(m.index + m[0].length)
}

function outlineXml(o: PictureOutline): string {
  const color = (/^#?([0-9a-fA-F]{6})/.exec(o.color)?.[1] ?? '000000').toUpperCase()
  const attrs = ` w="${Math.max(0, Math.round(o.w))}"${o.cap ? ` cap="${o.cap}"` : ''}${o.cmpd ? ` cmpd="${o.cmpd}"` : ''}`
  const dash = o.dash ? `<a:prstDash val="${o.dash}"/>` : ''
  const miter = o.miter === false ? '' : '<a:miter lim="800000"/>'
  return `<a:ln${attrs}><a:solidFill><a:srgbClr val="${color}"/></a:solidFill>${dash}${miter}</a:ln>`
}

function patchSpPr(xml: string, patch: PictureXmlPatch): string | null {
  const m = /<p:spPr\b[^>]*>[\s\S]*?<\/p:spPr>/.exec(xml)
  if (!m) return null
  let spPr = m[0]
  if (patch.reset) spPr = spPr.replace(el('scene3d'), '').replace(el('sp3d'), '')
  if (patch.reset || patch.outline !== undefined) {
    const ln =
      patch.outline === 'none'
        ? '<a:ln><a:noFill/></a:ln>'
        : patch.outline
          ? outlineXml(patch.outline)
          : ''
    const had = el('ln').exec(spPr)
    if (had) spPr = spPr.slice(0, had.index) + ln + spPr.slice(had.index + had[0].length)
    else if (ln) {
      // schema order: the outline follows the fill, ahead of effects and 3-D
      const after = /<a:(?:effectLst|effectDag|scene3d|sp3d|extLst)\b|<\/p:spPr>/.exec(spPr)!
      spPr = spPr.slice(0, after.index) + ln + spPr.slice(after.index)
    }
  }
  if (patch.backFill !== undefined) {
    // spPr's own fill only: the outline has a solidFill of its own
    const innerStart = spPr.indexOf('>') + 1
    const kids = topLevelChildren(spPr, innerStart, spPr.lastIndexOf('</p:spPr>'))
    const had = kids.find((c) => c.name === 'a:solidFill')
    const f = patch.backFill
    const color = (/^#?([0-9a-fA-F]{6})/.exec(f?.color ?? '')?.[1] ?? 'FFFFFF').toUpperCase()
    const shade =
      f?.shade != null && f.shade < 1 ? `<a:shade val="${Math.round(f.shade * 100000)}"/>` : ''
    const fill = f
      ? `<a:solidFill>${shade ? `<a:srgbClr val="${color}">${shade}</a:srgbClr>` : `<a:srgbClr val="${color}"/>`}</a:solidFill>`
      : ''
    if (had) spPr = spPr.slice(0, had.start) + fill + spPr.slice(had.end)
    else if (fill) {
      // schema order: the fill follows the geometry, ahead of the outline
      const after = kids.find((c) =>
        ['a:ln', 'a:effectLst', 'a:effectDag', 'a:scene3d', 'a:sp3d', 'a:extLst'].includes(c.name),
      )
      const at = after ? after.start : spPr.lastIndexOf('</p:spPr>')
      spPr = spPr.slice(0, at) + fill + spPr.slice(at)
    }
  }
  if (patch.size) {
    const ext = `<a:ext cx="${Math.round(patch.size.cx)}" cy="${Math.round(patch.size.cy)}"/>`
    spPr = spPr.replace(
      /(<a:xfrm\b[^>]*>[\s\S]*?)<a:ext\b[^>]*\/>/,
      (_all, head: string) => head + ext,
    )
  }
  return xml.slice(0, m.index) + spPr + xml.slice(m.index + m[0].length)
}

/** null when the fragment has no picture blip or shape properties to patch */
export function patchPictureXml(xml: string, patch: PictureXmlPatch): string | null {
  let out: string | null = xml
  if (
    patch.reset ||
    patch.recolor !== undefined ||
    patch.lum !== undefined ||
    patch.transparent !== undefined ||
    patch.imgEffects
  )
    out = patchBlip(out, patch)
  if (
    out &&
    (patch.reset || patch.outline !== undefined || patch.backFill !== undefined || patch.size)
  )
    out = patchSpPr(out, patch)
  if (out && patch.size) out = out.replace(el('srcRect'), '')
  return out
}
