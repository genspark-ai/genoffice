/**
 * Picture Format presets. These are document data — the values a pick writes
 * into the file — so they stay literal and never follow the UI theme.
 */
import type { PictureFormatPatch } from '../shared/ipc'
import type { StringKey } from './i18n/locale'
import type { ArtisticName } from './picture-effects'

type Recolor = NonNullable<PictureFormatPatch['recolor']>
type Style = NonNullable<PictureFormatPatch['style']>

/** Corrections: contrast down the rows, brightness across, as PowerPoint lays its grid */
export const CORRECTION_STEPS = [-0.4, -0.2, 0, 0.2, 0.4] as const

export const signedPercent = (v: number) => `${v > 0 ? '+' : ''}${Math.round(v * 100)}%`

/** a thumbnail's look for a correction (the canvas does the exact pixel math) */
export const correctionFilter = (bright: number, contrast: number) =>
  `brightness(${1 + bright}) contrast(${1 + contrast})`

export interface RecolorPreset {
  key: string
  label: StringKey
  recolor: Recolor | null
  /** thumbnail look; accent variants have none (their color is the deck theme's) */
  filter?: string
}

export const RECOLOR_PRESETS: RecolorPreset[] = [
  { key: 'none', label: 'ribbonPicNoRecolor', recolor: null, filter: 'none' },
  {
    key: 'gray',
    label: 'ribbonPicGrayscale',
    recolor: { kind: 'grayscale' },
    filter: 'grayscale(1)',
  },
  { key: 'sepia', label: 'ribbonPicSepia', recolor: { kind: 'sepia' }, filter: 'sepia(1)' },
  {
    key: 'washout',
    label: 'ribbonPicWashout',
    recolor: { kind: 'washout' },
    filter: 'brightness(1.7) contrast(0.3)',
  },
  ...[0.25, 0.5, 0.75].map((thresh): RecolorPreset => ({
    key: `bw${thresh * 100}`,
    label: 'ribbonPicBlackWhite',
    recolor: { kind: 'blackWhite', thresh },
    // a hard cut: where the cut sits is what the brightness term moves
    filter: `grayscale(1) brightness(${(0.5 / thresh).toFixed(2)}) contrast(50)`,
  })),
]

/** Color Saturation, as fractions of the picture's own */
export const SATURATION_STEPS = [0, 0.33, 0.66, 1, 2, 3, 4] as const
/** Color Tone, in kelvin; 6500 is the picture as it is */
export const TONE_STEPS = [4700, 5300, 5900, 6500, 7200, 8800, 11200] as const
export const TRANSPARENCY_STEPS = [0, 15, 30, 50, 65, 80, 95] as const

/** Artistic Effects in the gallery's order, None first */
export const ARTISTIC_PRESETS: Array<{ name: ArtisticName | null; label: StringKey }> = [
  { name: null, label: 'paneEffNone' },
  { name: 'artisticMarker', label: 'ribbonPicArtMarker' },
  { name: 'artisticPencilGrayscale', label: 'ribbonPicArtPencilGrayscale' },
  { name: 'artisticPencilSketch', label: 'ribbonPicArtPencilSketch' },
  { name: 'artisticLineDrawing', label: 'ribbonPicArtLineDrawing' },
  { name: 'artisticChalkSketch', label: 'ribbonPicArtChalkSketch' },
  { name: 'artisticPaintStrokes', label: 'ribbonPicArtPaintStrokes' },
  { name: 'artisticPaintBrush', label: 'ribbonPicArtPaintBrush' },
  { name: 'artisticGlowDiffused', label: 'ribbonPicArtGlowDiffused' },
  { name: 'artisticBlur', label: 'ribbonPicArtBlur' },
  { name: 'artisticLightScreen', label: 'ribbonPicArtLightScreen' },
  { name: 'artisticWatercolorSponge', label: 'ribbonPicArtWatercolorSponge' },
  { name: 'artisticFilmGrain', label: 'ribbonPicArtFilmGrain' },
  { name: 'artisticMosiaicBubbles', label: 'ribbonPicArtMosaicBubbles' },
  { name: 'artisticGlass', label: 'ribbonPicArtGlass' },
  { name: 'artisticCement', label: 'ribbonPicArtCement' },
  { name: 'artisticTexturizer', label: 'ribbonPicArtTexturizer' },
  { name: 'artisticCrisscrossEtching', label: 'ribbonPicArtCrisscrossEtching' },
  { name: 'artisticPastelsSmooth', label: 'ribbonPicArtPastelsSmooth' },
  { name: 'artisticPlasticWrap', label: 'ribbonPicArtPlasticWrap' },
  { name: 'artisticCutout', label: 'ribbonPicArtCutout' },
  { name: 'artisticPhotocopy', label: 'ribbonPicArtPhotocopy' },
  { name: 'artisticGlowEdges', label: 'ribbonPicArtGlowEdges' },
]

/** Crop > Aspect Ratio, grouped as PowerPoint groups them */
export const ASPECT_RATIOS: Array<{ title: StringKey; ratios: Array<[number, number]> }> = [
  { title: 'ribbonCropSquare', ratios: [[1, 1]] },
  {
    title: 'ribbonCropPortrait',
    ratios: [
      [2, 3],
      [3, 4],
      [3, 5],
      [4, 5],
      [9, 16],
    ],
  },
  {
    title: 'ribbonCropLandscape',
    ratios: [
      [3, 2],
      [4, 3],
      [5, 3],
      [5, 4],
      [16, 9],
      [16, 10],
    ],
  },
]

/**
 * Compress Pictures: PowerPoint's Picture Quality list, in its order. null keeps the
 * picture's own resolution: the first and the last only take cropped areas away, and
 * the last stores what it rewrites at the highest quality.
 */
export const QUALITY_CHOICES: Array<{ ppi: number | null; label: StringKey; original?: true }> = [
  { ppi: null, label: 'ribbonPicQualityHiFi' },
  { ppi: 330, label: 'ribbonPicQualityHd' },
  { ppi: 220, label: 'ribbonPicQualityPrint' },
  { ppi: 150, label: 'ribbonPicQualityScreen' },
  { ppi: 96, label: 'ribbonPicQualityEmail' },
  { ppi: null, label: 'ribbonPicQualityKeep', original: true },
]

/**
 * The name PowerPoint puts before a theme colour ("Dark Blue, Text color 2 Dark"),
 * from a fixed table over hue, saturation and lightness.
 */
export function hueName(hex: string): StringKey {
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})/i.exec(hex)
  if (!m) return 'ribbonHueGray'
  const [r, g, b] = [m[1]!, m[2]!, m[3]!].map((c) => parseInt(c, 16) / 255) as [
    number,
    number,
    number,
  ]
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  const l = (max + min) / 2
  const d = max - min
  const s = d === 0 ? 0 : d / (1 - Math.abs(2 * l - 1))
  if (l > 0.97) return 'ribbonHueWhite'
  if (l < 0.06) return 'ribbonHueBlack'
  if (s < 0.08) return 'ribbonHueGray'
  const h = 60 * (max === r ? ((g - b) / d + 6) % 6 : max === g ? (b - r) / d + 2 : (r - g) / d + 4)
  if (h < 15 || h >= 345) return l < 0.3 ? 'ribbonHueDarkRed' : 'ribbonHueRed'
  if (h < 65 && l > 0.8 && s < 0.6) return 'ribbonHueTan'
  if (h < 40) return l < 0.35 ? 'ribbonHueBrown' : 'ribbonHueOrange'
  if (h < 50) return 'ribbonHueGold'
  if (h < 65) return 'ribbonHueYellow'
  if (h < 90) return 'ribbonHueOliveGreen'
  if (h < 160) return 'ribbonHueGreen'
  if (h < 200) return l < 0.3 ? 'ribbonHueTeal' : 'ribbonHueAqua'
  if (h < 250)
    return l >= 0.38 ? 'ribbonHueBlue' : s < 0.3 ? 'ribbonHueBlueGray' : 'ribbonHueDarkBlue'
  if (h < 290) return 'ribbonHuePurple'
  return 'ribbonHuePink'
}

/** 0 is the row's lead: Text color 2 on the Dark row, Background color 2 on the Light one */
export const RECOLOR_ACCENTS = [0, 1, 2, 3, 4, 5, 6] as const

const BLACK = '#000000'
const WHITE = '#FFFFFF'
const shadow = (
  blurRad: number,
  dist: number,
  dirDeg: number,
  color: string,
  algn = 'tl',
): NonNullable<Style['shadow']> => ({ blurRad, dist, dirDeg, color, algn })
const rig = (name: string, rev: number): NonNullable<Style['lightRig']> => ({
  rig: name,
  dir: 't',
  rot: { lat: 0, lon: 0, rev },
})
const twoPoint = (rev: number) => rig('twoPt', rev)
// the mat behind a white frame, and behind the thick black one
const WHITE_MAT: NonNullable<Style['fill']> = { color: WHITE, shade: 0.85 }
const BLACK_MAT: NonNullable<Style['fill']> = { color: BLACK, shade: 0.95 }
// the white frames' raised edge
const RAISED: Pick<Style, 'bevel' | 'lightRig' | 'contour'> = {
  bevel: { prst: 'circle', w: 25400, h: 19050 },
  lightRig: twoPoint(7200000),
  contour: { w: 0, color: WHITE },
}

const METAL = '#C8C6BD'
// the metal frames: a wide hard bevel on a thin slab, seen through a 90 degree lens
const METAL_FRAME = (rev: number, walls: string): Partial<Style> => ({
  camera: { prst: 'perspectiveFront', fov: 5400000 },
  lightRig: rig('threePt', rev),
  extrusion: 25400,
  extrusionColor: walls,
  bevel: { prst: 'hardEdge', w: 304800, h: 152400 },
})
const REFLECTED_BEVEL = (line: string, startA: number): Style => ({
  prst: 'roundRect',
  adjust: { adj: 4167 },
  fill: { color: WHITE },
  outline: { w: 76200, color: line, cap: 'sq' },
  reflection: { blurRad: 12700, startA, endPos: 0.28, dist: 5000, endA: 0 },
  bevel: { prst: 'circle', h: 38100 },
  lightRig: rig('threePt', 2700000),
})

export interface PictureStylePreset {
  key: string
  label: StringKey
  style: Style
}

const GRAY_CONTOUR = '#969696'
const skew = (kx: number, ky: number) => ({ kxDeg: kx / 60000, kyDeg: ky / 60000 })
const roll = (lat: number, lon: number, rev: number) => ({ lat, lon, rev })

/** PowerPoint's 28 picture styles, in its gallery's order, each with the values PowerPoint saved for it. */
export const PICTURE_STYLES: PictureStylePreset[] = [
  {
    key: 'simpleWhite',
    label: 'ribbonPicStyleSimpleWhite',
    style: {
      prst: 'rect',
      fill: WHITE_MAT,
      outline: { w: 88900, color: WHITE, cap: 'sq' },
      shadow: shadow(55000, 18000, 90, '#00000066'),
      ...RAISED,
    },
  },
  {
    key: 'beveledMatteWhite',
    label: 'ribbonPicStyleBeveledMatteWhite',
    style: {
      prst: 'rect',
      fill: WHITE_MAT,
      outline: { w: 190500, color: WHITE, cap: 'rnd', miter: false },
      shadow: shadow(50000, 0, 0, '#00000069'),
      bevel: { prst: 'circle', w: 50800, h: 16510 },
      lightRig: twoPoint(7800000),
      contour: { w: 6350, color: '#C0C0C0' },
    },
  },
  {
    key: 'metalFrame',
    label: 'ribbonPicStyleMetalFrame',
    style: {
      prst: 'rect',
      outline: { w: 190500, color: METAL, cap: 'sq', dash: 'solid' },
      shadow: shadow(254000, 0, 0, '#0000006E', 'bl'),
      ...METAL_FRAME(2100000, BLACK),
    },
  },
  {
    key: 'dropShadow',
    label: 'ribbonPicStyleDropShadow',
    style: { prst: 'rect', shadow: shadow(292100, 139700, 45, '#333333A6') },
  },
  {
    key: 'reflectedRounded',
    label: 'ribbonPicStyleReflectedRounded',
    style: {
      prst: 'roundRect',
      adjust: { adj: 8594 },
      fill: WHITE_MAT,
      reflection: { blurRad: 12700, startA: 0.38, endPos: 0.28, dist: 5000, endA: 0 },
    },
  },
  {
    key: 'softEdge',
    label: 'ribbonPicStyleSoftEdge',
    style: { prst: 'rect', softEdge: 112500 },
  },
  {
    key: 'doubleBlack',
    label: 'ribbonPicStyleDoubleBlack',
    style: {
      prst: 'rect',
      outline: { w: 228600, color: BLACK, cap: 'sq', cmpd: 'thickThin', dash: 'solid' },
      shadow: { color: BLACK, blurRad: 76200, dist: 0, dirDeg: 0, inner: true },
    },
  },
  {
    key: 'thickMatteBlack',
    label: 'ribbonPicStyleThickMatteBlack',
    style: {
      prst: 'rect',
      fill: BLACK_MAT,
      outline: { w: 444500, color: BLACK, cap: 'sq' },
      shadow: { ...shadow(254000, 190500, 45, '#00000066', 'bl'), sy: 0.9 },
    },
  },
  {
    key: 'simpleBlack',
    label: 'ribbonPicStyleSimpleBlack',
    style: {
      prst: 'rect',
      outline: { w: 38100, color: BLACK, cap: 'sq', dash: 'solid' },
      shadow: shadow(50800, 38100, 45, '#0000006E'),
    },
  },
  {
    key: 'beveledOvalBlack',
    label: 'ribbonPicStyleBeveledOvalBlack',
    style: {
      prst: 'ellipse',
      outline: { w: 63500, color: '#333333', cap: 'rnd', miter: false },
      shadow: {
        color: '#00000038',
        blurRad: 381000,
        dist: 292100,
        dirDeg: 90,
        sx: -0.8,
        sy: -0.18,
      },
      bevel: { prst: 'circle', w: 95250, h: 31750 },
      lightRig: rig('contrasting', 3000000),
      contour: { w: 7620, color: '#333333' },
    },
  },
  {
    key: 'compoundBlack',
    label: 'ribbonPicStyleCompoundBlack',
    style: {
      prst: 'rect',
      outline: { w: 88900, color: BLACK, cap: 'sq', cmpd: 'thickThin', dash: 'solid' },
      shadow: { color: BLACK, blurRad: 76200, dist: 0, dirDeg: 0, inner: true },
    },
  },
  {
    key: 'moderateBlack',
    label: 'ribbonPicStyleModerateBlack',
    style: {
      prst: 'rect',
      outline: { w: 127000, color: BLACK, cap: 'sq' },
      shadow: shadow(57150, 50800, 45, '#00000066'),
    },
  },
  {
    key: 'centerShadow',
    label: 'ribbonPicStyleCenterShadow',
    style: { prst: 'rect', shadow: shadow(190500, 0, 0, '#000000B3') },
  },
  {
    key: 'roundedDiagonalWhite',
    label: 'ribbonPicStyleRoundedDiagonalWhite',
    style: {
      prst: 'round2DiagRect',
      adjust: { adj1: 16667, adj2: 0 },
      outline: { w: 88900, color: WHITE, cap: 'sq' },
      shadow: shadow(254000, 0, 0, '#0000006E'),
    },
  },
  {
    key: 'snipDiagonalWhite',
    label: 'ribbonPicStyleSnipDiagonalWhite',
    style: {
      prst: 'snip2DiagRect',
      fill: WHITE_MAT,
      outline: { w: 88900, color: WHITE, cap: 'sq' },
      shadow: shadow(88900, 0, 0, '#00000073'),
      ...RAISED,
    },
  },
  {
    key: 'moderateWhite',
    label: 'ribbonPicStyleModerateWhite',
    style: {
      prst: 'rect',
      fill: WHITE_MAT,
      outline: { w: 190500, color: WHITE, cap: 'sq' },
      shadow: shadow(55000, 18000, 90, '#00000066'),
      ...RAISED,
    },
  },
  {
    key: 'rotatedWhite',
    label: 'ribbonPicStyleRotatedWhite',
    style: {
      prst: 'rect',
      fill: WHITE_MAT,
      outline: { w: 190500, color: WHITE, cap: 'sq' },
      shadow: { ...shadow(65000, 50800, 215, '#0000004D'), ...skew(195000, 145000) },
      camera: { prst: 'orthographicFront', rot: roll(0, 0, 360000) },
      bevel: { prst: 'circle', w: 25400, h: 19050 },
      lightRig: twoPoint(7200000),
      contour: { w: 12700, color: GRAY_CONTOUR },
    },
  },
  {
    key: 'perspectiveShadowWhite',
    label: 'ribbonPicStylePerspectiveShadowWhite',
    style: {
      prst: 'rect',
      outline: { w: 127000, color: WHITE, cap: 'rnd', miter: false },
      bevel: { prst: 'circle', w: 50800, h: 16510 },
      lightRig: twoPoint(7800000),
      contour: { w: 6350, color: '#C0C0C0' },
      shadow: {
        color: '#00000033',
        blurRad: 76200,
        dist: 95250,
        dirDeg: 175,
        sx: 0.97,
        sy: 0.23,
        kxDeg: 15,
        algn: 'br',
      },
    },
  },
  {
    key: 'relaxedPerspectiveWhite',
    label: 'ribbonPicStyleRelaxedPerspectiveWhite',
    style: {
      prst: 'rect',
      fill: WHITE_MAT,
      outline: { w: 101600, color: '#FDFDFD', cap: 'sq' },
      shadow: { ...shadow(57150, 37500, 126, '#00000033'), sy: 0.98, ...skew(110000, 200000) },
      camera: { prst: 'perspectiveRelaxed', rot: roll(18960000, 0, 0) },
      material: 'matte',
      bevel: { prst: 'circle', w: 22860, h: 12700 },
      lightRig: twoPoint(7200000),
      contour: { w: 0, color: WHITE },
    },
  },
  {
    key: 'softEdgeOval',
    label: 'ribbonPicStyleSoftEdgeOval',
    style: { prst: 'ellipse', softEdge: 112500 },
  },
  {
    key: 'bevelRectangle',
    label: 'ribbonPicStyleBevelRectangle',
    style: {
      prst: 'roundRect',
      adjust: { adj: 16667 },
      shadow: shadow(76200, 38100, 130, '#00000066'),
      material: 'plastic',
      bevel: { prst: 'relaxedInset', w: 381000, h: 114300 },
      lightRig: rig('contrasting', 4200000),
      contour: { w: 0, color: GRAY_CONTOUR },
    },
  },
  {
    key: 'bevelPerspective',
    label: 'ribbonPicStyleBevelPerspective',
    style: {
      prst: 'roundRect',
      adjust: { adj: 16667 },
      shadow: { ...shadow(152400, 12000, 15, '#0000004D'), sy: 0.98, ...skew(110000, 200000) },
      camera: { prst: 'perspectiveRelaxed', rot: roll(19800000, 1200000, 20820000) },
      material: 'matte',
      bevel: { prst: 'circle', w: 101600, h: 101600 },
      lightRig: { rig: 'threePt', dir: 't' },
      contour: { w: 6350, color: GRAY_CONTOUR },
    },
  },
  {
    key: 'reflectedPerspectiveRight',
    label: 'ribbonPicStyleReflectedPerspectiveRight',
    style: {
      prst: 'rect',
      reflection: { blurRad: 12700, startA: 0.3, endPos: 0.3, dist: 5000, endA: 0 },
      camera: { prst: 'perspectiveContrastingLeftFacing', rot: roll(300000, 19800000, 0) },
      bevel: { prst: 'circle', w: 63500, h: 50800 },
      lightRig: rig('threePt', 2700000),
    },
  },
  {
    key: 'bevelPerspectiveLeftWhite',
    label: 'ribbonPicStyleBevelPerspectiveLeftWhite',
    style: {
      prst: 'rect',
      fill: WHITE_MAT,
      outline: { w: 190500, color: WHITE, cap: 'rnd', miter: false },
      shadow: shadow(36195, 12700, 190, '#00000054'),
      camera: { prst: 'perspectiveContrastingLeftFacing', rot: roll(540000, 2100000, 0) },
      material: 'matte',
      bevel: { prst: 'circle', w: 63500, h: 50800 },
      lightRig: { rig: 'soft', dir: 't' },
      contour: { w: 12700, color: '#C0C0C0' },
    },
  },
  {
    key: 'reflectedBevelBlack',
    label: 'ribbonPicStyleReflectedBevelBlack',
    style: { ...REFLECTED_BEVEL('#292929', 0.28), contour: { w: 0, color: '#C0C0C0' } },
  },
  {
    key: 'reflectedBevelWhite',
    label: 'ribbonPicStyleReflectedBevelWhite',
    style: { ...REFLECTED_BEVEL('#EAEAEA', 0.33), contour: { w: 6350, color: '#C0C0C0' } },
  },
  {
    key: 'metalRounded',
    label: 'ribbonPicStyleMetalRounded',
    style: {
      prst: 'roundRect',
      adjust: { adj: 11111 },
      outline: { w: 190500, color: METAL, cap: 'rnd', dash: 'solid', miter: false },
      shadow: shadow(101600, 50800, 120, '#00000073'),
      ...METAL_FRAME(19200000, WHITE),
    },
  },
  {
    key: 'metalOval',
    label: 'ribbonPicStyleMetalOval',
    style: {
      prst: 'ellipse',
      outline: { w: 190500, color: METAL, cap: 'rnd', dash: 'solid', miter: false },
      shadow: shadow(127000, 0, 0, BLACK, 'bl'),
      ...METAL_FRAME(19200000, BLACK),
    },
  },
]

/** what the Format pane's reflection sliders start from */
export const DEFAULT_REFLECTION = { blurRad: 6350, startA: 0.52, endPos: 0.55, dist: 0 }

/**
 * Reset Picture & Size: the frame keeps its width and takes the whole image's
 * proportions. With no image to measure, the frame stays as it is and only the
 * crop goes.
 */
export function resetSize(
  frame: { cx: number; cy: number },
  natural: { w: number; h: number } | null,
): { cx: number; cy: number } {
  const cx = Math.round(frame.cx)
  if (!natural || natural.w <= 0 || natural.h <= 0 || cx <= 0)
    return { cx, cy: Math.round(frame.cy) }
  return { cx, cy: Math.round((cx * natural.h) / natural.w) }
}

const decode = (url: string): Promise<{ w: number; h: number } | null> =>
  new Promise((resolve) => {
    const img = new Image()
    img.onload = () => resolve({ w: img.naturalWidth, h: img.naturalHeight })
    img.onerror = () => resolve(null)
    img.src = url
  })

/** The image's pixel size: from the canvas's loaded bitmap, or by decoding one still on its way */
export async function naturalSize(
  url: string | undefined,
  loaded: { naturalWidth: number; naturalHeight: number } | undefined,
  load: (url: string) => Promise<{ w: number; h: number } | null> = decode,
): Promise<{ w: number; h: number } | null> {
  if (loaded?.naturalWidth) return { w: loaded.naturalWidth, h: loaded.naturalHeight }
  return url ? load(url) : null
}

/** the other side of a size typed with Lock Aspect Ratio on */
export function lockedSize(
  box: { w: number; h: number },
  patch: { w?: number; h?: number },
  lock: boolean,
): { w: number; h: number } {
  const w = patch.w ?? box.w
  const h = patch.h ?? box.h
  if (!lock || box.w <= 0 || box.h <= 0) return { w, h }
  if (patch.w !== undefined) return { w, h: (w * box.h) / box.w }
  if (patch.h !== undefined) return { w: (h * box.w) / box.h, h }
  return { w, h }
}
