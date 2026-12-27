/**
 * Picture formatting galleries, written in the DOCX drawing order in
 * pic:spPr and a:blip.
 * the others follow the same structure.
 */

export interface PictureStylePreset {
  /** stable id; also the i18n key suffix */
  id: string
  geom: string
  /** a:ln XML ('' = no line) */
  ln: string
  /** a:effectLst inner XML */
  effects: string
  scene3d: string
  sp3d: string
}

export const SCENE_TWO_PT_72 =
  '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="twoPt" dir="t"><a:rot lat="0" lon="0" rev="7200000"/></a:lightRig></a:scene3d>'
export const SCENE_TWO_PT_78 =
  '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="twoPt" dir="t"><a:rot lat="0" lon="0" rev="7800000"/></a:lightRig></a:scene3d>'
export const SCENE_THREE_PT =
  '<a:scene3d><a:camera prst="orthographicFront"/><a:lightRig rig="threePt" dir="t"/></a:scene3d>'
const SCENE_PERSP =
  '<a:scene3d><a:camera prst="perspectiveFront" fov="5400000"/><a:lightRig rig="threePt" dir="t"><a:rot lat="0" lon="0" rev="2100000"/></a:lightRig></a:scene3d>'

const SHADOW_SIMPLE =
  '<a:outerShdw blurRad="55000" dist="18000" dir="5400000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="40000"/></a:srgbClr></a:outerShdw>'
const SHADOW_MATTE =
  '<a:outerShdw blurRad="50000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="41000"/></a:srgbClr></a:outerShdw>'
const SHADOW_DROP =
  '<a:outerShdw blurRad="50800" dist="38100" dir="2700000" algn="tl" rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw>'
const SHADOW_THICK =
  '<a:outerShdw blurRad="254000" algn="bl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="43000"/></a:srgbClr></a:outerShdw>'
const SHADOW_CENTER =
  '<a:outerShdw blurRad="317500" dir="2700000" algn="ctr"><a:srgbClr val="000000"><a:alpha val="43000"/></a:srgbClr></a:outerShdw>'
const SHADOW_PERSP =
  '<a:outerShdw blurRad="76200" dir="18900000" sy="23000" kx="-1200000" algn="bl" rotWithShape="0"><a:prstClr val="black"><a:alpha val="20000"/></a:prstClr></a:outerShdw>'
const SHADOW_MODERATE =
  '<a:outerShdw blurRad="38100" dist="25400" dir="5400000" algn="tl" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="35000"/></a:srgbClr></a:outerShdw>'
const REFL_ROUNDED =
  '<a:reflection blurRad="12700" stA="38000" endPos="28000" dist="5000" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>'
const ln = (w: number, color: string, extra = '', cap = 'sq', miter = true): string =>
  `<a:ln w="${w}"${cap ? ` cap="${cap}"` : ''}${extra}><a:solidFill><a:srgbClr val="${color}"/></a:solidFill>${miter ? '<a:miter lim="800000"/>' : ''}</a:ln>`
const LN_WHITE_88 = ln(88900, 'FFFFFF')
const LN_BLACK_88 = ln(88900, '000000')
const BEVEL_SIMPLE =
  '<a:sp3d><a:bevelT w="25400" h="19050"/><a:contourClr><a:srgbClr val="FFFFFF"/></a:contourClr></a:sp3d>'
const BEVEL_MATTE =
  '<a:sp3d contourW="6350"><a:bevelT w="50800" h="16510"/><a:contourClr><a:srgbClr val="C0C0C0"/></a:contourClr></a:sp3d>'
const BEVEL_THICK =
  '<a:sp3d extrusionH="25400"><a:bevelT w="304800" h="152400" prst="hardEdge"/><a:extrusionClr><a:srgbClr val="000000"/></a:extrusionClr></a:sp3d>'
const BEVEL_ANGLE = '<a:sp3d><a:bevelT w="63500" h="25400" prst="angle"/></a:sp3d>'
const BEVEL_SOFT = '<a:sp3d><a:bevelT w="63500" h="25400" prst="softRound"/></a:sp3d>'
const BEVEL_PERSP = '<a:sp3d><a:bevelT w="76200" h="38100"/></a:sp3d>'

/** the 28 picture styles, in gallery order */
export const PICTURE_STYLE_PRESETS: readonly PictureStylePreset[] = [
  {
    id: 'simpleFrameWhite',
    geom: 'rect',
    ln: LN_WHITE_88,
    effects: SHADOW_SIMPLE,
    scene3d: SCENE_TWO_PT_72,
    sp3d: BEVEL_SIMPLE,
  },

  {
    id: 'beveledMatteWhite',
    geom: 'rect',
    ln: ln(190500, 'FFFFFF', '', 'rnd', false),
    effects: SHADOW_MATTE,
    scene3d: SCENE_TWO_PT_78,
    sp3d: BEVEL_MATTE,
  },
  {
    id: 'metalFrame',
    geom: 'rect',
    ln: ln(88900, 'B2B2B2'),
    effects: SHADOW_SIMPLE,
    scene3d: SCENE_THREE_PT,
    sp3d: BEVEL_ANGLE,
  },

  { id: 'dropShadowRectangle', geom: 'rect', ln: '', effects: SHADOW_DROP, scene3d: '', sp3d: '' },
  {
    id: 'roundedDiagonalCornerWhite',
    geom: 'round2DiagRect',
    ln: LN_WHITE_88,
    effects: SHADOW_SIMPLE,
    scene3d: '',
    sp3d: '',
  },
  {
    id: 'snipDiagonalCornerWhite',
    geom: 'snip2DiagRect',
    ln: LN_WHITE_88,
    effects: SHADOW_SIMPLE,
    scene3d: '',
    sp3d: '',
  },
  {
    id: 'moderateFrameWhite',
    geom: 'rect',
    ln: ln(76200, 'FFFFFF'),
    effects: SHADOW_MODERATE,
    scene3d: '',
    sp3d: '',
  },
  {
    id: 'rotatedWhite',
    geom: 'rect',
    ln: LN_WHITE_88,
    effects: SHADOW_DROP,
    scene3d: '',
    sp3d: '',
  },
  // shadow
  {
    id: 'perspectiveShadowWhite',
    geom: 'rect',
    ln: LN_WHITE_88,
    effects: SHADOW_PERSP,
    scene3d: '',
    sp3d: '',
  },
  {
    id: 'relaxedPerspectiveWhite',
    geom: 'rect',
    ln: LN_WHITE_88,
    effects: SHADOW_MATTE,
    scene3d: '',
    sp3d: '',
  },

  {
    id: 'softEdgeRectangle',
    geom: 'rect',
    ln: '',
    effects: '<a:softEdge rad="112500"/>',
    scene3d: '',
    sp3d: '',
  },
  {
    id: 'doubleFrameBlack',
    geom: 'rect',
    ln: '<a:ln w="57150" cmpd="dbl"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>',
    effects: '',
    scene3d: '',
    sp3d: '',
  },
  // another colour
  {
    id: 'thickMatteBlack',
    geom: 'rect',
    ln: '<a:ln w="190500" cap="sq"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>',
    effects: SHADOW_THICK,
    scene3d: SCENE_PERSP,
    sp3d: BEVEL_THICK,
  },
  { id: 'simpleFrameBlack', geom: 'rect', ln: LN_BLACK_88, effects: '', scene3d: '', sp3d: '' },
  {
    id: 'bevelOvalBlack',
    geom: 'ellipse',
    ln: '<a:ln w="63500"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>',
    effects: SHADOW_MATTE,
    scene3d: SCENE_THREE_PT,
    sp3d: '<a:sp3d><a:bevelT w="63500" h="25400"/></a:sp3d>',
  },
  {
    id: 'compoundFrameBlack',
    geom: 'rect',
    ln: '<a:ln w="76200" cmpd="thickThin"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>',
    effects: '',
    scene3d: '',
    sp3d: '',
  },
  {
    id: 'moderateFrameBlack',
    geom: 'rect',
    ln: ln(76200, '000000'),
    effects: SHADOW_MODERATE,
    scene3d: '',
    sp3d: '',
  },

  {
    id: 'centerShadowRectangle',
    geom: 'rect',
    ln: '',
    effects: SHADOW_CENTER,
    scene3d: '',
    sp3d: '',
  },
  {
    id: 'roundedRectangle',
    geom: 'roundRect',
    ln: '',
    effects: SHADOW_DROP,
    scene3d: '',
    sp3d: '',
  },

  {
    id: 'reflectedRoundedRectangle',
    geom: 'roundRect',
    ln: '',
    effects: REFL_ROUNDED,
    scene3d: '',
    sp3d: '',
  },
  {
    id: 'softEdgeOval',
    geom: 'ellipse',
    ln: '',
    effects: '<a:softEdge rad="112500"/>',
    scene3d: '',
    sp3d: '',
  },
  {
    id: 'reflectedBevelWhite',
    geom: 'rect',
    ln: LN_WHITE_88,
    effects: REFL_ROUNDED,
    scene3d: SCENE_TWO_PT_72,
    sp3d: BEVEL_SIMPLE,
  },
  {
    id: 'reflectedBevelBlack',
    geom: 'rect',
    ln: LN_BLACK_88,
    effects: REFL_ROUNDED,
    scene3d: SCENE_TWO_PT_72,
    sp3d: '<a:sp3d><a:bevelT w="25400" h="19050"/></a:sp3d>',
  },
  {
    id: 'metalRoundedRectangle',
    geom: 'roundRect',
    ln: '<a:ln w="88900"><a:solidFill><a:srgbClr val="B2B2B2"/></a:solidFill></a:ln>',
    effects: SHADOW_MATTE,
    scene3d: SCENE_THREE_PT,
    sp3d: BEVEL_SOFT,
  },
  {
    id: 'metalOval',
    geom: 'ellipse',
    ln: '<a:ln w="88900"><a:solidFill><a:srgbClr val="B2B2B2"/></a:solidFill></a:ln>',
    effects: SHADOW_MATTE,
    scene3d: SCENE_THREE_PT,
    sp3d: BEVEL_SOFT,
  },
  {
    id: 'bevelPerspective',
    geom: 'rect',
    ln: '',
    effects: SHADOW_MATTE,
    scene3d: SCENE_THREE_PT,
    sp3d: BEVEL_PERSP,
  },
  {
    id: 'bevelPerspectiveLeftWhite',
    geom: 'rect',
    ln: LN_WHITE_88,
    effects: SHADOW_MATTE,
    scene3d: SCENE_THREE_PT,
    sp3d: BEVEL_PERSP,
  },
  {
    id: 'bevelRectangle',
    geom: 'rect',
    ln: '',
    effects: SHADOW_SIMPLE,
    scene3d: SCENE_THREE_PT,
    sp3d: BEVEL_ANGLE,
  },
]

/** the nine directions of the offset shadow and inner shadow galleries */
export const SHADOW_DIRECTIONS = [
  { id: 'bottomRight', dir: 2700000, algn: 'tl' },
  { id: 'bottom', dir: 5400000, algn: 't' },
  { id: 'bottomLeft', dir: 8100000, algn: 'tr' },
  { id: 'right', dir: 0, algn: 'l' },
  { id: 'center', dir: -1, algn: 'ctr' },
  { id: 'left', dir: 10800000, algn: 'r' },
  { id: 'topRight', dir: 18900000, algn: 'bl' },
  { id: 'top', dir: 16200000, algn: 'b' },
  { id: 'topLeft', dir: 13500000, algn: 'br' },
] as const

const PERSPECTIVE_SHADOWS = [
  '<a:outerShdw blurRad="76200" dir="18900000" sy="23000" kx="-1200000" algn="bl" rotWithShape="0"><a:prstClr val="black"><a:alpha val="20000"/></a:prstClr></a:outerShdw>',
  '<a:outerShdw blurRad="76200" dir="13500000" sy="23000" kx="1200000" algn="br" rotWithShape="0"><a:prstClr val="black"><a:alpha val="20000"/></a:prstClr></a:outerShdw>',
  '<a:outerShdw blurRad="76200" dist="12700" dir="2700000" sy="-23000" kx="-800400" algn="bl" rotWithShape="0"><a:prstClr val="black"><a:alpha val="20000"/></a:prstClr></a:outerShdw>',
  '<a:outerShdw blurRad="76200" dist="12700" dir="8100000" sy="-23000" kx="800400" algn="br" rotWithShape="0"><a:prstClr val="black"><a:alpha val="20000"/></a:prstClr></a:outerShdw>',
  '<a:outerShdw blurRad="152400" dist="317500" dir="5400000" sx="90000" sy="-19000" rotWithShape="0"><a:prstClr val="black"><a:alpha val="15000"/></a:prstClr></a:outerShdw>',
] as const
export const PERSPECTIVE_SHADOW_IDS = [
  'upperLeft',
  'upperRight',
  'below',
  'lowerLeft',
  'lowerRight',
] as const

export type ShadowKind = 'outer' | 'inner' | 'perspective'

/** effect XML of the shadow gallery item `i` of `kind` */
export function shadowPresetXml(kind: ShadowKind, i: number): string {
  if (kind === 'perspective') return PERSPECTIVE_SHADOWS[i % PERSPECTIVE_SHADOWS.length]!
  const d = SHADOW_DIRECTIONS[i % SHADOW_DIRECTIONS.length]!
  if (kind === 'outer') {
    if (d.dir < 0)
      return '<a:outerShdw blurRad="63500" sx="102000" sy="102000" algn="ctr" rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw>'
    return `<a:outerShdw blurRad="50800" dist="38100" dir="${d.dir}" algn="${d.algn}" rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw>`
  }
  if (d.dir < 0) return '<a:innerShdw blurRad="114300"><a:prstClr val="black"/></a:innerShdw>'
  return `<a:innerShdw blurRad="63500" dist="50800" dir="${d.dir}"><a:prstClr val="black"><a:alpha val="50000"/></a:prstClr></a:innerShdw>`
}

/** the nine reflections: tight / half / full, touching or 4 pt / 8 pt apart */
export function reflectionPresetXml(i: number): string {
  const ends = [35000, 55000, 92000]
  const stA = [50000, 50000, 52000]
  const dist = [0, 50800, 101600]
  return `<a:reflection blurRad="6350" stA="${stA[i % 3]}" endA="300" endPos="${ends[i % 3]}" dist="${dist[Math.floor(i / 3) % 3]}" dir="5400000" sy="-100000" algn="bl" rotWithShape="0"/>`
}

/** glow sizes of the gallery, EMU (5, 8, 11, 18 pt) */
export const GLOW_SIZES = [63500, 101600, 139700, 228600] as const

export function glowPresetXml(size: number, schemeSlot: string): string {
  return `<a:glow rad="${size}"><a:schemeClr val="${schemeSlot}"><a:satMod val="175000"/><a:alpha val="40000"/></a:schemeClr></a:glow>`
}

/** soft edge sizes of the gallery, EMU (1, 2.5, 5, 10, 25, 50 pt) */
export const SOFT_EDGE_SIZES = [12700, 31750, 63500, 127000, 317500, 635000] as const

/** bevel gallery, in order; circle is the default (written without prst) */
export const BEVEL_PRESETS = [
  'circle',
  'relaxedInset',
  'cross',
  'coolSlant',
  'angle',
  'softRound',
  'convex',
  'slope',
  'divot',
  'riblet',
  'hardEdge',
  'artDeco',
] as const

/** the 12 preset effect combinations (Picture Effects → Preset) */
export function effectsPresetXml(i: number): { effects: string; scene3d: string; sp3d: string } {
  const bevel = (prst?: string) => `<a:sp3d><a:bevelT${prst ? ` prst="${prst}"` : ''}/></a:sp3d>`
  const list: [string, string][] = [
    ['', ''],
    [shadowPresetXml('outer', 0), bevel()],
    [shadowPresetXml('outer', 1), bevel('relaxedInset')],
    [shadowPresetXml('outer', 4), bevel('softRound')],
    [shadowPresetXml('inner', 4), bevel('angle')],
    [glowPresetXml(101600, 'accent1') + shadowPresetXml('outer', 1), bevel()],
    [shadowPresetXml('perspective', 0), bevel('convex')],
    [reflectionPresetXml(0), bevel('coolSlant')],
    [shadowPresetXml('outer', 0), bevel('slope')],
    [glowPresetXml(63500, 'accent2'), bevel('cross')],
    [shadowPresetXml('outer', 2), bevel('hardEdge')],
    [shadowPresetXml('outer', 7), bevel('artDeco')],
  ]
  const [effects, sp3d] = list[i % list.length]!
  return { effects, scene3d: effects || sp3d ? SCENE_THREE_PT : '', sp3d }
}

/** Color → Recolor gallery, in order (dark/light variants follow, one per theme slot) */
export const RECOLOR_BASIC = [
  'none',
  'grayscale',
  'sepia',
  'washout',
  'bw25',
  'bw50',
  'bw75',
] as const
export const RECOLOR_DARK_SLOTS = [
  'tx2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
] as const
export const RECOLOR_LIGHT_SLOTS = [
  'bg2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
] as const

/** Color → Recolor gallery: blip colour elements for each kind */
export function recolorXml(kind: string): string {
  switch (kind) {
    case 'grayscale':
      return '<a:grayscl/>'
    case 'sepia':
      return '<a:duotone><a:prstClr val="black"/><a:srgbClr val="D9C3A5"><a:tint val="50000"/><a:satMod val="180000"/></a:srgbClr></a:duotone>'
    case 'washout':
      return '<a:lum bright="70000" contrast="-70000"/>'
    case 'bw25':
      return '<a:biLevel thresh="25000"/>'
    case 'bw50':
      return '<a:biLevel thresh="50000"/>'
    case 'bw75':
      return '<a:biLevel thresh="75000"/>'
  }
  const dark = /^dark:(\w+)$/.exec(kind)
  if (dark)
    return `<a:duotone><a:schemeClr val="${dark[1]}"><a:shade val="45000"/><a:satMod val="135000"/></a:schemeClr><a:prstClr val="white"/></a:duotone>`
  const light = /^light:(\w+)$/.exec(kind)
  if (light)
    return `<a:duotone><a:prstClr val="black"/><a:schemeClr val="${light[1]}"><a:tint val="45000"/><a:satMod val="400000"/></a:schemeClr></a:duotone>`
  const color = /^color:([0-9A-Fa-f]{6})$/.exec(kind)
  if (color)
    return `<a:duotone><a:prstClr val="black"/><a:srgbClr val="${color[1]!.toUpperCase()}"><a:tint val="45000"/><a:satMod val="400000"/></a:srgbClr></a:duotone>`
  return ''
}

/** Corrections gallery: sharpen/soften steps, and the brightness × contrast grid steps */
export const SHARPEN_STEPS = [-0.5, -0.25, 0, 0.25, 0.5] as const
export const BRIGHT_CONTRAST_STEPS = [-0.4, -0.2, 0, 0.2, 0.4] as const
/** Color gallery: saturation (fraction) and temperature (kelvin) steps */
export const SATURATION_STEPS = [0, 0.33, 0.66, 1, 2, 3, 4] as const
export const TEMPERATURE_STEPS = [4700, 5300, 5900, 6500, 7200, 8800, 11200] as const
/** Transparency gallery steps */
export const TRANSPARENCY_STEPS = [0, 0.15, 0.3, 0.5, 0.65, 0.8, 0.95] as const

/** the 22 artistic effects (a14 names), in gallery order after None */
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

/** 3-D Rotation gallery: parallel (isometric and off-axis) cameras, in order */
export const CAMERA_PARALLEL = [
  'isometricOffAxis1Right',
  'isometricOffAxis1Left',
  'isometricOffAxis2Right',
  'isometricOffAxis2Left',
  'isometricOffAxis1Top',
  'isometricOffAxis2Top',
  'isometricOffAxis3Bottom',
  'isometricOffAxis4Bottom',
  'isometricLeftDown',
  'isometricRightUp',
  'isometricTopUp',
  'isometricBottomDown',
] as const

/** 3-D Rotation gallery: perspective cameras, in order */
export const CAMERA_PERSPECTIVE = [
  'perspectiveLeft',
  'perspectiveRight',
  'perspectiveBelow',
  'perspectiveAbove',
  'perspectiveRelaxedModerately',
  'perspectiveRelaxed',
  'perspectiveContrastingLeftFacing',
  'perspectiveContrastingRightFacing',
  'perspectiveHeroicExtremeLeftFacing',
  'perspectiveHeroicExtremeRightFacing',
  'perspectiveAboveLeftFacing',
  'perspectiveAboveRightFacing',
] as const

/** Picture Border → Weight, points */
export const LINE_WEIGHTS_PT = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6] as const

/** Picture Border → Dashes (a:prstDash values), in order */
export const LINE_DASHES = [
  'solid',
  'sysDot',
  'sysDash',
  'dash',
  'dashDot',
  'lgDash',
  'lgDashDot',
  'lgDashDotDot',
] as const

/** on/off lengths of a dash pattern, in line widths */
export const DASH_PATTERNS: Record<string, readonly number[]> = {
  sysDot: [1, 1],
  sysDash: [3, 1],
  sysDashDot: [3, 1, 1, 1],
  sysDashDotDot: [3, 1, 1, 1, 1, 1],
  dot: [1, 3],
  dash: [4, 3],
  dashDot: [4, 3, 1, 3],
  lgDash: [8, 3],
  lgDashDot: [8, 3, 1, 3],
  lgDashDotDot: [8, 3, 1, 3, 1, 3],
}
