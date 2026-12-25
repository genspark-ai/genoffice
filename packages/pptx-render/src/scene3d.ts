/**
 * Shape extrusion for <a:scene3d> + <a:sp3d>: builds the projected, shaded face polygons
 * PowerPoint draws for a 3D shape (front cap, back cap, side walls).
 *
 * Camera preset angles and light-rig definitions are the MS-OI29500 values (measured
 * against MS Office; same data set LibreOffice uses, see LO tdf#70039).
 * Angles rx/ry/rz are degrees; MS Office rotates first around y (lon), then x (lat),
 * then z (rev), in a left-handed frame with x right, y down, z toward the viewer.
 */

export interface Scene3DProps {
  cameraPreset: string
  cameraRot?: { lat: number; lon: number; rev: number }
  /** Field of view of a perspective camera, 60000ths of a degree; absent: the preset's own */
  cameraFov?: number
  lightRig?: string
  lightDir?: string
  lightRot?: { lat: number; lon: number; rev: number }
  extrusionEmu?: number
  zEmu?: number
  extrusionColor?: string
  material?: string
  bevelTop?: { wEmu: number; hEmu: number; preset: string }
  bevelBottom?: { wEmu: number; hEmu: number; preset: string }
  /** sp3d contourW and contourClr: a line of that width around the whole 3-D shape */
  contour?: { wEmu: number; color: string }
}

export interface ExtrusionFaceRender {
  /** Projected face as an SVG path (local px relative to the shape box top-left; caps carry hole subpaths) */
  path: string
  /** Pre-shaded solid color ('#RRGGBB'), 'transparent' for wireframe edges */
  color: string
  /** Front cap: the adapter may substitute the shape's own (gradient/image) fill */
  front?: boolean
  stroke?: string
  strokeWidthPx?: number
  /** The shape's own line on its flat outline: the adapter draws it as the shape's stroke (dash, cap, join) */
  outline?: true
  /** Over a bitmap front: a wash of black or white ('#RRGGBBAA') that dims or lifts the picture under it */
  veil?: true
  /** A bevel strip that stands higher than the front cap, drawn after it */
  over?: true
  /** A strip of a smooth bevel: its colour at the outer and the inner edge, and the line (x0 y0 x1 y1) from the one to the other; `color` is its mean */
  blend?: { from: string; to: string; axis: number[] }
}

/** The light on a piece of a bitmap: what its pixels are multiplied by, per channel, and the highlight added (0..255) */
export interface ReliefLight {
  gain: [number, number, number]
  add: number
}

/** One lit piece of a bitmap's surface: a strip of its bevel or a wall */
export interface ReliefFaceRender extends ReliefLight {
  /** Where the piece is drawn: a polygon, local px */
  dst: number[]
  /** The triangle of the flat frame it shows; absent when that is `dst` itself */
  src?: number[]
  /** It stands higher than the raised face and is drawn after it */
  over?: boolean
  /** A strip of a round bevel: the light at its inner edge, and the line (x0 y0 x1 y1) from the outer edge, where `gain` and `add` hold, to the inner */
  inner?: ReliefLight & { axis: number[] }
}

export interface ReliefRender {
  /** Walls and bevel strips, painter order */
  faces: ReliefFaceRender[]
  /** The raised face: its drawn outline and the map of its plane; absent when the bitmap stays where it is */
  cap?: { path: string; plane: number[] }
  /** The light on the face itself */
  face: ReliefLight
}

export interface ExtrusionRender {
  /** Painter order: farthest first */
  faces: ExtrusionFaceRender[]
  /** legacyWireframe material: faces carry no fill, only edges */
  wireframe?: boolean
  /** Projected silhouette the shape's shadow/glow is cast from (front cap or bevel outline) */
  shadowPath?: string
  /** Straight-on bevel: the faces stay inside the flat outline, so flat-geometry effects still apply */
  flat?: boolean
  /** The shape's own fill where its material makes the front see-through: what the shadow is cast with */
  casterColor?: string
  /** `shadowPath` lies where the shadow falls, the offset already in it */
  shadowPlaced?: boolean
  /** A placed shadow is blurred in the shape's plane: how much narrower that is seen from here */
  shadowBlurScale?: number
  /** Bitmap front: where its plane is drawn, a row-major 3x3 map of local px (see `projectPlanePoint`) */
  plane?: number[]
  /** Bitmap front under a bevel: the same surface as a mesh that carries the bitmap */
  relief?: ReliefRender
}

export function isSheerColor(color: string): boolean {
  return /^#[0-9a-fA-F]{8}$/.test(color) && color.slice(7).toLowerCase() !== 'ff'
}

/** The face whose fill backs the shadow silhouette: the front cap, else the last filled face (wireframes have none). */
export function extrusionFrontFace(faces: ExtrusionFaceRender[]): ExtrusionFaceRender | undefined {
  return (
    faces.find((f) => f.front) ?? faces.filter((f) => f.color !== 'transparent' && !f.over).at(-1)
  )
}

export interface ShadowCaster {
  path: string
  /** Absent: the shape's own fill */
  color?: string
  /** Only its shadow is drawn: the faces above let it show */
  alone?: boolean
  /** The path is where the shadow falls: it is drawn with no offset */
  placed?: boolean
  /** Its blur, of the flat shadow's */
  blurScale?: number
}

/**
 * What casts the shadow or glow under the faces. PowerPoint draws the whole shadow, as strong
 * as the fill is opaque whatever the material, and the faces over it.
 */
export function extrusionShadowCaster(ext: ExtrusionRender): ShadowCaster | undefined {
  const front = extrusionFrontFace(ext.faces)
  if (!ext.shadowPath || !front) return undefined
  if (ext.shadowPlaced)
    return {
      path: ext.shadowPath,
      color: ext.casterColor ?? front.color,
      alone: true,
      placed: true,
      ...(ext.shadowBlurScale != null ? { blurScale: ext.shadowBlurScale } : {}),
    }
  if (front.front) return { path: ext.shadowPath }
  return isSheerColor(front.color)
    ? { path: ext.shadowPath, color: ext.casterColor ?? front.color, alone: true }
    : { path: ext.shadowPath, color: front.color }
}

const casterOf = (
  faces: ExtrusionFaceRender[],
  fill: string,
): { casterColor: string } | undefined => {
  const front = extrusionFrontFace(faces)
  return front && !front.front && isSheerColor(front.color) && front.color !== fill
    ? { casterColor: fill }
    : undefined
}

interface CameraPreset {
  parallel: boolean
  rx: number // deg, rotation around x (latitude)
  ry: number // deg, rotation around y (longitude)
  rz: number // deg, rotation around z (revolution)
  ox: number // projection origin, fraction of width from center
  oy: number
  skewAmount: number // % of depth, parallel cameras only
  skewAngle: number // deg
  vx: number // eye offset, 1/100 mm, perspective only
  vy: number
  vz: number // eye distance, 1/100 mm, perspective only
}

const D = 1 / 60000
const cam = (
  parallel: boolean,
  rx: number,
  ry: number,
  rz: number,
  ox = 0,
  oy = 0,
  skewAmount = 0,
  skewAngle = 0,
  vx = 0,
  vy = 0,
  vz = 0,
): CameraPreset => ({
  parallel,
  rx: rx * D,
  ry: ry * D,
  rz: rz * D,
  ox,
  oy,
  skewAmount,
  skewAngle,
  vx,
  vy,
  vz,
})

/** ST_PresetCameraType → rotation/projection values ([MS-OI29500], angles in 1/60000°). */
const CAMERA_PRESETS: Record<string, CameraPreset> = {
  isometricBottomDown: cam(true, 2124000, 18882000, 17988000),
  isometricBottomUp: cam(true, 2124000, 2718000, 3612000),
  isometricLeftDown: cam(true, 2100000, 2700000, 0),
  isometricLeftUp: cam(true, 19500000, 2700000, 0),
  isometricOffAxis1Left: cam(true, 1080000, 3840000, 0),
  isometricOffAxis1Right: cam(true, 1080000, 20040000, 0),
  isometricOffAxis1Top: cam(true, 18078000, 18390000, 3456000),
  isometricOffAxis2Left: cam(true, 1080000, 1560000, 0),
  isometricOffAxis2Right: cam(true, 1080000, 17760000, 0),
  isometricOffAxis2Top: cam(true, 18078000, 3210000, 18144000),
  isometricOffAxis3Bottom: cam(true, 3522000, 18390000, 18144000),
  isometricOffAxis3Left: cam(true, 20520000, 3840000, 0),
  isometricOffAxis3Right: cam(true, 20520000, 20040000, 0),
  isometricOffAxis4Bottom: cam(true, 3522000, 3210000, 3456000),
  isometricOffAxis4Left: cam(true, 20520000, 1560000, 0),
  isometricOffAxis4Right: cam(true, 20520000, 17760000, 0),
  isometricRightDown: cam(true, 19500000, 18900000, 0),
  isometricRightUp: cam(true, 2100000, 18900000, 0),
  isometricTopDown: cam(true, 19476000, 2718000, 17988000),
  isometricTopUp: cam(true, 19476000, 18882000, 3612000),
  legacyObliqueBottom: cam(true, 0, 0, 0, 0, 0.5, 50, 90),
  legacyObliqueBottomLeft: cam(true, 0, 0, 0, -0.5, 0.5, 50, 45),
  legacyObliqueBottomRight: cam(true, 0, 0, 0, 0.5, 0.5, 50, 135),
  legacyObliqueFront: cam(true, 0, 0, 0),
  legacyObliqueLeft: cam(true, 0, 0, 0, -0.5, 0, 50, -360),
  legacyObliqueRight: cam(true, 0, 0, 0, 0.5, 0, 50, 180),
  legacyObliqueTop: cam(true, 0, 0, 0, 0, -0.5, 50, -90),
  legacyObliqueTopLeft: cam(true, 0, 0, 0, -0.5, -0.5, 50, -45),
  legacyObliqueTopRight: cam(true, 0, 0, 0, 0.5, -0.5, 50, -135),
  legacyPerspectiveBottom: cam(false, 0, 0, 0, 0, 0.5, 50, 90, 0, 3472, 25000),
  legacyPerspectiveBottomLeft: cam(false, 0, 0, 0, -0.5, 0.5, 50, 45, -3472, 3472, 25000),
  legacyPerspectiveBottomRight: cam(false, 0, 0, 0, 0.5, 0.5, 50, 135, 3472, 3472, 25000),
  legacyPerspectiveFront: cam(false, 0, 0, 0, 0, 0, 0, 0, 0, 0, 25000),
  legacyPerspectiveLeft: cam(false, 0, 0, 0, -0.5, 0, 50, -360, -3472, 0, 25000),
  legacyPerspectiveRight: cam(false, 0, 0, 0, 0.5, 0, 50, 180, 3472, 0, 25000),
  legacyPerspectiveTop: cam(false, 0, 0, 0, 0, -0.5, 50, -90, 0, -3472, 25000),
  legacyPerspectiveTopLeft: cam(false, 0, 0, 0, -0.5, -0.5, 50, -45, -3472, -3472, 25000),
  legacyPerspectiveTopRight: cam(false, 0, 0, 0, 0.5, -0.5, 50, -135, 3472, -3472, 25000),
  obliqueBottom: cam(true, 0, 0, 0, 0, 0.5, 30, 90),
  obliqueBottomLeft: cam(true, 0, 0, 0, -0.5, 0.5, 30, 45),
  obliqueBottomRight: cam(true, 0, 0, 0, 0.5, 0.5, 30, 135),
  obliqueLeft: cam(true, 0, 0, 0, -0.5, 0, 30, -360),
  obliqueRight: cam(true, 0, 0, 0, 0.5, 0, 30, 180),
  obliqueTop: cam(true, 0, 0, 0, 0, -0.5, 30, -90),
  obliqueTopLeft: cam(true, 0, 0, 0, -0.5, -0.5, 30, -45),
  obliqueTopRight: cam(true, 0, 0, 0, 0.5, -0.5, 30, -135),
  orthographicFront: cam(true, 0, 0, 0),
  perspectiveAbove: cam(false, 20400000, 0, 0, 0, 0, 0, 0, 0, 0, 38451),
  perspectiveAboveLeftFacing: cam(false, 2358000, 858000, 20466000, 0, 0, 0, 0, 0, 0, 38451),
  perspectiveAboveRightFacing: cam(false, 2358000, 20742000, 1134000, 0, 0, 0, 0, 0, 0, 38451),
  perspectiveBelow: cam(false, 1200000, 0, 0, 0, 0, 0, 0, 0, 0, 38451),
  perspectiveContrastingLeftFacing: cam(false, 624000, 2634000, 21384000, 0, 0, 0, 0, 0, 0, 38451),
  perspectiveContrastingRightFacing: cam(false, 624000, 18966000, 216000, 0, 0, 0, 0, 0, 0, 38451),
  perspectiveFront: cam(false, 0, 0, 0, 0, 0, 0, 0, 0, 0, 38451),
  perspectiveHeroicExtremeLeftFacing: cam(
    false,
    486000,
    2070000,
    21426000,
    0,
    0,
    0,
    0,
    0,
    0,
    18981,
  ),
  perspectiveHeroicExtremeRightFacing: cam(
    false,
    486000,
    19530000,
    174000,
    0,
    0,
    0,
    0,
    0,
    0,
    18981,
  ),
  perspectiveHeroicLeftFacing: cam(false, 20940000, 858000, 156000, 0, 0, 0, 0, 0, 0, 38451),
  perspectiveHeroicRightFacing: cam(false, 20940000, 20742000, 21444000, 0, 0, 0, 0, 0, 0, 38451),
  perspectiveLeft: cam(false, 0, 1200000, 0, 0, 0, 0, 0, 0, 0, 38451),
  perspectiveRelaxed: cam(false, 18576000, 0, 0, 0, 0, 0, 0, 0, 0, 38451),
  perspectiveRelaxedModerately: cam(false, 19488000, 0, 0, 0, 0, 0, 0, 0, 0, 38451),
  perspectiveRight: cam(false, 0, 20400000, 0, 0, 0, 0, 0, 0, 0, 38451),
}

interface RigLight {
  r: number
  g: number
  b: number
  x: number
  y: number
  z: number
  diffuse: boolean
  /** false for a fill light, which leaves no highlight on a bevel or its face */
  highlight: boolean
}

interface LightRig {
  ambient: number
  lights: RigLight[]
}

const L = (
  r: number,
  g: number,
  b: number,
  x: number,
  y: number,
  z: number,
  diffuse = true,
  highlight = true,
): RigLight => ({ r, g, b, x, y, z, diffuse, highlight })

/** ST_LightRigType → ambient + individual lights ([MS-OI29500]; direction = travel direction of the light). */
const LIGHT_RIGS: Record<string, LightRig> = {
  balanced: {
    ambient: 0.13,
    lights: [
      L(1.05, 1.05, 1.05, 0.5263, -0.4092, -0.7453),
      L(1, 1, 1, -0.9386, 0.3426, -0.041),
      L(0.5, 0.5, 0.5, 0.0934, 0.763, 0.6396),
    ],
  },
  brightRoom: {
    ambient: 1.5,
    // the bands its two side lights reach fall off evenly to the face: no highlight in them
    lights: [
      L(1, 1, 1, 0, -1, 0, true, false),
      L(1, 1, 1, 0.8227, -0.1882, -0.5364, false),
      L(-0.5, -0.5, -0.5, 0, 0, -1),
      L(0.5, 0.5, 0.5, 0, 1, 0, true, false),
    ],
  },
  chilly: {
    ambient: 0.11,
    lights: [
      L(0.31, 0.32, 0.32, 0.6574, -0.7316, -0.1806),
      L(0.45, 0.45, 0.45, -0.3539, -0.1505, -0.9231, true, false),
      L(1.03, 1.02, 1.15, 0.672, -0.6185, -0.4073),
      L(0.41, 0.45, 0.48, -0.5781, 0.7976, 0.1722),
    ],
  },
  contrasting: { ambient: 1, lights: [L(1, 1, 1, 0, -1, 0, false), L(1, 1, 1, 0, 1, 0, false)] },
  flat: {
    ambient: 1,
    lights: [
      L(0.821, 0.821, 0.821, -0.9546, -0.1619, -0.2502, false),
      L(2.072, 2.54, 2.91, 0.0009, 0.8605, 0.5095, false),
      L(3.843, 3.843, 3.843, 0.6574, -0.7316, -0.1806, false),
    ],
  },
  flood: {
    ambient: 0.13,
    lights: [
      L(1.1, 1.1, 1.1, 0.5685, -0.7651, -0.3022),
      L(1.1, 1.1, 1.1, -0.2366, -0.9595, -0.1531),
      L(0.55, 0.55, 0.55, -0.8982, 0.1386, -0.4171),
    ],
  },
  freezing: {
    ambient: 0,
    lights: [
      L(0.53, 0.567, 0.661, 0.6574, -0.7316, -0.1806),
      L(0.37, 0.461, 0.461, -0.2781, -0.4509, -0.8482, true, false),
      L(0.649, 0.638, 0.904, 0.672, -0.6185, -0.4073),
      L(0.971, 1.19, 1.363, -0.1825, 0.968, 0.1722),
    ],
  },
  glow: { ambient: 1, lights: [L(1, 1, 1, 0, -1, 0), L(0.7, 0.7, 0.7, 0, 1, 0)] },
  harsh: {
    ambient: 0.28,
    lights: [
      L(0.88, 0.88, 0.88, 0.6689, -0.6755, -0.3104),
      L(0.88, 0.88, 0.88, -0.592, -0.7371, -0.326),
    ],
  },
  legacyFlat1: {
    ambient: 0.305,
    lights: [L(0.58, 0.58, 0.58, 0, 0, -0.2), L(0.29, 0.29, 0.29, 0, 0, -0.2)],
  },
  legacyFlat2: {
    ambient: 0.305,
    lights: [L(0.58, 0.58, 0.58, -1, -1, -0.2), L(0.29, 0.29, 0.29, 0, 1, -0.2)],
  },
  legacyFlat3: {
    ambient: 0.305,
    lights: [L(0.58, 0.58, 0.58, 0, -1, -0.2), L(0.29, 0.29, 0.29, 0, 1, -0.2)],
  },
  legacyFlat4: {
    ambient: 0.305,
    lights: [L(0.58, 0.58, 0.58, 1, -1, -0.2), L(0.29, 0.29, 0.29, 0, 1, -0.2)],
  },
  legacyHarsh1: {
    ambient: 0.061,
    lights: [L(0.793, 0.793, 0.793, 0, 0, -0.2), L(0.214, 0.214, 0.214, 0, 0, -0.2)],
  },
  legacyHarsh2: {
    ambient: 0.061,
    lights: [L(0.793, 0.793, 0.793, -1, -1, -0.2), L(0.214, 0.214, 0.214, 0, 1, -0.2)],
  },
  legacyHarsh3: {
    ambient: 0.061,
    lights: [L(0.793, 0.793, 0.793, 0, -1, -0.2), L(0.214, 0.214, 0.214, 0, 1, -0.2)],
  },
  legacyHarsh4: {
    ambient: 0.061,
    lights: [L(0.793, 0.793, 0.793, 1, -1, -0.2), L(0.214, 0.214, 0.214, 0, 1, -0.2)],
  },
  legacyNormal1: {
    ambient: 0.153,
    lights: [L(0.671, 0.671, 0.671, 0, 0, -0.2), L(0.183, 0.183, 0.183, 0, 0, -0.2)],
  },
  legacyNormal2: {
    ambient: 0.153,
    lights: [L(0.671, 0.671, 0.671, -1, -1, -0.2), L(0.183, 0.183, 0.183, 0, 1, -0.2)],
  },
  legacyNormal3: {
    ambient: 0.153,
    lights: [L(0.671, 0.671, 0.671, 0, -1, -0.2), L(0.183, 0.183, 0.183, 0, 1, -0.2)],
  },
  legacyNormal4: {
    ambient: 0.153,
    lights: [L(0.671, 0.671, 0.671, 1, -1, -0.2), L(0.183, 0.183, 0.183, 0, 1, -0.2)],
  },
  morning: {
    ambient: 0,
    lights: [
      L(0.669, 0.648, 0.596, 0.6574, -0.7316, -0.1806),
      L(0.459, 0.454, 0.385, -0.2781, -0.4509, -0.8482, true, false),
      L(0.9, 0.86, 0.83, 0.672, -0.6185, -0.4073),
      L(0.911, 0.846, 0.728, -0.1825, 0.968, 0.1722),
    ],
  },
  // the table's ambient of 0.3 leaves the face and every band of PowerPoint's circle bevel 0.14 short
  soft: { ambient: 0.44, lights: [L(0.8, 0.8, 0.8, -0.6897, 0.2484, -0.6802)] },
  sunrise: {
    ambient: 0,
    lights: [
      L(0.667, 0.63, 0.527, 0.6574, -0.7316, -0.1806),
      L(0.459, 0.459, 0.371, -0.2781, -0.4509, -0.8482, true, false),
      L(0.826, 0.712, 0.638, 0.672, -0.6185, -0.4073),
      // 0.7 of the table: the band this light alone reaches is as bright as under morning
      L(1.058, 0.923, 0.696, -0.1825, 0.968, 0.1722),
    ],
  },
  sunset: {
    ambient: 0,
    lights: [
      L(0.672, 0.169, 0.169, 0.6574, -0.7316, -0.1806),
      L(0.459, 0.448, 0.327, 0.0922, -0.3551, -0.9303, true, false),
      L(0.775, 0.612, 0.502, 0.672, -0.6185, -0.4073),
      L(0.761, 0.69, 0.397, -0.424, 0.8891, 0.1722),
    ],
  },
  threePt: {
    ambient: 0,
    lights: [
      L(1.141, 1.141, 1.141, -0.6515, -0.2693, -0.7093),
      L(0.5, 0.5, 0.5, 0.8482, 0.2469, -0.4686),
      L(1, 1, 1, 0.5634, -0.2812, 0.7769),
    ],
  },
  twoPt: {
    ambient: 0.25,
    lights: [
      L(0.84, 0.84, 0.84, 0.5266, -0.4089, -0.7454),
      L(0.3, 0.3, 0.3, -0.8983, 0.2365, -0.3704),
    ],
  },
}

/** lightRig dir attribute → clockwise rig rotation around z (degrees); 't' is the preset's own orientation. */
const RIG_DIR_DEG: Record<string, number> = {
  t: 0,
  tr: 45,
  r: 90,
  br: 135,
  b: 180,
  bl: 225,
  l: 270,
  tl: 315,
}

type Vec3 = [number, number, number]
type Mat3 = [number, number, number, number, number, number, number, number, number]

const IDENT: Mat3 = [1, 0, 0, 0, 1, 0, 0, 0, 1]

function matMul(a: Mat3, b: Mat3): Mat3 {
  const o = new Array(9).fill(0) as unknown as Mat3
  for (let r = 0; r < 3; r++)
    for (let c = 0; c < 3; c++)
      o[r * 3 + c] = a[r * 3]! * b[c]! + a[r * 3 + 1]! * b[3 + c]! + a[r * 3 + 2]! * b[6 + c]!
  return o
}

function apply(m: Mat3, v: Vec3): Vec3 {
  return [
    m[0] * v[0] + m[1] * v[1] + m[2] * v[2],
    m[3] * v[0] + m[4] * v[1] + m[5] * v[2],
    m[6] * v[0] + m[7] * v[1] + m[8] * v[2],
  ]
}

const rad = (deg: number) => (deg * Math.PI) / 180

// Left-handed frame: x right, y down, z toward the viewer (matches the MS-OI29500 tables).
const rotX = (a: number): Mat3 => [
  1,
  0,
  0,
  0,
  Math.cos(a),
  Math.sin(a),
  0,
  -Math.sin(a),
  Math.cos(a),
]
const rotY = (a: number): Mat3 => [
  Math.cos(a),
  0,
  -Math.sin(a),
  0,
  1,
  0,
  Math.sin(a),
  0,
  Math.cos(a),
]
const rotZ = (a: number): Mat3 => [
  Math.cos(a),
  Math.sin(a),
  0,
  -Math.sin(a),
  Math.cos(a),
  0,
  0,
  0,
  1,
]

/** MS Office camera rotation: first lon (y), then lat (x), then rev (z). */
function cameraMatrix(latDeg: number, lonDeg: number, revDeg: number): Mat3 {
  return matMul(rotZ(rad(revDeg)), matMul(rotX(rad(latDeg)), rotY(rad(lonDeg))))
}

// EMU→px at the render viewport's 96dpi logical scale is handled by the caller; the
// perspective eye distance is defined in 1/100 mm and converted here (96 px / 25.4 mm).
const PX_PER_MM100 = 96 / 2540

function parseRgb(color: string): [number, number, number] {
  const h = (color ?? '').trim().replace(/^#/, '')
  if (/^[0-9a-fA-F]{6}([0-9a-fA-F]{2})?$/.test(h)) {
    return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)]
  }
  const m = /rgba?\((\d+)[,\s]+(\d+)[,\s]+(\d+)/.exec(color)
  if (m) return [Number(m[1]), Number(m[2]), Number(m[3])]
  return [128, 128, 128]
}

const toHex = (n: number) =>
  Math.max(0, Math.min(255, Math.round(n)))
    .toString(16)
    .padStart(2, '0')

/**
 * `rim` darkens what turns away from the eye; `unlit` is the one tone of a material no light
 * shapes. `tone` is how much of the lit colour is left under a `coat` of white, `sheen` the
 * strength of its highlight, `alpha` how much of what lies behind the surface it hides. Where
 * a term is a list it is [constant, per unit the surface faces the eye]; the coat has a third,
 * per unit of light squared
 */
interface MaterialParams {
  diffuse: number
  ambient: number
  rim?: number
  unlit?: number
  tone?: [number, number]
  coat?: [number, number, number]
  sheen?: number
  alpha?: [number, number]
  /** A wide glow round each light's mirror image, added to the coat */
  halo?: number
  /** The sharp highlight a see-through surface shows at full strength, of its highlight */
  gloss?: number
}
const LAMBERT: MaterialParams = { diffuse: 1, ambient: 1 }
// PowerPoint's rectangle of 36 pt depth under isometricLeftDown: matte, warmMatte and plastic
// are the default to the digit; metal and softEdge a twentieth lighter; dkEdge 0.8 of it on
// the face and both walls; flat one tone, 0.965 of the fill, on all three
const MATERIALS: Record<string, MaterialParams> = {
  metal: { diffuse: 1.05, ambient: 1 },
  softEdge: { diffuse: 1.05, ambient: 1 },
  legacyMetal: { diffuse: 0.55, ambient: 0.6 },
  dkEdge: { diffuse: 1, ambient: 1, rim: 0.55 },
  flat: { diffuse: 1, ambient: 1, unlit: 0.965 },
  // Fitted on PowerPoint's 4472C4 over white, eleven surfaces of each: the face straight on, under
  // isometricTopUp and isometricLeftDown, upright walls, and bevel strips leaning 9 and 22 degrees.
  // powder D5EDFE / C4D8FA / BCD0F2 on the three faces, translucentPowder ABCDFE / CFDEFA / C5D7F3,
  // clear ECF0FA / A6BCE5 / A7BDE7 (the default 4A7ACF / 4777CC / 4676CB). clear is the default
  // colour, the less opaque the more it faces the eye, with white lines where a bevel turns
  // through a light's mirror image; translucentPowder the other way round, its coat lighter
  // the nearer a light's mirror image (five faces and walls under the two cameras)
  powder: { diffuse: 1, ambient: 1, tone: [0.16, 0.42], coat: [0.28, 0, 0.34], sheen: 0.22 },
  translucentPowder: {
    diffuse: 1,
    ambient: 1,
    tone: [0.84, 0],
    coat: [-0.025, 0.2, 0],
    halo: 0.451,
    sheen: 0.76,
    alpha: [-0.463, 1.5],
  },
  clear: { diffuse: 1, ambient: 1, alpha: [0.99, -0.88], gloss: 1.6 },
}

const FLAT_HALO = 0.11
// powder on a plane with no bevel and no depth: the default with a stronger highlight
const POWDER_PLANE: MaterialParams = { diffuse: 1, ambient: 1, sheen: 3.1 }

// The highlight of every surface, face, wall and bevel strip alike: each light mirrored in the
// surface and seen by the eye. Fitted on the face and walls of PowerPoint's rectangle under its
// 25 gallery cameras (61 surfaces, all within 0.12 of the face's luminance)
const SHEEN = 0.295
const SHEEN_POWER = 9

/**
 * What a surface's colour is multiplied by and the highlight added (0..255); `view` is the
 * eye's direction in the frame of `normal`. The rig table lights as PowerPoint does once its
 * vertical sense is mirrored: the top wall of its rectangle is 0.69 of the face, the bottom 0.92.
 */
function surfaceLight(
  normal: Vec3,
  view: Vec3,
  rig: LightRig,
  lightXf: Mat3,
  mat: MaterialParams = LAMBERT,
): { f: number[]; s: number; a?: number; g?: number } {
  if (mat.unlit) return { f: [mat.unlit, mat.unlit, mat.unlit], s: 0 }
  const ambient = rig.ambient * mat.ambient
  const f = [ambient, ambient, ambient]
  const facing = normal[0] * view[0] + normal[1] * view[1] + normal[2] * view[2]
  let spec = 0
  let glint = 0
  let halo = 0
  for (const l of rig.lights) {
    // the table names where a light travels, in MSO's rig frame: (x, y, z) → (-y, x, z) on screen
    const dir = apply(lightXf, [-l.y, l.x, l.z])
    const len = Math.hypot(dir[0], dir[1], dir[2]) || 1
    const t: Vec3 = [-dir[0] / len, dir[1] / len, -dir[2] / len]
    const d = normal[0] * t[0] + normal[1] * t[1] + normal[2] * t[2]
    if (l.diffuse && d > 0) {
      f[0]! += d * l.r * mat.diffuse
      f[1]! += d * l.g * mat.diffuse
      f[2]! += d * l.b * mat.diffuse
    }
    const power = Math.max(l.r, l.g, l.b)
    if (power <= 0 || !l.highlight) continue
    // a light behind the surface is mirrored too: PowerPoint's walls show its glint
    const seen = 2 * d * facing - (t[0] * view[0] + t[1] * view[1] + t[2] * view[2])
    if (seen > 0) spec += Math.pow(seen, SHEEN_POWER) * power
    if (seen > 0 && mat.gloss) glint += Math.pow(seen, 2 * SHEEN_POWER) * power
    if (seen > 0 && mat.halo) halo += seen * seen * power
  }
  if (mat.rim) {
    const k = mat.rim + (1 - mat.rim) * Math.min(1, Math.abs(facing))
    for (let i = 0; i < 3; i++) f[i]! *= k
  }
  const toward = Math.min(1, Math.abs(facing))
  const tone = mat.tone ? mat.tone[0] + mat.tone[1] * toward : 1
  const light = (f[0]! + f[1]! + f[2]!) / 3
  const coat =
    (mat.coat ? mat.coat[0] + mat.coat[1] * toward + mat.coat[2] * light * light : 0) +
    (mat.halo ?? 0) * halo
  const a = mat.alpha ? Math.max(0, Math.min(1, mat.alpha[0] + mat.alpha[1] * toward)) : 1
  return {
    f: tone === 1 ? f : f.map((v) => v * tone),
    s: 255 * (spec * (mat.sheen ?? SHEEN) + coat),
    ...(a < 1 ? { a } : {}),
    ...(a < 1 && mat.gloss ? { g: 255 * glint * (mat.sheen ?? SHEEN) * mat.gloss * (1 - a) } : {}),
  }
}

function shade(
  base: [number, number, number],
  normal: Vec3,
  view: Vec3,
  rig: LightRig,
  lightXf: Mat3,
  mat?: MaterialParams,
): string {
  const { f, s, a, g } = surfaceLight(normal, view, rig, lightXf, mat)
  const c = [0, 1, 2].map((i) => base[i]! * f[i]! + s)
  if (a == null) return rgbHex(c)
  if (!g || g < 0.5 || a <= 0) return rgbHex(c, toHex(a * 255))
  // the highlight is light off the surface, not through it: it is not dimmed with the rest
  return rgbHex(
    c.map((v) => Math.min(255, v) + g / a),
    toHex(a * 255),
  )
}

/**
 * Flatten an absolute M/L/C/Q/Z SVG path (the only commands preset/custGeom paths emit)
 * into closed polygon rings; curves are sampled uniformly.
 */
export function flattenSvgPath(d: string, curveSegs = 10): number[][] {
  const toks = d.trim().split(/[\s,]+/)
  const rings: number[][] = []
  let ring: number[] = []
  let x = 0
  let y = 0
  let i = 0
  // Hostile custGeom paths carry NaN/Infinity/1e400 tokens: bare Number()
  // would push them into rings where Bezier math spreads them and
  // triangulation crashes. Sanitize to 0 and clamp the segment count.
  const segs = Number.isFinite(curveSegs) ? Math.min(Math.max(1, Math.floor(curveSegs)), 32) : 10
  const num = () => {
    const v = Number(toks[i++])
    return Number.isFinite(v) ? v : 0
  }
  const closeRing = () => {
    if (ring.length >= 6) rings.push(ring)
    ring = []
  }
  while (i < toks.length) {
    const t = toks[i++]
    switch (t) {
      case 'M':
        closeRing()
        x = num()
        y = num()
        ring.push(x, y)
        break
      case 'L':
        x = num()
        y = num()
        ring.push(x, y)
        break
      case 'C': {
        const c1x = num()
        const c1y = num()
        const c2x = num()
        const c2y = num()
        const ex = num()
        const ey = num()
        for (let k = 1; k <= segs; k++) {
          const u = k / segs
          const v = 1 - u
          ring.push(
            v * v * v * x + 3 * v * v * u * c1x + 3 * v * u * u * c2x + u * u * u * ex,
            v * v * v * y + 3 * v * v * u * c1y + 3 * v * u * u * c2y + u * u * u * ey,
          )
        }
        x = ex
        y = ey
        break
      }
      case 'Q': {
        const cx1 = num()
        const cy1 = num()
        const ex = num()
        const ey = num()
        for (let k = 1; k <= segs; k++) {
          const u = k / segs
          const v = 1 - u
          ring.push(
            v * v * x + 2 * v * u * cx1 + u * u * ex,
            v * v * y + 2 * v * u * cy1 + u * u * ey,
          )
        }
        x = ex
        y = ey
        break
      }
      case 'Z':
      case 'z':
        closeRing()
        break
      default:
        // Bare coordinate pair after M/L (SVG shorthand) — treat as L.
        if (t !== undefined && Number.isFinite(Number(t))) {
          x = Number(t)
          y = num()
          ring.push(x, y)
        }
        break
    }
  }
  closeRing()
  // Drop consecutive duplicate points (flattened curve endpoints repeat corners).
  return rings.map((r) => {
    const o: number[] = []
    for (let k = 0; k < r.length; k += 2) {
      const n = o.length
      if (n >= 2 && Math.abs(o[n - 2]! - r[k]!) < 0.01 && Math.abs(o[n - 1]! - r[k + 1]!) < 0.01)
        continue
      o.push(r[k]!, r[k + 1]!)
    }
    while (
      o.length >= 4 &&
      Math.abs(o[0]! - o[o.length - 2]!) < 0.01 &&
      Math.abs(o[1]! - o[o.length - 1]!) < 0.01
    )
      o.splice(o.length - 2, 2)
    return o
  })
}

/** Sampled ellipse ring (local px). */
export function ellipseRing(w: number, h: number, segs = 48): number[] {
  const out: number[] = []
  for (let k = 0; k < segs; k++) {
    const a = (k / segs) * 2 * Math.PI
    out.push((w / 2) * (1 + Math.cos(a)), (h / 2) * (1 + Math.sin(a)))
  }
  return out
}

/** Rounded-rect ring (local px), r clamped to half the short side. */
export function roundRectRing(w: number, h: number, r: number, segsPerCorner = 6): number[] {
  const rr = Math.max(0, Math.min(r, w / 2, h / 2))
  if (rr < 0.5) return [0, 0, w, 0, w, h, 0, h]
  const out: number[] = []
  const corner = (cx: number, cy: number, a0: number) => {
    for (let k = 0; k <= segsPerCorner; k++) {
      const a = a0 + (k / segsPerCorner) * (Math.PI / 2)
      out.push(cx + rr * Math.cos(a), cy + rr * Math.sin(a))
    }
  }
  corner(rr, rr, Math.PI) // top-left, sweeping to top edge
  corner(w - rr, rr, -Math.PI / 2)
  corner(w - rr, h - rr, 0)
  corner(rr, h - rr, Math.PI / 2)
  return out
}

/** Even-odd point-in-rings test (local px). */
function insideRings(rings: number[][], x: number, y: number): boolean {
  let inside = false
  for (const r of rings) {
    for (let i = 0, j = r.length - 2; i < r.length; j = i, i += 2) {
      const xi = r[i]!
      const yi = r[i + 1]!
      const xj = r[j]!
      const yj = r[j + 1]!
      if (yi > y !== yj > y && x < ((xj - xi) * (y - yi)) / (yj - yi) + xi) inside = !inside
    }
  }
  return inside
}

// Every perspective preset's eye distance is this over the tangent of half its field of
// view (45° for most, 80° for the heroic extremes), and a file's own fov moves the eye
// along the same rule
const EYE_AT_UNIT_TAN = 38451 * Math.tan(rad(22.5))

/** Eye distance (1/100 mm) of a perspective camera for the scene's field of view */
function eyeDistanceMm100(preset: CameraPreset, fov: number | undefined): number {
  const deg = (fov ?? 0) * D
  // a field of view of 0 or 180° has no eye to put anywhere
  if (preset.parallel || deg <= 0 || deg >= 180) return preset.vz
  return EYE_AT_UNIT_TAN / Math.tan(rad(deg / 2))
}

interface Face3 {
  verts: Vec3[]
  /** A piece of a bitmap's surface where it stands (of a bevel strip `verts` are its footprint on the bitmap's plane) and the flat-frame points it carries */
  raised?: Vec3[]
  uv?: number[]
  /** A strip of a round bevel: how far its section has turned at its outer and inner edge */
  turn?: [number, number]
  normal: Vec3
  kind: 'front' | 'back' | 'side' | 'bevel' | 'backBevel'
  /** A bevel strip that stands higher than the face: the face does not hide it */
  over?: boolean
  /** A bevel strip under the shape's line: it takes the line's colour */
  line?: true
  edges?: [Vec3, Vec3]
  /** A piece of a curve run a little under the next one: drawn so where its colour hides what is behind it */
  lap?: Vec3[]
}

// A bitmap's round bevel is cut finer than a shape's and lit smoothly across each strip
const RELIEF_ROUND_STEPS = 10

function reliefLight(light: { f: number[]; s: number }): ReliefLight {
  const g = (i: number) => Math.round(Math.max(0, light.f[i]!) * 1000) / 1000
  return { gain: [g(0), g(1), g(2)], add: Math.max(0, Math.min(255, Math.round(light.s))) }
}

/**
 * The line across a strip along which its light runs: from its outer edge (a, b) straight
 * over to the level of `inner`, a point of its inner edge.
 */
function stripAxis(a: number[], b: number[], inner: number[]): number[] {
  const ex = b[0]! - a[0]!
  const ey = b[1]! - a[1]!
  const along = ((inner[0]! - a[0]!) * ex + (inner[1]! - a[1]!) * ey) / (ex * ex + ey * ey || 1)
  return [a[0]!, a[1]!, inner[0]! - along * ex, inner[1]! - along * ey]
}

/**
 * The normal of a quarter-round bevel where its section has turned `a` (0 at the walls, a
 * right angle at the face), on an edge that faces `out` in the plane; `rise` over `run` is
 * the bevel's height over its width.
 */
function roundNormal(out: [number, number], a: number, run: number, rise: number): Vec3 {
  const h = rise * Math.cos(a)
  const up = run * Math.sin(a)
  const len = Math.hypot(h, up) || 1
  return [(out[0] * h) / len, (out[1] * h) / len, up / len]
}

/** The rig as a straight-on bevel is lit by it: unlike the walls, its lights turn with the rig's own spin */
function bevelLightXf(scene: Scene3DProps, rigXf: Mat3): Mat3 {
  const revDeg = (scene.lightRot?.rev ?? 0) * D
  return revDeg ? matMul(rotZ(rad(revDeg)), rigXf) : rigXf
}

/** Unit normal of a bevel strip, on the side that faces up out of the shape; null for a strip of no area */
function stripNormal(v: Vec3[]): Vec3 | null {
  const a: Vec3 = [v[1]![0] - v[0]![0], v[1]![1] - v[0]![1], v[1]![2] - v[0]![2]]
  const b: Vec3 = [v[3]![0] - v[0]![0], v[3]![1] - v[0]![1], v[3]![2] - v[0]![2]]
  const n: Vec3 = [a[1] * b[2] - a[2] * b[1], a[2] * b[0] - a[0] * b[2], a[0] * b[1] - a[1] * b[0]]
  const len = Math.hypot(n[0], n[1], n[2])
  if (len < 1e-9) return null
  // v[3] is v[0] moved into the shape: an upright strip faces away from that move
  const up = n[2] !== 0 ? n[2] > 0 : n[0] * b[0] + n[1] * b[1] < 0
  const s = (up ? 1 : -1) / len
  return [n[0] * s, n[1] * s, n[2] * s]
}

interface WireframeLine {
  strokeColor?: string
  strokeWidthPx?: number
  /** A quarter point in px */
  hairlinePx?: number
}

/**
 * The lines of a legacyWireframe shape: PowerPoint draws them black and a quarter point wide
 * (a third of the page behind shows through each line at 96 dpi); the shape's own line is kept
 */
function wireframeLine(line: WireframeLine, least = 0): { stroke: string; strokeWidthPx: number } {
  return line.strokeColor
    ? { stroke: line.strokeColor, strokeWidthPx: Math.max(line.strokeWidthPx ?? 1, least) }
    : { stroke: '#000000', strokeWidthPx: line.hairlinePx ?? 1 / 3 }
}

/** A wireframe straight on with no depth: no face, its outline as lines, the whole shadow under it */
export function wireframeOutline(path: string, fill: string, line: WireframeLine): ExtrusionRender {
  return {
    faces: [
      { path, color: rgbHex(parseRgb(fill), '00') },
      { path, color: 'transparent', ...wireframeLine(line) },
    ],
    shadowPath: path,
    flat: true,
    casterColor: fill,
  }
}

export interface BuildExtrusionInput {
  /** Flattened closed outline rings (local px; holes as additional rings, even-odd) */
  rings: number[][]
  w: number
  h: number
  depthPx: number
  /** sp3d z: whole-shape shift toward the viewer (px) */
  zPx: number
  scene: Scene3DProps
  /** Resolved solid front color (callers reduce gradients to a mid color) */
  frontColor: string
  sideColor: string
  strokeColor?: string
  strokeWidthPx?: number
  /** Front cap keeps the shape's own non-solid fill (adapter substitutes it) */
  frontUsesFill?: boolean
  /** Top bevel: the front cap is inset by `wPx` and the surface falls `hPx` to the outline */
  bevel?: { wPx: number; hPx: number; preset: string }
  /** Bottom bevel: the back cap is inset by `wPx` and the surface runs `hPx` further back from the walls */
  bevelBottom?: { wPx: number; hPx: number; preset: string }
  /** Contour: a line this wide, in this colour, around everything the shape shows */
  contour?: { wPx: number; color: string }
  /** The front is a bitmap the caller draws through `plane`: no front cap, the bevel as veils on its plane */
  texture?: boolean
  /** A quarter point in px: the width of a wireframe's lines */
  hairlinePx?: number
  /** The outer shadow's offset in the shape's own plane (local px): the shadow is laid there and seen through the camera */
  shadowOffset?: { x: number; y: number }
}

/**
 * Camera with no extrusion and only an in-plane rotation (rev around z): the shape is
 * simply rotated in 2D — callers should add this to the node rotation instead of meshing.
 */
export function inPlaneRotationDeg(scene: Scene3DProps): number | null {
  const preset = CAMERA_PRESETS[scene.cameraPreset]
  if (!preset) return null
  if ((scene.extrusionEmu ?? 0) > 0) return null
  // A z shift changes the projection (perspective scale, oblique skew offset) — mesh it.
  if ((scene.zEmu ?? 0) !== 0) return null
  const lat = scene.cameraRot ? scene.cameraRot.lat * D : preset.rx
  const lon = scene.cameraRot ? scene.cameraRot.lon * D : preset.ry
  const rev = scene.cameraRot ? scene.cameraRot.rev * D : preset.rz
  const near = (a: number) =>
    Math.abs(((a % 360) + 360) % 360) < 0.5 || Math.abs((((a % 360) + 360) % 360) - 360) < 0.5
  if (!near(lat) || !near(lon)) return null
  // MS Office camera revolution turns the scene clockwise-positive in screen terms.
  return rev === 0 ? 0 : -rev
}

/**
 * Parallel camera whose lat/lon are exact multiples of 180°: the flat content projects
 * as a plain mirror (lon 180° = horizontal, lat 180° = vertical) plus the in-plane rev
 * rotation. PowerPoint uses this as a bitmap-flip idiom on pictures
 * (orthographicFront + <a:rot lon="10800000">). Null for anything needing real 3D
 * (perspective/oblique camera, extrusion, z shift, non-flat angles) or for identity.
 */
export function flatCameraMirror(
  scene: Scene3DProps,
): { flipH: boolean; flipV: boolean; rotationDeg: number } | null {
  const preset = CAMERA_PRESETS[scene.cameraPreset]
  if (!preset || !preset.parallel || preset.skewAmount !== 0) return null
  if ((scene.extrusionEmu ?? 0) > 0) return null
  if ((scene.zEmu ?? 0) !== 0) return null
  const lat = scene.cameraRot ? scene.cameraRot.lat * D : preset.rx
  const lon = scene.cameraRot ? scene.cameraRot.lon * D : preset.ry
  const rev = scene.cameraRot ? scene.cameraRot.rev * D : preset.rz
  const norm = (a: number) => ((a % 360) + 360) % 360
  const isHalf = (a: number) => Math.abs(norm(a) - 180) < 0.5
  const isZero = (a: number) => norm(a) < 0.5 || norm(a) > 359.5
  const flipV = isHalf(lat)
  const flipH = isHalf(lon)
  if ((!flipV && !isZero(lat)) || (!flipH && !isZero(lon))) return null
  if (!flipH && !flipV && rev === 0) return null
  // rev folds in with the same screen-clockwise sign as inPlaneRotationDeg; the mirror
  // is the innermost transform (container flip), so the rotation sign is flip-independent.
  return { flipH, flipV, rotationDeg: rev === 0 ? 0 : -rev }
}

/**
 * Where the camera puts a flat plane, as a 2x2 map about its centre: a point (x, y)
 * lands on (a·x + c·y, b·x + d·y). Exact for parallel cameras; a perspective camera's
 * foreshortening is left out. Null when the plane stays as it is.
 */
export function planeAffine(
  scene: Scene3DProps,
): { a: number; b: number; c: number; d: number } | null {
  const preset = CAMERA_PRESETS[scene.cameraPreset]
  if (!preset) return null
  const lat = scene.cameraRot ? scene.cameraRot.lat * D : preset.rx
  const lon = scene.cameraRot ? scene.cameraRot.lon * D : preset.ry
  const rev = scene.cameraRot ? scene.cameraRot.rev * D : preset.rz
  const m = cameraMatrix(lat, lon, rev)
  const skew = preset.skewAmount / 100
  const skewA = rad(preset.skewAngle)
  const flat = (v: Vec3): [number, number] => [
    v[0] - v[2] * skew * Math.cos(skewA),
    v[1] - v[2] * skew * Math.sin(skewA),
  ]
  const [a, b] = flat(apply(m, [1, 0, 0]))
  const [c, d] = flat(apply(m, [0, 1, 0]))
  const same = (x: number, y: number) => Math.abs(x - y) < 1e-4
  return same(a, 1) && same(b, 0) && same(c, 0) && same(d, 1) ? null : { a, b, c, d }
}

/** Light rig of a scene plus the transform that turns its dir/rot into the screen frame. */
function rigOf(scene: Scene3DProps): { rig: LightRig; lightXf: Mat3 } {
  const rig = LIGHT_RIGS[scene.lightRig ?? ''] ?? LIGHT_RIGS.threePt!
  let lightXf: Mat3 = IDENT
  if (scene.lightRot) {
    // Measured on Scene3d_material_highlight (twoPt rev=90°): PowerPoint keeps the rig's
    // table directions — a rev spin does not move the lights. lat/lon still reposition
    // the rig (inverse, like the dir attribute's z-steps).
    const c = cameraMatrix(scene.lightRot.lat * D, scene.lightRot.lon * D, 0)
    lightXf = [c[0], c[3], c[6], c[1], c[4], c[7], c[2], c[5], c[8]]
  } else {
    const dirDeg = RIG_DIR_DEG[scene.lightDir ?? 't'] ?? 0
    if (dirDeg) lightXf = rotZ(rad(dirDeg))
  }
  return { rig, lightXf }
}

// ── Front-face bevel (orthographic camera, no extrusion) ────────────

/**
 * What the rig's highlight adds to a powder face with no bevel, seen straight on (PowerPoint:
 * fifteen rigs, three fills, over white and over black). translucentPowder takes 1.45 of it
 * and hides 0.69 of what is behind it, with a bevel or without; clear is the lit colour at
 * the opacity it has facing the eye
 */
const FACE_GLINT: Record<string, number> = {
  threePt: 42,
  balanced: 36,
  twoPt: 29,
  flat: 27,
  soft: 23,
  flood: 22,
  brightRoom: 20,
  harsh: 16,
  glow: 4,
  contrasting: 4,
  freezing: 4,
  morning: 4,
  sunrise: 3,
  chilly: 2,
  sunset: 1,
}
// a rig lit by its own table but not measured here adds no highlight
const faceGlint = (scene: Scene3DProps): number => {
  const name = scene.lightRig ?? ''
  return FACE_GLINT[name] ?? (name in LIGHT_RIGS ? 0 : FACE_GLINT.threePt!)
}
const SHEER_POWDER_GLINT = 1.45
const SHEER_POWDER_ALPHA = 0.694
const POWDER_BEVEL_LIFT = 33
// PowerPoint's powder face inside a bevel, fifteen rigs on 4472C4 (threePt D5EDFE, glow A4BAE4,
// freezing 6E8CC8, sunset 8D7F79): this much of the lit colour, this much per unit of the
// rig's light, and the rig's highlight
const POWDER_BEVEL_TONE = 0.48
const POWDER_BEVEL_LIGHT = 130
/** #RRGGBBAA alpha suffix: translucent fills keep it on the face and the bands */
const alphaOf = (hex: string): string => (/^#[0-9a-fA-F]{8}$/.test(hex) ? hex.slice(7) : '')
const hiddenBehind = (hex: string): number => {
  const a = alphaOf(hex)
  return a ? parseInt(a, 16) / 255 : 1
}
const rgbHex = (c: number[], alpha = ''): string =>
  `#${toHex(c[0]!)}${toHex(c[1]!)}${toHex(c[2]!)}${alpha}`

/** The face of a straight-on shape in its material, from the colour the rig lights it */
function straightOnFace(lit: number[], fillAlpha: string, scene: Scene3DProps): string {
  const glint = faceGlint(scene)
  const fill = hiddenBehind('#000000' + (fillAlpha || 'ff'))
  const sheer = (a: number) => toHex(a * fill * 255)
  // the highlight is light off the surface: a see-through fill does not dim it (PowerPoint's
  // fill at 50 % over white: powder D0E8FE, translucentPowder EDFDFE at 0.35 opaque)
  const lifted = (k: number) => lit.map((v) => v + (glint * k) / (fill || 1))
  if (scene.material === 'powder') return rgbHex(lifted(1), fillAlpha)
  if (scene.material === 'translucentPowder')
    return rgbHex(lifted(SHEER_POWDER_GLINT), sheer(SHEER_POWDER_ALPHA))
  if (scene.material === 'clear') {
    const [a0, a1] = MATERIALS.clear!.alpha!
    return rgbHex(lit, sheer(a0 + a1))
  }
  return rgbHex(lit, fillAlpha)
}

/** The face of a straight-on shape with no bevel: lit by the rig as a bevelled shape's face is */
export function bevelMaterialFaceColor(fill: string, scene: Scene3DProps): string {
  if (scene.material === 'flat') return fill
  const { rig, lightXf } = rigOf(scene)
  const eye: Vec3 = [0, 0, 1]
  const lit = parseRgb(shade(parseRgb(fill), eye, eye, rig, bevelLightXf(scene, lightXf)))
  const face = straightOnFace(lit, alphaOf(fill), scene)
  return face.toLowerCase() === fill.toLowerCase() ? fill : face
}

function norm2(x: number, y: number): [number, number] {
  const l = Math.hypot(x, y) || 1
  return [x / l, y / l]
}

/** Ring inset by `d` px (outset when negative) along the per-vertex mitre (adjacent edge normals averaged). */
export function insetRing(ring: number[], rings: number[][], d: number): number[] {
  const n = ring.length / 2
  const out: number[] = []
  for (let i = 0; i < n; i++) {
    const px = ring[i * 2]!
    const py = ring[i * 2 + 1]!
    const pv: [number, number] = [ring[((i - 1 + n) % n) * 2]!, ring[((i - 1 + n) % n) * 2 + 1]!]
    const nx: [number, number] = [ring[((i + 1) % n) * 2]!, ring[((i + 1) % n) * 2 + 1]!]
    const e1 = norm2(px - pv[0], py - pv[1])
    const e2 = norm2(nx[0] - px, nx[1] - py)
    // outward normals of both edges, then their bisector
    let n1: [number, number] = [e1[1], -e1[0]]
    let n2: [number, number] = [e2[1], -e2[0]]
    const mx = (px + nx[0]) / 2
    const my = (py + nx[1]) / 2
    if (insideRings(rings, mx + n2[0] * 0.75, my + n2[1] * 0.75)) {
      n1 = [-n1[0], -n1[1]]
      n2 = [-n2[0], -n2[1]]
    }
    const b = norm2(n1[0] + n2[0], n1[1] + n2[1])
    const cosHalf = Math.max(0.35, b[0] * n1[0] + b[1] * n1[1])
    out.push(px - (b[0] * d) / cosHalf, py - (b[1] * d) / cosHalf)
  }
  return out
}

/** Per edge the unit normal into the shape, told right beside the edge so fine teeth do not confuse it */
function inwardNormals(ring: number[], rings: number[][]): Array<[number, number] | null> {
  const n = ring.length / 2
  const out: Array<[number, number] | null> = []
  for (let i = 0; i < n; i++) {
    const j = (i + 1) % n
    const ex = ring[j * 2]! - ring[i * 2]!
    const ey = ring[j * 2 + 1]! - ring[i * 2 + 1]!
    const el = Math.hypot(ex, ey)
    if (!(el > 1e-6)) {
      out.push(null)
      continue
    }
    const nx = ey / el
    const ny = -ex / el
    const mx = (ring[i * 2]! + ring[j * 2]!) / 2
    const my = (ring[i * 2 + 1]! + ring[j * 2 + 1]!) / 2
    const off = Math.min(0.01, el / 8)
    out.push(insideRings(rings, mx + nx * off, my + ny * off) ? [nx, ny] : [-nx, -ny])
  }
  return out
}

/** The edges of the rings in a grid of cells, with the side of each that is inside */
interface EdgeIndex {
  cell: number
  /** Where cell 0, 0 starts */
  ox: number
  oy: number
  /** ax, ay, bx, by, inward nx, ny per edge */
  edges: Float64Array
  cells: Map<number, number[]>
}

const cellKey = (ix: number, iy: number) => (ix + 0x8000) * 0x10000 + (iy + 0x8000)

const edgeIndexes = new WeakMap<number[][], Map<number, EdgeIndex>>()

function edgeIndex(rings: number[][], depth: number): EdgeIndex {
  let lo = Infinity
  let hi = -Infinity
  let ox = Infinity
  let oy = Infinity
  for (const r of rings)
    for (let i = 0; i + 1 < r.length; i += 2) {
      const x = r[i]!
      const y = r[i + 1]!
      if (!Number.isFinite(x) || !Number.isFinite(y)) continue
      lo = Math.min(lo, x, y)
      hi = Math.max(hi, x, y)
      ox = Math.min(ox, x)
      oy = Math.min(oy, y)
    }
  // cells a quarter of the depth, but no more of them than a shape this size is worth
  const cell = Math.max(depth / 4, hi > lo ? (hi - lo) / 512 : 0)
  let byCell = edgeIndexes.get(rings)
  if (!byCell) edgeIndexes.set(rings, (byCell = new Map()))
  const hit = byCell.get(cell)
  if (hit) return hit
  const flat: number[] = []
  for (const r of rings) {
    const inward = inwardNormals(r, rings)
    const n = r.length / 2
    for (let i = 0; i < n; i++) {
      const o = inward[i]
      if (!o) continue
      const j = (i + 1) % n
      flat.push(r[i * 2]!, r[i * 2 + 1]!, r[j * 2]!, r[j * 2 + 1]!, o[0], o[1])
    }
  }
  const edges = new Float64Array(flat)
  const cells = new Map<number, number[]>()
  for (let e = 0; e < edges.length; e += 6) {
    const ax = (edges[e]! - ox) / cell
    const ay = (edges[e + 1]! - oy) / cell
    const bx = (edges[e + 2]! - ox) / cell
    const by = (edges[e + 3]! - oy) / cell
    const x1 = Math.floor(Math.max(ax, bx))
    // column by column, the cells the edge passes through
    for (let ix = Math.floor(Math.min(ax, bx)); ix <= x1; ix++) {
      const t = (x: number) => (bx === ax ? 0 : Math.min(1, Math.max(0, (x - ax) / (bx - ax))))
      const ya = bx === ax ? ay : ay + (by - ay) * t(ix)
      const yb = bx === ax ? by : ay + (by - ay) * t(ix + 1)
      const y1 = Math.floor(Math.max(ya, yb))
      for (let iy = Math.floor(Math.min(ya, yb)); iy <= y1; iy++) {
        const key = cellKey(ix, iy)
        const list = cells.get(key)
        if (list) list.push(e)
        else cells.set(key, [e])
      }
    }
  }
  const index = { cell, ox, oy, edges, cells }
  byCell.set(cell, index)
  return index
}

interface Depth {
  /** Distance to the nearest edge, negative outside; Infinity with none within reach */
  d: number
  /** Unit direction that takes the point deeper */
  g: [number, number]
}

/** How deep a point lies inside the rings, looking no further than `reach` for an edge */
function depthAt(index: EdgeIndex, x: number, y: number, reach: number): Depth {
  const { cell, edges, cells } = index
  const cx = Math.floor((x - index.ox) / cell)
  const cy = Math.floor((y - index.oy) / cell)
  const most = Math.ceil(reach / cell) + 1
  let best = Infinity
  let lean = -1
  let qx = x
  let qy = y
  let sign = 1
  const scan = (ix: number, iy: number) => {
    const list = cells.get(cellKey(ix, iy))
    if (!list) return
    for (const e of list) {
      const ax = edges[e]!
      const ay = edges[e + 1]!
      const ex = edges[e + 2]! - ax
      const ey = edges[e + 3]! - ay
      const len2 = ex * ex + ey * ey
      const t = len2 > 0 ? Math.min(1, Math.max(0, ((x - ax) * ex + (y - ay) * ey) / len2)) : 0
      const px = ax + ex * t
      const py = ay + ey * t
      const d2 = (x - px) * (x - px) + (y - py) * (y - py)
      if (d2 > best + 1e-9) continue
      // at a corner two edges are as near: the one the point faces most squarely says which side
      const side = (x - px) * edges[e + 4]! + (y - py) * edges[e + 5]!
      if (d2 < best - 1e-9 || Math.abs(side) > lean) {
        best = Math.min(best, d2)
        lean = Math.abs(side)
        qx = px
        qy = py
        sign = side < 0 ? -1 : 1
      }
    }
  }
  for (let r = 0; r <= most; r++) {
    if (r === 0) scan(cx, cy)
    else {
      for (let k = -r; k <= r; k++) {
        scan(cx + k, cy - r)
        scan(cx + k, cy + r)
      }
      for (let k = -r + 1; k < r; k++) {
        scan(cx - r, cy + k)
        scan(cx + r, cy + k)
      }
    }
    // every edge nearer than r cells has been seen by now
    if (best <= (r * cell) ** 2) break
  }
  if (best === Infinity) return { d: Infinity, g: [0, 0] }
  const d = Math.sqrt(best)
  return { d: sign * d, g: d > 1e-9 ? [(sign * (x - qx)) / d, (sign * (y - qy)) / d] : [0, 0] }
}

const INSET_STEPS = 24
// Edge searches one vertex may spend on its way in
const INSET_BUDGET = 400

/** The way one vertex goes into the shape: x, y, depth per stop, deeper each time */
interface InsetWalk {
  stops: number[]
  /** The depth at which it first met a ridge between two sides */
  ridgeAt: number
}

function walkIn(
  index: EdgeIndex,
  from: [number, number],
  start: [number, number] | null,
  depth: number,
): InsetWalk {
  const walk: InsetWalk = { stops: [from[0], from[1], 0], ridgeAt: Infinity }
  if (!start) return walk
  let [x, y] = start
  let spent = 0
  const look = (px: number, py: number) => {
    spent++
    return depthAt(index, px, py, depth)
  }
  let at = look(x, y)
  if (!(at.d > 0)) return walk
  const stop = () => walk.stops.push(x, y, Math.min(at.d, depth))
  stop()
  let step = depth / INSET_STEPS
  // the last stride kept to a ridge: the next starts on it
  let along = false
  while (at.d < depth - 1e-3 && step > depth / 200 && spent < INSET_BUDGET) {
    const go = Math.min(step, depth - at.d)
    let nx = x + at.g[0] * go
    let ny = y + at.g[1] * go
    let to = look(nx, ny)
    if (to.d < at.d + go * 0.5) {
      // over a ridge: up to it, then along it between the two sides
      walk.ridgeAt = Math.min(walk.ridgeAt, at.d)
      let lo = 0
      let hi = go
      const rises = (by: number) => look(x + at.g[0] * by, y + at.g[1] * by).d >= at.d + by * 0.9
      if (!along && rises(go / 32)) {
        lo = go / 32
        for (let b = 0; b < 5; b++) {
          const mid = (lo + hi) / 2
          if (rises(mid)) lo = mid
          else hi = mid
        }
      }
      if (lo > go / 32) {
        x += at.g[0] * lo
        y += at.g[1] * lo
        at = look(x, y)
        stop()
        continue
      }
      along = false
      const sx = at.g[0] + to.g[0]
      const sy = at.g[1] + to.g[1]
      const sl = Math.hypot(sx, sy)
      if (sl < 1e-6) break
      nx = x + (sx / sl) * go
      ny = y + (sy / sl) * go
      to = look(nx, ny)
      if (to.d <= at.d + go * 1e-3) {
        step /= 2
        continue
      }
      along = true
      // a ridge that rises slowly is long: longer strides along it
      if (to.d < at.d + go * 0.25) step = Math.min(step * 2, depth / 4)
    } else {
      along = false
      step = Math.min(step, depth / INSET_STEPS)
    }
    x = nx
    y = ny
    at = to
    stop()
  }
  return walk
}

export interface RingInsets {
  /** The ring moved in by `d` (up to the depth asked for); `reach` where a vertex stops short */
  at(d: number): { pts: number[]; reach?: number[] }
}

/**
 * The ring inset to any depth up to `depth`. Where the shape takes the whole depth this is
 * `insetRing`. Where it is narrower (a corner rounder than the inset, an arrow's shaft) a
 * mitred vertex would cross to the far side: each vertex then walks in once, to the nearest
 * point that deep or onto the ridge between two sides, and every inset is read off that walk.
 */
export function ringInsets(ring: number[], rings: number[][], depth: number): RingInsets {
  const mitre = (d: number) => ({ pts: insetRing(ring, rings, d) })
  const n = ring.length / 2
  if (!(depth > 0) || !Number.isFinite(depth) || n < 3) return { at: mitre }
  const index = edgeIndex(rings, depth)
  const full = insetRing(ring, rings, depth)
  const slack = depth * 0.03 + 0.05
  let holds = true
  // (a mitre moves a vertex by 1 / 0.35 of the depth at most: an edge is within three)
  for (let i = 0; i < full.length && holds; i += 2)
    holds = depthAt(index, full[i]!, full[i + 1]!, depth * 3).d >= depth - slack
  if (holds) return { at: mitre }
  const inward = inwardNormals(ring, rings)
  const walks: InsetWalk[] = []
  for (let i = 0; i < n; i++) {
    const x = ring[i * 2]!
    const y = ring[i * 2 + 1]!
    const a = inward[(i - 1 + n) % n] ?? inward[i]
    const b = inward[i] ?? a
    const bis = a && b ? norm2(a[0] + b[0], a[1] + b[1]) : null
    // a start just inside the vertex: nearer still where the outline is finely toothed
    const off =
      bis &&
      [0.25, 0.06, 0.015, 0.004].find(
        (e) => depthAt(index, x + bis[0] * e, y + bis[1] * e, depth).d > 0,
      )
    walks.push(
      walkIn(index, [x, y], bis && off ? [x + bis[0] * off, y + bis[1] * off] : null, depth),
    )
  }
  const at = (d: number): { pts: number[]; reach: number[] } => {
    const pts: number[] = []
    const reach: number[] = []
    const ridged: boolean[] = []
    for (const { stops, ridgeAt } of walks) {
      let j = 0
      while (j + 3 < stops.length && stops[j + 2]! < d - 1e-3) j += 3
      const deep = stops[j + 2]!
      if (deep < d - 1e-3 || j === 0) {
        pts.push(stops[j]!, stops[j + 1]!)
        reach.push(Math.min(deep, d))
      } else {
        const t = Math.min(1, Math.max(0, (d - stops[j - 1]!) / (deep - stops[j - 1]! || 1)))
        pts.push(
          stops[j - 3]! + (stops[j]! - stops[j - 3]!) * t,
          stops[j - 2]! + (stops[j + 1]! - stops[j - 2]!) * t,
        )
        reach.push(d)
      }
      ridged.push(d > ridgeAt + 1e-6)
    }
    // vertices that came up one ridge to the same corner meet in one point
    const near = (d / INSET_STEPS) * 2
    const close = (a: number, b: number) =>
      ridged[a]! &&
      ridged[b]! &&
      Math.hypot(pts[a * 2]! - pts[b * 2]!, pts[a * 2 + 1]! - pts[b * 2 + 1]!) < near
    const first =
      Array.from({ length: n }, (_, i) => i).find((i) => !close((i - 1 + n) % n, i)) ?? 0
    for (let k = 0; k < n;) {
      let len = 1
      while (k + len < n && close((first + k) % n, (first + k + len) % n)) len++
      if (len > 1) {
        const run = Array.from({ length: len }, (_, j) => (first + k + j) % n)
        const mean = (o: 0 | 1) => run.reduce((sum, i) => sum + pts[i * 2 + o]!, 0) / len
        const [mx, my] = [mean(0), mean(1)]
        for (const i of run) {
          pts[i * 2] = mx
          pts[i * 2 + 1] = my
        }
      }
      k += len
    }
    return { pts, reach }
  }
  return { at }
}

/** One inset of `ringInsets` */
export function insetRingWithin(
  ring: number[],
  rings: number[][],
  d: number,
): { pts: number[]; reach?: number[] } {
  return ringInsets(ring, rings, d).at(d)
}

// Edges that meet at less than this are one curve: lit as it turns, in steps of SMOOTH_STEP
const SMOOTH_COS = Math.cos(rad(25))
const SMOOTH_STEP = rad(5)
const SEAM_LAP = 0.75

interface SmoothOutline {
  ring: number[]
  /** Outward normal of each edge (null for an edge of no length) */
  out: Array<[number, number] | null>
  /** The edge runs on into the next one of the same curve */
  joined: boolean[]
}

/** Outward normal of each edge of a ring of the outline (null for an edge of no length) */
function edgeNormals(ring: number[], rings: number[][]): Array<[number, number] | null> {
  const n = ring.length / 2
  const own: Array<[number, number] | null> = []
  for (let i = 0; i < n; i++) {
    const j = (i + 1) % n
    const ex = ring[j * 2]! - ring[i * 2]!
    const ey = ring[j * 2 + 1]! - ring[i * 2 + 1]!
    const el = Math.hypot(ex, ey)
    if (el < 1e-6) {
      own.push(null)
      continue
    }
    const nx = ey / el
    const ny = -ex / el
    const mx = (ring[i * 2]! + ring[j * 2]!) / 2
    const my = (ring[i * 2 + 1]! + ring[j * 2 + 1]!) / 2
    own.push(insideRings(rings, mx + nx * 0.75, my + ny * 0.75) ? [-nx, -ny] : [nx, ny])
  }
  return own
}

/**
 * The outline with each edge of a curve cut into pieces that turn a little at a time, so a
 * bevel or wall along it is shaded round the curve instead of one tone per edge. A straight
 * edge three times as long as the curve piece next to it keeps its own normal.
 */
function smoothOutline(ring: number[], rings: number[][]): SmoothOutline {
  const n = ring.length / 2
  const at = (i: number): [number, number] => [ring[(i % n) * 2]!, ring[(i % n) * 2 + 1]!]
  const own = edgeNormals(ring, rings)
  const len = own.map((_, i) => Math.hypot(at(i + 1)[0] - at(i)[0], at(i + 1)[1] - at(i)[1]))
  // the normal at the vertex where edge i starts, when it is shared with the edge before
  const shared: Array<[number, number] | null> = []
  for (let i = 0; i < n; i++) {
    const p = (i - 1 + n) % n
    const a = own[p]
    const b = own[i]
    if (!a || !b || a[0] * b[0] + a[1] * b[1] < SMOOTH_COS || a[0] * b[0] + a[1] * b[1] > 0.99999) {
      shared.push(null)
      continue
    }
    if (len[p]! > 3 * len[i]!) shared.push(a)
    else if (len[i]! > 3 * len[p]!) shared.push(b)
    else shared.push(norm2(a[0] + b[0], a[1] + b[1]))
  }
  const out: SmoothOutline = { ring: [], out: [], joined: [] }
  for (let i = 0; i < n; i++) {
    const a = at(i)
    const b = at(i + 1)
    const e = own[i]
    const next = (i + 1) % n
    const from = shared[i] ?? e
    const to = shared[next] ?? e
    const turn = e && from && to ? Math.acos(Math.min(1, from[0] * to[0] + from[1] * to[1])) : 0
    const pieces = Math.min(8, Math.max(1, Math.ceil(turn / SMOOTH_STEP - 1e-6)))
    for (let q = 0; q < pieces; q++) {
      const u = q / pieces
      out.ring.push(a[0] + (b[0] - a[0]) * u, a[1] + (b[1] - a[1]) * u)
      const w = (q + 0.5) / pieces
      out.out.push(
        pieces === 1 || !from || !to
          ? e
          : norm2(from[0] + (to[0] - from[0]) * w, from[1] + (to[1] - from[1]) * w),
      )
      out.joined.push(q < pieces - 1 || !!shared[next])
    }
  }
  return out
}

// A bitmap is not relit: its bevel strips are worked out on a mid grey and laid over it as
// the wash that takes the face's light to the strip's
const VEIL_BASE = '#808080'

function veilColor(strip: string, face: string): string | null {
  const lum = (c: string) => {
    const [r, g, b] = parseRgb(c)
    return 0.2126 * r + 0.7152 * g + 0.0722 * b
  }
  const k = lum(strip) / Math.max(lum(face), 1)
  if (Math.abs(k - 1) < 0.01) return null
  return k < 1 ? `#000000${toHex((1 - k) * 255)}` : `#FFFFFF${toHex(Math.min(0.85, k - 1) * 255)}`
}

/**
 * Where a map from `planeMap` draws the point (x, y) of the flat frame; null behind the eye.
 */
export function projectPlanePoint(m: number[], x: number, y: number): [number, number] | null {
  const den = m[6]! * x + m[7]! * y + m[8]!
  if (!(den > 1e-6)) return null
  return [(m[0]! * x + m[1]! * y + m[2]!) / den, (m[3]! * x + m[4]! * y + m[5]!) / den]
}

/**
 * The line of a bevelled shape, drawn over its faces: it follows the shape's outer contour,
 * where the bevel meets the walls and from which the shadow is cast, not the inset front
 * face. One rule for the straight-on bands and the tilted or extruded bevel.
 */
function bevelOutline(contour: string, stroke: string, widthPx = 1): ExtrusionFaceRender {
  return { path: contour, color: 'transparent', stroke, strokeWidthPx: widthPx }
}

/** A closed outline of flattened rings as one path */
export function outlinePath(rings: number[][]): string {
  const r2 = (n: number) => Math.round(n * 100) / 100
  return rings
    .map((pts) => {
      let d = ''
      for (let i = 0; i < pts.length; i += 2)
        d += `${i ? ' L' : 'M'} ${r2(pts[i]!)} ${r2(pts[i + 1]!)}`
      return d + ' Z'
    })
    .join(' ')
}

/**
 * The contour under one outline: stroked at twice its width and laid under what the outline
 * holds, so the half outside it is the line that is seen.
 */
export function contourUnderlay(
  path: string,
  contour: { wPx: number; color: string },
): ExtrusionFaceRender {
  return { path, color: 'transparent', stroke: contour.color, strokeWidthPx: contour.wPx * 2 }
}

export interface BuildBevelInput {
  rings: number[][]
  w: number
  h: number
  scene: Scene3DProps
  /** Resolved solid front color (gradients reduced to a mid color) */
  frontColor: string
  /** Front cap keeps the shape's own non-solid fill */
  frontUsesFill?: boolean
  /** Bevel band width (px) */
  bevelPx: number
  strokeColor?: string
  strokeWidthPx?: number
  /** The front is a bitmap: only the bands come back, as veils over it */
  texture?: boolean
}

/**
 * Front-face bevel of a straight-on shape: the bevel's own cross-section seen from the front,
 * as bands around the outline, each strip lit for the way it leans, and the face inside them
 * lit the same way. One rule with the tilted bevel of `buildExtrusion`.
 */
export function buildBevelFaces(input: BuildBevelInput): ExtrusionRender | null {
  const { rings, w, h, scene } = input
  if (!rings[0] || rings[0].length < 6 || input.bevelPx <= 0) return null
  // the flat material shows no bevel shading at all (probe), only the face
  if (scene.material === 'flat' || scene.material === 'legacyMatte') return null
  const bevel = scene.bevelTop
  const bw = Math.min(input.bevelPx, w / 2, h / 2)
  // the height in step with the width, so a clamped bevel keeps its slope
  const bh = bevel && bevel.wEmu > 0 ? (bw * bevel.hEmu) / bevel.wEmu : bw
  if (!(bh > 0)) return null
  const { rig, lightXf: rigXf } = rigOf(scene)
  const lightXf = bevelLightXf(scene, rigXf)
  const texture = !!input.texture
  const alpha = texture ? '' : alphaOf(input.frontColor)
  const base = parseRgb(texture ? VEIL_BASE : input.frontColor)
  // translucentPowder straight on is the default lighting under its highlight, see-through;
  // powder and clear are lit as under a camera; the rest are one material straight on
  const powder = !texture && scene.material === 'translucentPowder'
  const mat =
    !texture && (scene.material === 'powder' || scene.material === 'clear')
      ? MATERIALS[scene.material]
      : undefined
  const eye: Vec3 = [0, 0, 1]
  const lit = (normal: Vec3) => parseRgb(shade(base, normal, eye, rig, lightXf))
  const litFace = lit(eye)
  const reliefAt = (normal: Vec3) => reliefLight(surfaceLight(normal, eye, rig, lightXf))
  const relief: ReliefFaceRender[] = []
  const fillAlpha = alpha ? parseInt(alpha, 16) / 255 : 1
  // the strips keep their distance from the face
  let powderShift: number[] | null = null
  if (mat && scene.material === 'powder') {
    const { f, s } = surfaceLight(eye, eye, rig, lightXf)
    const now = parseRgb(shade(base, eye, eye, rig, lightXf, mat))
    const glint = faceGlint(scene)
    powderShift = base.map(
      (v, i) =>
        Math.min(255, POWDER_BEVEL_TONE * (v * f[i]! + s) + POWDER_BEVEL_LIGHT * f[i]! + glint) -
        now[i]!,
    )
  }
  // With a bevel PowerPoint's translucentPowder and clear are as see-through as with an opaque
  // fill whatever the fill's alpha (50 %: ABCDFE at 0.70, ECF0FA at 0.10), and powder gets
  // half of what the fill lets through back, a little lighter (ECFDFE at 0.74)
  const seen = (normal: Vec3): string => {
    const shaded = shade(base, normal, eye, rig, lightXf, mat)
    const c = powderShift ? rgbHex(parseRgb(shaded).map((v, i) => v + powderShift[i]!)) : shaded
    if (alphaOf(c) || !alpha) return c
    if (scene.material !== 'powder' || texture || input.frontUsesFill) return c + alpha
    return rgbHex(
      parseRgb(c).map((v) => v + POWDER_BEVEL_LIFT * (1 - fillAlpha)),
      toHex(((1 + fillAlpha) / 2) * 255),
    )
  }
  // a face drawn by its own fill is opaque, so its bands are too
  const band = (normal: Vec3): string => {
    if (!powder) return seen(normal)
    const c = straightOnFace(lit(normal), '', scene)
    return input.frontUsesFill ? c.slice(0, 7) + alpha : c
  }
  const rnd = (v: number) => Math.round(v * 100) / 100
  const poly = (pts: number[]): string => {
    let d = ''
    for (let i = 0; i < pts.length; i += 2)
      d += `${i ? ' L' : 'M'} ${rnd(pts[i]!)} ${rnd(pts[i + 1]!)}`
    return d + ' Z'
  }
  const out: ExtrusionFaceRender[] = []
  // Outward edge normals of the outline, decided once on the outer ring (an inset ring's
  // test point is always inside the outline and would flip them). A bitmap's strips carry
  // pieces of it and stay one per edge
  const smooth = texture ? null : smoothOutline(rings[0]!, rings)
  const outer = smooth ? smooth.ring : rings[0]!
  const n = outer.length / 2
  const normals = smooth ? smooth.out : edgeNormals(outer, rings)
  let prevRing = outer
  const preset = bevel?.preset ?? 'circle'
  const section = bevelSection(preset, texture ? RELIEF_ROUND_STEPS : undefined)
  const round = texture && isRoundSection(preset)
  const leans = sectionLeans(section, bw, bh)
  for (let k = 1; k < section.length; k++) {
    const [inset, height] = section[k]!
    const [inset0, height0] = section[k - 1]!
    const ring = insetRing(outer, rings, inset * bw)
    // a strip that hides what is behind it runs a pixel under the next one in, so no seam
    // shows between the two
    const lap = texture || alpha ? ring : insetRing(outer, rings, inset * bw + STRIP_LAP)
    // the strip rises `rise` over `run` on its way in: its normal leans outward by that slope
    const run = (inset - inset0) * bw
    const rise = (height - height0) * bh
    const len = Math.hypot(run, rise)
    if (len > 1e-6 && run > 1e-6) {
      for (let i = 0; i < n; i++) {
        const j = (i + 1) % n
        const nrm = normals[i]
        if (!nrm) continue
        const normal: Vec3 = [(nrm[0] * rise) / len, (nrm[1] * rise) / len, run / len]
        const color = band(normal)
        const at = (lean: Lean | null | undefined) =>
          lean ? band([nrm[0] * lean[0], nrm[1] * lean[0], lean[1]]) : color
        const from = at(leans.joint[k - 1])
        const to = at(leans.joint[k])
        const quad = [
          prevRing[i * 2]!,
          prevRing[i * 2 + 1]!,
          prevRing[j * 2]!,
          prevRing[j * 2 + 1]!,
          ring[j * 2]!,
          ring[j * 2 + 1]!,
          ring[i * 2]!,
          ring[i * 2 + 1]!,
        ]
        if (texture) {
          const steps = section.length - 1
          const at = (ring: number) =>
            reliefAt(roundNormal(nrm, (ring / steps) * (Math.PI / 2), bw, bh))
          relief.push({
            dst: quad.map(rnd),
            ...(round ? at(k - 1) : reliefAt(normal)),
            ...(round
              ? {
                  inner: {
                    ...at(k),
                    axis: stripAxis(quad.slice(0, 2), quad.slice(2, 4), quad.slice(6, 8)).map(rnd),
                  },
                }
              : {}),
          })
        }
        const veil = texture ? veilColor(color, rgbHex(litFace)) : null
        if (texture && !veil) continue
        const opaque = lap !== ring && hiddenBehind(color) >= LAP_MIN_ALPHA
        const drawn = opaque
          ? [...quad.slice(0, 4), lap[j * 2]!, lap[j * 2 + 1]!, lap[i * 2]!, lap[i * 2 + 1]!]
          : quad.slice()
        // along a curve a piece runs a little under the next, so no seam shows between them
        if (opaque && smooth?.joined[i]) {
          const [ax, ay] = norm2(drawn[2]! - drawn[0]!, drawn[3]! - drawn[1]!)
          const [bx, by] = norm2(drawn[4]! - drawn[6]!, drawn[5]! - drawn[7]!)
          drawn[2]! += ax * SEAM_LAP
          drawn[3]! += ay * SEAM_LAP
          drawn[4]! += bx * SEAM_LAP
          drawn[5]! += by * SEAM_LAP
        }
        out.push({
          path: poly(drawn),
          ...(veil ? { color: veil, veil: true as const } : { color }),
          ...(!veil && (from !== color || to !== color)
            ? {
                blend: {
                  from,
                  to,
                  axis: stripAxis(quad.slice(0, 2), quad.slice(2, 4), quad.slice(6, 8)).map(rnd),
                },
              }
            : {}),
        })
      }
    }
    prevRing = ring
  }
  const contour = rings.map(poly).join(' ')
  if (texture)
    return {
      faces: out,
      shadowPath: contour,
      flat: true,
      relief: { faces: relief, face: reliefAt(eye) },
    }
  out.push({
    path: [prevRing, ...rings.slice(1)].map(poly).join(' '),
    color: input.frontUsesFill ? input.frontColor : band(eye),
    ...(input.frontUsesFill ? { front: true } : {}),
  })
  if (input.strokeColor) out.push(bevelOutline(contour, input.strokeColor, input.strokeWidthPx))
  return { faces: out, shadowPath: contour, flat: true, ...casterOf(out, input.frontColor) }
}

type SectionPoint = [number, number]

const STRIP_LAP = 1
const LAP_MIN_ALPHA = 0.9

/** Quarter round from (x0, z0), steep first: `w` further in and `h` higher (lower when negative) */
function arc(x0: number, z0: number, w: number, h: number, steps = 5): SectionPoint[] {
  return Array.from({ length: steps }, (_, k): SectionPoint => {
    const a = ((k + 1) / steps) * (Math.PI / 2)
    return [x0 + w * (1 - Math.cos(a)), z0 + h * Math.sin(a)]
  })
}

/** The same quarter the other way up: level first, a wall at its inner end */
function cove(w: number, h: number, steps = 6): SectionPoint[] {
  return Array.from({ length: steps }, (_, k): SectionPoint => {
    const a = ((k + 1) / steps) * (Math.PI / 2)
    return [w * Math.sin(a), h * (1 - Math.cos(a))]
  })
}

// Read off PowerPoint's own drawing of each preset at its gallery size: where a slope starts
// and ends from the straight-on bands, how high it stands there from the same bevel under an
// isometric camera. A section may rise past the face and come back down to it.
const BEVEL_SECTIONS: Record<string, SectionPoint[]> = {
  angle: [
    [0, 0],
    [1, 1],
  ],
  // a round shoulder that runs out in a slant up to the rim (the slant holds one highlight,
  // 10 px wide at 30 pt under isometricTopUp), the face set down inside it
  relaxedInset: [
    [0, 0],
    [0.017, 0.271],
    [0.068, 0.523],
    [0.148, 0.734],
    [0.251, 0.891],
    [0.46, 1],
    ...arc(0.46, 1, 0.54, -0.35),
  ],
  // two upright steps with a ledge between them; every edge of a step is rounded over, a
  // quarter turn about as wide as the bevel's twelfth: straight on the inner step shows
  // as two such turns back to back with hardly any wall between them
  cross: [
    [0, 0],
    [0.01, 0.07],
    ...arc(0.01, 0.07, 0.08, 0.06, 4),
    [0.41, 0.13],
    ...cove(0.08, 0.08, 4).map(([x, z]): SectionPoint => [0.41 + x, 0.13 + z]),
    [0.5, 0.82],
    ...arc(0.5, 0.82, 0.08, 0.08, 4),
    [1, 0.9],
  ],
  // a chamfer that rounds over into the face
  coolSlant: [
    [0, 0],
    [0.27, 0.67],
    [0.31, 0.76],
    [0.36, 0.84],
    [0.41, 0.9],
    [0.46, 0.95],
    [0.52, 0.985],
    [0.58, 1],
    [1, 1],
  ],
  // a tight round at the outline, then a shallow dish down to the face
  softRound: [
    [0, 0],
    ...arc(0, 0, 0.125, 1, 3),
    [0.18, 0.93],
    [0.3, 0.72],
    [0.45, 0.47],
    [0.6, 0.33],
    [0.8, 0.26],
    [1, 0.25],
  ],
  convex: [[0, 0], ...cove(0.92, 1), [1, 1]],
  // a wall rounding over to a level rim, the rim rounding over to a steep inner fall, and a
  // fillet where the fall meets a face level with the outline
  slope: [
    [0, 0],
    [0.125, 0.875],
    ...arc(0.125, 0.875, 0.205, 0.125, 4),
    [0.56, 1],
    ...cove(0.14, 0.115, 5).map(([x, z]): SectionPoint => [0.56 + x, 1 - z]),
    [0.875, 0.06],
    ...arc(0.875, 0.06, 0.125, -0.06, 3),
  ],
  // a round shoulder, an upright-walled channel inside it, and a rounded step up to the face
  divot: [
    [0, 0],
    ...arc(0, 0, 0.54, 0.9),
    [0.55, 0.6],
    [0.85, 0.6],
    [0.86, 0.88],
    ...arc(0.86, 0.88, 0.14, 0.06, 4),
  ],
  riblet: [[0, 0], ...arc(0, 0, 0.69, 0.85), [0.84, 0.85], [0.94, 1], [1, 1]],
  // a wall, a level rim, a hollow down to the face
  hardEdge: [
    [0, 0],
    [0.15, 0.9],
    ...arc(0.15, 0.9, 0.06, 0.1, 2),
    [0.58, 1],
    ...arc(0.58, 1, 0.42, -0.25, 4),
  ],
  // two rounds, one on the other
  artDeco: [[0, 0], ...arc(0, 0, 0.3, 0.3, 3), [0.33, 0.3], ...arc(0.33, 0.3, 0.63, 0.7), [1, 1]],
}

/**
 * Bevel cross-section from the outline to the front face, as (inset 0..1 of the bevel
 * width, height 0..1 of the bevel height) points; the circle, and a preset this table does
 * not know, is a quarter round.
 */
function bevelSection(preset: string, roundSteps = 6): SectionPoint[] {
  return BEVEL_SECTIONS[preset] ?? [[0, 0], ...arc(0, 0, 1, 1, roundSteps)]
}

const isRoundSection = (preset: string) => !BEVEL_SECTIONS[preset]

/** Height (0..1) of a section at an inset (0..1), between its points */
function sectionHeightAt(section: SectionPoint[], inset: number): number {
  for (let k = 1; k < section.length; k++) {
    const [x0, z0] = section[k - 1]!
    const [x1, z1] = section[k]!
    if (inset <= x1 || k === section.length - 1) {
      if (x1 - x0 < 1e-9) return inset < x1 ? z0 : z1
      return z0 + (z1 - z0) * Math.min(1, Math.max(0, (inset - x0) / (x1 - x0)))
    }
  }
  return section.at(-1)?.[1] ?? 0
}

/** The section with a point at `inset`, and how many of its strips lie within it */
function sectionSplitAt(section: SectionPoint[], inset: number): [SectionPoint[], number] {
  const k = section.findIndex((p) => p[0] >= inset - 1e-6)
  if (k < 0) return [section, section.length - 1]
  if (Math.abs(section[k]![0] - inset) < 1e-6) return [section, k]
  const point: SectionPoint = [inset, sectionHeightAt(section, inset)]
  return [[...section.slice(0, k), point, ...section.slice(k)], k]
}

// Two strips that meet at less than this are one curved surface, lit smoothly across the
// join; at more they keep the crease PowerPoint draws (the angle bevel against its face)
const CREASE_COS = Math.cos(rad(40))

type Lean = [number, number]

/**
 * The unit normal of each strip of a section as [outward, up], and of the surface at each
 * point where two strips meet smoothly (null at a crease and at the outline).
 */
function sectionLeans(
  section: SectionPoint[],
  w: number,
  h: number,
): { strip: Array<Lean | null>; joint: Array<Lean | null> } {
  const span = (k: number, sw: number, sh: number): [number, number, number] => {
    const run = (section[k]![0] - section[k - 1]![0]) * sw
    const rise = (section[k]![1] - section[k - 1]![1]) * sh
    return [run, rise, Math.hypot(run, rise)]
  }
  const lean = (k: number, sw: number, sh: number): Lean | null => {
    if (k >= section.length) return [0, 1]
    const [run, rise, len] = span(k, sw, sh)
    return len > 1e-6 ? [rise / len, run / len] : null
  }
  const strip: Array<Lean | null> = [null]
  const joint: Array<Lean | null> = [null]
  for (let k = 1; k < section.length; k++) strip.push(lean(k, w, h))
  for (let k = 1; k < section.length; k++) {
    // whether a join is a crease is the preset's own, whatever the bevel's width and height
    const a = lean(k, 1, 1)
    const b = lean(k + 1, 1, 1)
    const here = strip[k]
    if (!a || !b || !here || a[0] * b[0] + a[1] * b[1] < CREASE_COS) {
      joint.push(null)
      continue
    }
    // the face is level; a straight strip three times as long as the piece of a curve that
    // runs into it keeps its own lean, and otherwise each side counts by its length squared
    const next = k + 1 < section.length ? strip[k + 1] : null
    if (!next) {
      joint.push([0, 1])
      continue
    }
    const wa = span(k, w, h)[2] ** 2
    const wb = span(k + 1, w, h)[2] ** 2
    if (wa > 9 * wb || wb > 9 * wa) {
      joint.push(wa > wb ? here : next)
      continue
    }
    const x = here[0] * wa + next[0] * wb
    const y = here[1] * wa + next[1] * wb
    const len = Math.hypot(x, y) || 1
    joint.push([x / len, y / len])
  }
  return { strip, joint }
}

/** How high the face stands over the outline, of the bevel's height */
const sectionFace = (preset: string) => BEVEL_SECTIONS[preset]?.at(-1)?.[1] ?? 1

export function buildExtrusion(input: BuildExtrusionInput): ExtrusionRender | null {
  const { rings, w, h, depthPx, scene } = input
  const preset = CAMERA_PRESETS[scene.cameraPreset]
  // depth 0 is legal: a flat shape tilted by the camera projects to just its front cap
  if (!preset || !rings.length || depthPx < 0) return null

  const lat = scene.cameraRot ? scene.cameraRot.lat * D : preset.rx
  const lon = scene.cameraRot ? scene.cameraRot.lon * D : preset.ry
  const rev = scene.cameraRot ? scene.cameraRot.rev * D : preset.rz
  const m = cameraMatrix(lat, lon, rev)

  const cx = w / 2
  const cy = h / 2
  const zOff = input.zPx
  const texture = !!input.texture
  // a wireframe has no surface to bevel
  const bevel =
    input.bevel &&
    input.bevel.wPx > 0 &&
    input.bevel.hPx > 0 &&
    scene.material !== 'legacyWireframe'
      ? input.bevel
      : undefined
  const bevelW = bevel ? Math.min(bevel.wPx, w / 2, h / 2) : 0
  const bevelB =
    input.bevelBottom &&
    input.bevelBottom.wPx > 0 &&
    input.bevelBottom.hPx > 0 &&
    scene.material !== 'legacyWireframe'
      ? input.bevelBottom
      : undefined
  const bevelBW = bevelB ? Math.min(bevelB.wPx, w / 2, h / 2) : 0
  // the bevel stands on the walls: the outline sits its height behind the front face
  const rimZ = zOff - (bevel?.hPx ?? 0)
  const faceZ = bevel ? rimZ + sectionFace(bevel.preset) * bevel.hPx : zOff

  // 3D mesh: front cap at z=zOff, the bevel down to the outline, walls from there to the
  // back cap, one per outline edge.
  const faces: Face3[] = []
  const frontRings: Vec3[][] = []
  const rimRings: Vec3[][] = []
  const backRings: Vec3[][] = []
  const seamless = !texture && scene.material !== 'legacyWireframe'
  for (const drawnRing of rings) {
    const fr: Vec3[] = []
    const br: Vec3[] = []
    // a bitmap's strips and walls carry pieces of it and stay one per edge
    const smooth = seamless ? smoothOutline(drawnRing, rings) : null
    const ring = smooth ? smooth.ring : drawnRing
    for (let i = 0; i < ring.length; i += 2) {
      fr.push([ring[i]! - cx, ring[i + 1]! - cy, rimZ])
      br.push([ring[i]! - cx, ring[i + 1]! - cy, rimZ - depthPx])
    }
    rimRings.push(fr)
    const outs = smooth ? smooth.out : edgeNormals(ring, rings)
    // along a curve a piece runs a little under the next, so no seam shows between them
    const lapped = (verts: Vec3[], i: number): { lap?: Vec3[] } => {
      if (!smooth?.joined[i]) return {}
      const on = (a: Vec3, b: Vec3): Vec3 => {
        const d = Math.hypot(b[0] - a[0], b[1] - a[1]) || 1
        return [b[0] + ((b[0] - a[0]) / d) * SEAM_LAP, b[1] + ((b[1] - a[1]) / d) * SEAM_LAP, b[2]]
      }
      return { lap: [verts[0]!, on(verts[0]!, verts[1]!), on(verts[3]!, verts[2]!), verts[3]!] }
    }
    // a strip's normal: its section's lean on the outline's own normal there
    const leaning = (lean: Lean | null | undefined, i: number, side: 1 | -1): Vec3 | null => {
      const o = outs[i]
      return o && lean ? [o[0] * lean[0], o[1] * lean[0], side * lean[1]] : null
    }
    const smoothEdges = (
      leans: ReturnType<typeof sectionLeans>,
      k: number,
      i: number,
      own: Vec3,
      side: 1 | -1,
    ): { edges: [Vec3, Vec3] } | undefined => {
      const o = outs[i]
      if (!o || (!leans.joint[k - 1] && !leans.joint[k])) return undefined
      const at = (lean: Lean | null | undefined): Vec3 =>
        lean ? [o[0] * lean[0], o[1] * lean[0], side * lean[1]] : own
      return { edges: [at(leans.joint[k - 1]), at(leans.joint[k])] }
    }
    if (bevelB) {
      const backInsets = ringInsets(ring, rings, bevelBW)
      // the same strips at the back: from the walls' far edge in, and further back
      let prev = br
      const section = bevelSection(bevelB.preset)
      const leans = sectionLeans(section, bevelBW, bevelB.hPx)
      for (let k = 1; k < section.length; k++) {
        const [inset, height] = section[k]!
        const { pts: moved, reach } = backInsets.at(inset * bevelBW)
        const zAt = (i: number) =>
          rimZ -
          depthPx -
          (reach ? sectionHeightAt(section, reach[i]! / bevelBW) : height) * bevelB.hPx
        const next: Vec3[] = br.map((_, i) => [moved[i * 2]! - cx, moved[i * 2 + 1]! - cy, zAt(i)])
        for (let i = 0; i < br.length; i++) {
          const j = (i + 1) % br.length
          const verts = [prev[i]!, prev[j]!, next[j]!, next[i]!]
          const up = stripNormal(verts)
          if (!up) continue
          // of the strip's two normals the one that looks back is the outward one
          const normal: Vec3 = (smooth ? leaning(leans.strip[k], i, -1) : null) ?? [
            -up[0],
            -up[1],
            -up[2],
          ]
          faces.push({
            verts,
            ...lapped(verts, i),
            normal,
            kind: 'backBevel',
            ...smoothEdges(leans, k, i, normal, -1),
          })
        }
        prev = next
      }
      backRings.push(prev)
    } else backRings.push(br)
    if (bevel) {
      const frontInsets = ringInsets(ring, rings, bevelW)
      // strips between consecutive rings of the cross-section, each ring the outline
      // moved into the shape and raised
      let prev = fr
      const whole = bevelSection(bevel.preset, texture ? RELIEF_ROUND_STEPS : undefined)
      // the shape's line lies on the surface from the outline in, half its width
      const [section, lineStrips] =
        input.strokeColor && !texture && bevelW > 0
          ? sectionSplitAt(whole, Math.min(1, (input.strokeWidthPx ?? 1) / 2 / bevelW))
          : [whole, 0]
      const steps = section.length - 1
      const round = texture && isRoundSection(bevel.preset)
      const leans = sectionLeans(section, bevelW, bevel.hPx)
      for (let k = 1; k <= steps; k++) {
        const [inset, height] = section[k]!
        const { pts: moved, reach } = frontInsets.at(inset * bevelW)
        const z = rimZ + height * bevel.hPx
        const zAt = (i: number) =>
          reach ? rimZ + sectionHeightAt(section, reach[i]! / bevelW) * bevel.hPx : z
        const next: Vec3[] = fr.map((_, i) => [moved[i * 2]! - cx, moved[i * 2 + 1]! - cy, zAt(i)])
        for (let i = 0; i < fr.length; i++) {
          const j = (i + 1) % fr.length
          const verts = [prev[i]!, prev[j]!, next[j]!, next[i]!]
          const flatNormal = stripNormal(verts)
          if (!flatNormal) continue
          const normal = (smooth ? leaning(leans.strip[k], i, 1) : null) ?? flatNormal
          // lit for the way it leans, drawn on the bitmap's own plane
          faces.push({
            verts: texture ? verts.map((v): Vec3 => [v[0], v[1], rimZ]) : verts,
            ...lapped(verts, i),
            normal,
            kind: 'bevel',
            ...(k <= lineStrips ? { line: true } : {}),
            ...((prev[0]![2] + z) / 2 > faceZ + 1e-6 ? { over: true } : {}),
            ...(texture ? { raised: verts, uv: verts.flatMap((v) => [v[0] + cx, v[1] + cy]) } : {}),
            ...(round
              ? { turn: [((k - 1) / steps) * (Math.PI / 2), (k / steps) * (Math.PI / 2)] }
              : {}),
            ...(texture ? {} : smoothEdges(leans, k, i, normal, 1)),
          })
        }
        prev = next
      }
      frontRings.push(prev)
    } else frontRings.push(fr)
    if (depthPx <= 0) continue
    for (let i = 0; i < fr.length; i++) {
      const j = (i + 1) % fr.length
      const o = outs[i]
      if (!o) continue
      const [nx, ny] = o
      const verts = [fr[i]!, fr[j]!, br[j]!, br[i]!]
      // a bitmap's wall is drawn out of the pixels along that edge of it
      const edge = (v: Vec3, d: number) => [v[0] + cx - nx * d, v[1] + cy - ny * d]
      faces.push({
        verts,
        ...lapped(verts, i),
        normal: [nx, ny, 0],
        kind: 'side',
        ...(texture && !scene.extrusionColor
          ? {
              raised: verts,
              uv: [
                ...edge(fr[i]!, 0.5),
                ...edge(fr[j]!, 0.5),
                ...edge(fr[j]!, 1.5),
                ...edge(fr[i]!, 1.5),
              ],
            }
          : {}),
      })
    }
  }

  // Rotate the mesh (normals rotate with it; the camera matrix is orthonormal). The
  // pre-rotation normal is kept for shading: with modern cameras the light rig follows
  // the camera, so illumination is camera-invariant (evaluated in shape space).
  const shapeNormals = faces.map((f) => f.normal)
  const shapeEdges = faces.map((f) => f.edges)
  for (const f of faces) {
    if (f.edges) f.edges = [apply(m, f.edges[0]), apply(m, f.edges[1])]
    f.verts = f.verts.map((v) => apply(m, v))
    if (f.raised) f.raised = f.raised.map((v) => apply(m, v))
    if (f.lap) f.lap = f.lap.map((v) => apply(m, v))
    f.normal = apply(m, f.normal)
  }
  const frontR = frontRings.map((r) => r.map((v) => apply(m, v)))
  const rimR = rimRings.map((r) => r.map((v) => apply(m, v)))
  const backR = backRings.map((r) => r.map((v) => apply(m, v)))
  // PowerPoint's shadow is the outline moved in the plane of the shape's back: under
  // isometricTopUp 45 pt at 45 degrees lands 60 px right and 0 down, 39 px lower with 36 pt depth
  const cast = input.shadowOffset
  const castZ = rimZ - depthPx - (bevelB ? sectionFace(bevelB.preset) * bevelB.hPx : 0)
  const castR = cast
    ? rimRings.map((r) => r.map((v) => apply(m, [v[0] + cast.x, v[1] + cast.y, castZ])))
    : null
  const frontNormal = apply(m, [0, 0, 1])
  const backNormal = apply(m, [0, 0, -1])

  // Projection to screen px (still centered at the shape center).
  const eyeDist = eyeDistanceMm100(preset, scene.cameraFov) * PX_PER_MM100
  const eyeX = preset.vx * PX_PER_MM100
  const eyeY = preset.vy * PX_PER_MM100
  const skew = preset.skewAmount / 100
  const skewA = rad(preset.skewAngle)
  const origX = preset.ox * w
  const origY = preset.oy * h
  const project = (v: Vec3): [number, number] => {
    if (preset.parallel) {
      // Oblique parallel projection: depth leaks into xy along the skew angle. The angle is
      // counted in a frame with y up, this one has y down: what lies behind goes toward the
      // side the camera is named for (obliqueTopRight: up and to the right, as in PowerPoint).
      return [v[0] + v[2] * skew * Math.cos(skewA) + cx, v[1] - v[2] * skew * Math.sin(skewA) + cy]
    }
    const s = eyeDist / Math.max(eyeDist - (v[2] - 0), 1)
    return [
      origX + eyeX + (v[0] - origX - eyeX) * s + cx,
      origY + eyeY + (v[1] - origY - eyeY) * s + cy,
    ]
  }

  // The same projection for the plane z of the flat frame, as one map of its local px
  const planeMap = (z: number): number[] => {
    const row = (r: number): Vec3 => [
      m[r * 3]!,
      m[r * 3 + 1]!,
      m[r * 3 + 2]! * z - m[r * 3]! * cx - m[r * 3 + 1]! * cy,
    ]
    const [vx, vy, vz] = [row(0), row(1), row(2)]
    if (preset.parallel) {
      const kx = -skew * Math.cos(skewA)
      const ky = skew * Math.sin(skewA)
      return [
        vx[0] - vz[0] * kx,
        vx[1] - vz[1] * kx,
        vx[2] - vz[2] * kx + cx,
        vy[0] - vz[0] * ky,
        vy[1] - vz[1] * ky,
        vy[2] - vz[2] * ky + cy,
        0,
        0,
        1,
      ]
    }
    const px = origX + eyeX
    const py = origY + eyeY
    const den: Vec3 = [-vz[0], -vz[1], eyeDist - vz[2]]
    const num = (v: Vec3, p: number, c: number): Vec3 => [
      (p + c) * den[0] + v[0] * eyeDist,
      (p + c) * den[1] + v[1] * eyeDist,
      (p + c) * den[2] + (v[2] - p) * eyeDist,
    ]
    return [...num(vx, px, cx), ...num(vy, py, cy), ...den]
  }
  const plane = texture ? { plane: planeMap(rimZ) } : {}

  const { rig, lightXf } = rigOf(scene)

  const frontBase = parseRgb(texture ? VEIL_BASE : input.frontColor)
  const sideBase = parseRgb(scene.extrusionColor ?? input.sideColor)
  const lineBase = input.strokeColor ? parseRgb(input.strokeColor) : frontBase
  const wireframe = scene.material === 'legacyWireframe'
  const solid = MATERIALS[scene.material ?? ''] ?? LAMBERT
  // a plane with no bevel and no depth is the lit colour with hardly any glow: PowerPoint's
  // translucentPowder under isometricTopUp over white / black is C3D6F7 / 28395A flat,
  // CFDEFA / 354461 with a bevel or depth, 0.4 opaque both
  const plane3 = !bevel && !bevelB && depthPx <= 0
  // powder likewise: 5383D7 under isometricTopUp against the default's 4777CC and its own
  // C4D8FA with a bevel
  const mat: MaterialParams = !plane3
    ? solid
    : solid.halo
      ? { ...solid, tone: [1, 0], halo: solid.halo * FLAT_HALO }
      : scene.material === 'powder'
        ? POWDER_PLANE
        : solid

  const out: ExtrusionFaceRender[] = []
  const rnd = (n: number) => Math.round(n * 100) / 100
  const ringPath = (verts: Vec3[]): string => {
    const pts = verts.map(project)
    return `M ${pts.map((p) => `${rnd(p[0])} ${rnd(p[1])}`).join(' L ')} Z`
  }
  const capPath = (ringsOf: Vec3[][]): string => ringsOf.map(ringPath).join(' ')
  const meanZ = (verts: Vec3[]) => verts.reduce((s, v) => s + v[2], 0) / verts.length

  if (wireframe) {
    const { stroke, strokeWidthPx: sw } = wireframeLine(input, 0.75)
    // with no depth the back is the front: one line, not two on the same pixels
    if (depthPx > 0)
      out.push({ path: capPath(backR), color: 'transparent', stroke, strokeWidthPx: sw })
    // Connecting edges only at real corners (flattened curves would spray lines everywhere).
    for (let ri = 0; ri < frontR.length; ri++) {
      const fr = frontR[ri]!
      const br = backR[ri]!
      for (let i = 0; i < fr.length; i++) {
        const prev = fr[(i - 1 + fr.length) % fr.length]!
        const next = fr[(i + 1) % fr.length]!
        const a1 = Math.atan2(fr[i]![1] - prev[1], fr[i]![0] - prev[0])
        const a2 = Math.atan2(next[1] - fr[i]![1], next[0] - fr[i]![0])
        let da = Math.abs(a1 - a2)
        if (da > Math.PI) da = 2 * Math.PI - da
        if (da < rad(20)) continue
        const p1 = project(fr[i]!)
        const p2 = project(br[i]!)
        out.push({
          path: `M ${rnd(p1[0])} ${rnd(p1[1])} L ${rnd(p2[0])} ${rnd(p2[1])}`,
          color: 'transparent',
          stroke,
          strokeWidthPx: sw,
        })
      }
    }
    out.push({ path: capPath(frontR), color: 'transparent', stroke, strokeWidthPx: sw })
    return { faces: out, wireframe: true, ...plane }
  }

  // Painter order: back cap, walls far→near, front cap. Walls facing away from the
  // viewer are culled (interior walls seen through holes survive: they face the viewer).
  const viewDirAt = (verts: Vec3[]): Vec3 => {
    // Skewed parallel projection: the projector direction leans along the skew, so
    // side walls of an unrotated oblique box stay visible.
    if (preset.parallel) return [-skew * Math.cos(skewA), skew * Math.sin(skewA), 1]
    const cxv = verts.reduce((s, v) => s + v[0], 0) / verts.length
    const cyv = verts.reduce((s, v) => s + v[1], 0) / verts.length
    const czv = verts.reduce((s, v) => s + v[2], 0) / verts.length
    return [eyeX + origX - cxv, eyeY + origY - cyv, eyeDist - czv]
  }
  const facing = (normal: Vec3, verts: Vec3[]) => {
    const vd = viewDirAt(verts)
    return normal[0] * vd[0] + normal[1] * vd[1] + normal[2] * vd[2] > 0
  }

  // Skewed parallel cameras (oblique/legacy) rotate the shape under fixed lights (shade
  // with view-space normals) and look along their skew; rotating cameras move with the rig
  // attached (shape-space normals, the eye taken back to the shape by the matrix's transpose)
  const legacy = preset.skewAmount > 0 || scene.cameraPreset.startsWith('legacy')
  // (a legacy perspective camera carries a skew it does not project with)
  const lean = preset.parallel ? skew : 0
  const far = Math.hypot(lean, 1)
  const eye: Vec3 = legacy
    ? [(-lean * Math.cos(skewA)) / far, (lean * Math.sin(skewA)) / far, 1 / far]
    : [m[6], m[7], m[8]]
  // a bitmap with no depth is seen from behind as itself, mirrored: nothing stands in for it
  if (backR[0] && facing(backNormal, backR[0]) && !(texture && depthPx <= 0)) {
    out.push({
      path: capPath(backR),
      color: legacy
        ? shade(sideBase, backNormal, eye, rig, lightXf, mat)
        : shade(frontBase, [0, 0, -1], eye, rig, lightXf, mat),
    })
  }
  const wallIdx = faces
    .map((f, i) => i)
    .filter((i) => facing(faces[i]!.normal, faces[i]!.verts))
    .sort((a, b) => meanZ(faces[a]!.verts) - meanZ(faces[b]!.verts))
  const veilFace = texture
    ? shade(frontBase, legacy ? frontNormal : [0, 0, 1], eye, rig, lightXf, mat)
    : ''
  const veils: ExtrusionFaceRender[] = []
  // what stands higher than the face is in front of it, where the face is seen at all
  const over: ExtrusionFaceRender[] = []
  const capShown = !!frontR[0] && facing(frontNormal, frontR[0])
  let floored = false
  for (const i of wallIdx) {
    const f = faces[i]!
    const lit = legacy ? f.normal : shapeNormals[i]!
    if (texture && f.kind === 'bevel') {
      const veil = veilColor(shade(frontBase, lit, eye, rig, lightXf, mat), veilFace)
      if (veil) veils.push({ path: ringPath(f.verts), color: veil, veil: true })
      continue
    }
    // the face's colour under the strips: a seam between two of them shows it, not what lies
    // behind. Not under a front that keeps a fill of its own, which may let it show through
    if (
      f.kind === 'bevel' &&
      !floored &&
      capShown &&
      rimR[0] &&
      !input.frontUsesFill &&
      mat.alpha == null
    ) {
      floored = true
      out.push({
        path: capPath(rimR),
        color: shade(frontBase, legacy ? frontNormal : [0, 0, 1], eye, rig, lightXf, mat),
      })
    }
    const list = f.over && capShown ? over : out
    // a bevel is the front face turning down to the walls: it takes the face's colour;
    // one at the back of a bitmap, which has no colour of its own, takes the walls'
    // (a bevel at the back is the line's colour, not the depth's: red under green walls)
    const base =
      f.line || (f.kind === 'backBevel' && !texture)
        ? lineBase
        : f.kind === 'bevel'
          ? frontBase
          : sideBase
    const color = shade(base, lit, eye, rig, lightXf, mat)
    const edges = legacy ? f.edges : shapeEdges[i]
    const [from, to] = edges
      ? edges.map((n) => shade(base, n, eye, rig, lightXf, mat))
      : [color, color]
    const at = from !== color || to !== color ? f.verts.map(project) : null
    const hides = [color, from!, to!].every((c) => hiddenBehind(c) >= LAP_MIN_ALPHA)
    list.push({
      path: ringPath(f.lap && hides ? f.lap : f.verts),
      color,
      ...(list === over ? { over: true as const } : {}),
      ...(at
        ? { blend: { from: from!, to: to!, axis: stripAxis(at[0]!, at[1]!, at[3]!).map(rnd) } }
        : {}),
    })
  }
  let relief: ReliefRender | undefined
  if (texture) {
    // the veils lie on the front: none when it faces away
    if (frontR[0] && facing(frontNormal, frontR[0])) {
      out.push(...veils)
      const strips = faces
        .map((f, i) => ({ f, i }))
        .filter(({ f }) => f.raised && f.uv && facing(f.normal, f.raised))
        .sort((a, b) => meanZ(a.f.raised!) - meanZ(b.f.raised!))
      if (strips.length) {
        const lightAt = (shapeNormal: Vec3) =>
          reliefLight(
            surfaceLight(legacy ? apply(m, shapeNormal) : shapeNormal, eye, rig, lightXf, mat),
          )
        const pieces: ReliefFaceRender[] = []
        for (const { f, i } of strips) {
          const n = shapeNormals[i]!
          const at = f.raised!.map(project)
          // a wall is lit as the bevel that stands on it is
          let light = lightAt(n)
          let inner: ReliefFaceRender['inner']
          const flat = Math.hypot(n[0], n[1])
          if (f.turn && flat > 1e-9) {
            const out: [number, number] = [n[0] / flat, n[1] / flat]
            const turned = (a: number) => lightAt(roundNormal(out, a, bevelW, bevel!.hPx))
            light = turned(f.turn[0])
            inner = { ...turned(f.turn[1]), axis: stripAxis(at[0]!, at[1]!, at[3]!).map(rnd) }
          }
          // two triangles: each is one affine piece of the bitmap
          for (const [a, b, c] of [
            [0, 1, 3],
            [1, 2, 3],
          ] as const) {
            const pick = (k: number) => [f.uv![k * 2]!, f.uv![k * 2 + 1]!]
            pieces.push({
              dst: [...at[a]!, ...at[b]!, ...at[c]!].map(rnd),
              src: [...pick(a), ...pick(b), ...pick(c)].map(rnd),
              ...(f.over ? { over: true } : {}),
              ...light,
              ...(inner ? { inner } : {}),
            })
          }
        }
        relief = {
          faces: pieces,
          cap: { path: capPath(frontR), plane: planeMap(faceZ) },
          face: lightAt([0, 0, 1]),
        }
      }
    }
  } else if (frontR[0] && facing(frontNormal, frontR[0])) {
    out.push({
      path: capPath(frontR),
      color: input.frontUsesFill
        ? input.frontColor
        : shade(frontBase, legacy ? frontNormal : [0, 0, 1], eye, rig, lightXf, mat),
      ...(input.frontUsesFill ? { front: true } : {}),
      ...(input.strokeColor && !bevel
        ? { stroke: input.strokeColor, strokeWidthPx: input.strokeWidthPx ?? 1 }
        : {}),
    })
    out.push(...over)
  }
  // The contour is a line around all the shape shows: every face stroked at twice its width
  // and laid under them all, so only the half outside the silhouette is seen
  const contour = input.contour && input.contour.wPx > 0 ? input.contour : undefined
  // a bitmap has no front cap among the faces: its outline stands in, where it faces the eye
  const frontShown = !!rimR[0] && !!frontR[0] && facing(frontNormal, frontR[0])
  const ringed: ExtrusionFaceRender[] = contour
    ? [
        ...out.filter((f) => !f.veil).map((f) => contourUnderlay(f.path, contour)),
        // (a bitmap with no depth is drawn from behind too, as itself mirrored)
        ...(texture && (frontShown || (depthPx <= 0 && !!rimR[0]))
          ? [contourUnderlay(capPath(rimR), contour)]
          : []),
      ]
    : []
  // With no offset to lay it by, the shadow hangs on the front cap: the back cap is culled on
  // most cameras and a wall would cast a sliver
  return {
    faces: [...ringed, ...out],
    ...(castR?.[0]
      ? {
          shadowPath: capPath(castR),
          shadowPlaced: true,
          casterColor: input.frontColor,
          // one blur for the two it has on screen: across the tilt and along it
          shadowBlurScale: rnd(Math.sqrt(Math.max(0.05, Math.abs(frontNormal[2])))),
        }
      : {
          ...(rimR[0] ? { shadowPath: capPath(rimR) } : {}),
          ...(texture ? {} : casterOf(out, input.frontColor)),
        }),
    ...plane,
    ...(relief ? { relief } : {}),
  }
}
