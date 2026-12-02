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
  /** Over a bitmap front: a wash of black or white ('#RRGGBBAA') that dims or lifts the picture under it */
  veil?: true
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
  /** Bitmap front: where its plane is drawn, a row-major 3x3 map of local px (see `projectPlanePoint`) */
  plane?: number[]
  /** Bitmap front under a bevel: the same surface as a mesh that carries the bitmap */
  relief?: ReliefRender
}

/** The face whose fill backs the shadow silhouette: the front cap, else the last filled face (wireframes have none). */
export function extrusionFrontFace(faces: ExtrusionFaceRender[]): ExtrusionFaceRender | undefined {
  return faces.find((f) => f.front) ?? faces.filter((f) => f.color !== 'transparent').at(-1)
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
    lights: [
      L(1, 1, 1, 0, -1, 0),
      L(1, 1, 1, 0.8227, -0.1882, -0.5364, false),
      L(-0.5, -0.5, -0.5, 0, 0, -1),
      L(0.5, 0.5, 0.5, 0, 1, 0),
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
  soft: { ambient: 0.3, lights: [L(0.8, 0.8, 0.8, -0.6897, 0.2484, -0.6802)] },
  sunrise: {
    ambient: 0,
    lights: [
      L(0.667, 0.63, 0.527, 0.6574, -0.7316, -0.1806),
      L(0.459, 0.459, 0.371, -0.2781, -0.4509, -0.8482, true, false),
      L(0.826, 0.712, 0.638, 0.672, -0.6185, -0.4073),
      L(1.511, 1.319, 0.994, -0.1825, 0.968, 0.1722),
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

/** prstMaterial shading params: Blinn-Phong specular strength/exponent, diffuse/ambient scale,
 *  rim darkening (dkEdge). Calibrated against Scene3d_material_highlight PowerPoint renders. */
interface MaterialParams {
  spec: number
  shin: number
  diffuse: number
  ambient: number
  rim?: number
}
const MATERIALS: Record<string, MaterialParams> = {
  warmMatte: { spec: 0.5, shin: 3, diffuse: 1, ambient: 1 },
  matte: { spec: 0, shin: 1, diffuse: 1, ambient: 1 },
  flat: { spec: 0, shin: 1, diffuse: 1, ambient: 1 },
  legacyMatte: { spec: 0, shin: 1, diffuse: 1, ambient: 1 },
  plastic: { spec: 0.6, shin: 6, diffuse: 1, ambient: 1 },
  legacyPlastic: { spec: 0.8, shin: 4, diffuse: 1, ambient: 1 },
  metal: { spec: 0.9, shin: 4, diffuse: 1.05, ambient: 1 },
  legacyMetal: { spec: 0.9, shin: 5, diffuse: 0.55, ambient: 0.6 },
  softmetal: { spec: 0.6, shin: 4, diffuse: 1, ambient: 1 },
  dkEdge: { spec: 0.8, shin: 5, diffuse: 1, ambient: 1, rim: 0.45 },
  softEdge: { spec: 0.4, shin: 4, diffuse: 1, ambient: 1 },
  clear: { spec: 0.8, shin: 5, diffuse: 1, ambient: 1 },
  powder: { spec: 0.3, shin: 3, diffuse: 1, ambient: 1 },
  translucentPowder: { spec: 0.3, shin: 3, diffuse: 1, ambient: 1 },
}
const DEFAULT_MATERIAL = MATERIALS.warmMatte!
const LAMBERT: MaterialParams = { spec: 0, shin: 1, diffuse: 1, ambient: 1 }

/** Blinn-Phong shading of a base color by the rig's ambient + diffuse lights plus a
 *  material specular term (view direction = +z toward the viewer). */
/** Unclamped lighting of a normal: per-channel diffuse+ambient factors and the additive specular (0..1). */
function lightTerms(
  normal: Vec3,
  rig: LightRig,
  lightXf: Mat3,
  mat: MaterialParams,
  viewNormal: Vec3,
): { f: [number, number, number]; spec: number } {
  let fr = rig.ambient * mat.ambient
  let fg = fr
  let fb = fr
  let spec = 0
  for (const l of rig.lights) {
    // MS-OI29500 light directions are in MSO's rig frame; map into the screen frame
    // (x right, y down, z toward viewer): (x,y,z) → (-y, x, z). Verified against the
    // harsh rig's lit/dark walls in PowerPoint renders.
    const dir = apply(lightXf, [-l.y, l.x, l.z])
    const len = Math.hypot(dir[0], dir[1], dir[2]) || 1
    // The table stores the light's travel direction; illumination uses the vector toward the light.
    const lx = -dir[0] / len
    const ly = -dir[1] / len
    const lz = -dir[2] / len
    const d = Math.max(0, normal[0] * lx + normal[1] * ly + normal[2] * lz)
    if (l.diffuse) {
      fr += d * l.r * mat.diffuse
      fg += d * l.g * mat.diffuse
      fb += d * l.b * mat.diffuse
    }
    if (mat.spec > 0) {
      // Blinn-Phong half vector against the straight-on viewer
      const hl = Math.hypot(lx, ly, lz + 1) || 1
      const nh = Math.max(
        0,
        (viewNormal[0] * lx + viewNormal[1] * ly + viewNormal[2] * (lz + 1)) / hl,
      )
      spec += Math.pow(nh, mat.shin) * mat.spec * Math.max(l.r, l.g, l.b)
    }
  }
  if (mat.rim) {
    // dkEdge: faces turning away from the viewer darken toward the silhouette
    const facing = Math.min(1, Math.abs(viewNormal[2]))
    const k = mat.rim + (1 - mat.rim) * facing
    fr *= k
    fg *= k
    fb *= k
  }
  return { f: [fr, fg, fb], spec }
}

function shade(
  base: [number, number, number],
  normal: Vec3,
  rig: LightRig,
  lightXf: Mat3,
  mat: MaterialParams = LAMBERT,
  // Specular highlights depend on the eye, so they always use the view-space normal
  // even when diffuse shading is camera-invariant (shape-space normal)
  viewNormal: Vec3 = normal,
): string {
  const { f, spec } = lightTerms(normal, rig, lightXf, mat, viewNormal)
  const s = spec * 255
  return `#${toHex(base[0] * f[0] + s)}${toHex(base[1] * f[1] + s)}${toHex(base[2] * f[2] + s)}`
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
}

// The highlight of a straight-on bevel and of the face it surrounds, the same for every
// material that shows one: measured across PowerPoint's circle bevel under threePt, where it
// peaks at 1.5 times the face on the strips that turn the key light toward the eye, is gone
// on a 45 degree chamfer, and lifts the face itself from 4777CD to 4B7BD0
const BEVEL_SPEC = 0.19
const BEVEL_SHININESS = 34
// A tilted bevel shows a broader one: the material's own, by this much (one strip of
// PowerPoint's tilted angle bevel, 1.28 times the face)
const TILTED_SPEC_GAIN = 0.35
// On a bitmap the same highlight is stronger: across PowerPoint's circle bevel of a picture
// under threePt it adds 58 where the top band leans 23 degrees, half of that 12 degrees to
// either side, and 5 on the face
const RELIEF_SPEC = 0.29
// A bitmap's round bevel is cut finer than a shape's and lit smoothly across each strip
const RELIEF_ROUND_STEPS = 10

/**
 * Colour of a bevel strip or of the bevelled face. PowerPoint lights a bevel from where the
 * rig's `dir` says (dir="t": the top band bright, the bottom one dark), which the rig table
 * gives once the lights' vertical sense is mirrored. Checked straight on, on its circle bevel
 * under the fifteen rigs: every band within 0.11 of the face's luminance but under soft,
 * whose table is too contrasty. `view` is the eye's direction in the frame of `normal`;
 * `tilted` names the material whose highlight a bevel seen at an angle shows.
 */
function shadeBevel(
  base: [number, number, number],
  normal: Vec3,
  view: Vec3,
  rig: LightRig,
  lightXf: Mat3,
  tilted?: MaterialParams,
): string {
  const { f, s } = bevelLight(normal, view, rig, lightXf, tilted)
  return `#${toHex(base[0] * f[0]! + s)}${toHex(base[1] * f[1]! + s)}${toHex(base[2] * f[2]! + s)}`
}

/**
 * The light `shadeBevel` puts on a surface: what its colour is multiplied by and the highlight
 * added (0..255). `bitmap`: the surface carries a picture, which PowerPoint lights under a
 * camera as it does straight on, face and all: the sharp highlight alone, wherever the eye is.
 */
function bevelLight(
  normal: Vec3,
  view: Vec3,
  rig: LightRig,
  lightXf: Mat3,
  tilted?: MaterialParams,
  bitmap = false,
): { f: number[]; s: number } {
  const mat = tilted ?? LAMBERT
  const f = [rig.ambient * mat.ambient, rig.ambient * mat.ambient, rig.ambient * mat.ambient]
  let spec = 0
  let broad = 0
  const wide = !!tilted && tilted.spec > 0 && !bitmap
  for (const l of rig.lights) {
    const dir = apply(lightXf, [-l.y, l.x, l.z])
    const len = Math.hypot(dir[0], dir[1], dir[2]) || 1
    const t: Vec3 = [-dir[0] / len, dir[1] / len, -dir[2] / len]
    const d = Math.max(0, normal[0] * t[0] + normal[1] * t[1] + normal[2] * t[2])
    if (l.diffuse) {
      f[0]! += d * l.r * mat.diffuse
      f[1]! += d * l.g * mat.diffuse
      f[2]! += d * l.b * mat.diffuse
    }
    const strength = Math.max(l.r, l.g, l.b)
    const sharp = l.highlight && (!tilted || bitmap)
    if (d <= 0 || strength <= 0 || !(wide || sharp)) continue
    const hx = t[0] + view[0]
    const hy = t[1] + view[1]
    const hz = t[2] + view[2]
    const nh = Math.max(
      0,
      (normal[0] * hx + normal[1] * hy + normal[2] * hz) / (Math.hypot(hx, hy, hz) || 1),
    )
    if (wide) broad += Math.pow(nh, tilted.shin) * tilted.spec * TILTED_SPEC_GAIN * strength
    if (sharp)
      spec += Math.pow(nh, BEVEL_SHININESS) * (bitmap ? RELIEF_SPEC : BEVEL_SPEC) * strength
  }
  // tilted, the front face is drawn without the material's highlight: a strip that barely
  // leans away from it takes next to none, so the bevel meets the face without a step
  const lean = Math.min(1, (1 - Math.abs(normal[2])) / 0.15)
  return { f, s: (spec + broad * lean) * 255 }
}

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
 * translucentPowder lifts the whole face toward the rig's light: PowerPoint renders it as
 * 0.69 × fill + a rig-dependent additive, capped at 227 per channel (probe decks: six fills ×
 * fifteen rigs; colored rigs add per channel).
 */
const POWDER_TINT: Record<string, [number, number, number]> = {
  chilly: [51, 51, 59],
  threePt: [98, 98, 98],
  flat: [76, 76, 76],
  soft: [72, 72, 72],
  harsh: [65, 65, 65],
  balanced: [90, 90, 90],
  brightRoom: [67, 67, 67],
  glow: [54, 54, 54],
  contrasting: [54, 54, 54],
  twoPt: [83, 83, 83],
  flood: [55, 55, 55],
  freezing: [16, 25, 41],
  morning: [41, 37, 26],
  sunrise: [35, 29, 13],
  sunset: [37, 16, 0],
}
const POWDER_SCALE = 0.69
const POWDER_CAP = 227
/** A straight-on shape with no bevel keeps the fill under the white rigs but takes the rig's
 *  light color and intensity under the colored/dim ones (probe: matte gray under flood → 85%). */
const FACE_MUL: Record<string, [number, number, number]> = {
  glow: [0.98, 0.98, 0.98],
  contrasting: [0.98, 0.98, 0.98],
  twoPt: [0.97, 0.97, 0.97],
  flood: [0.85, 0.85, 0.85],
  freezing: [0.66, 0.75, 0.86],
  morning: [0.86, 0.84, 0.76],
  sunrise: [0.84, 0.78, 0.66],
  sunset: [0.85, 0.68, 0.53],
}
/** #RRGGBBAA alpha suffix: translucent fills keep it on the face and the bands */
const alphaOf = (hex: string): string => (/^#[0-9a-fA-F]{8}$/.test(hex) ? hex.slice(7) : '')
const rgbHex = (c: number[], alpha = ''): string =>
  `#${toHex(c[0]!)}${toHex(c[1]!)}${toHex(c[2]!)}${alpha}`

export function bevelMaterialFaceColor(fill: string, scene: Scene3DProps): string {
  const rig = scene.lightRig ?? 'threePt'
  const base = parseRgb(fill)
  if (scene.material !== 'translucentPowder' && scene.material !== 'powder') {
    const mul = scene.material === 'flat' ? undefined : FACE_MUL[rig]
    return mul
      ? rgbHex(
          base.map((v, i) => v * mul[i]!),
          alphaOf(fill),
        )
      : fill
  }
  const k = POWDER_TINT[rig]
  if (!k) return fill
  const c = base.map((v, i) => Math.min(POWDER_CAP, v * POWDER_SCALE + k[i]!))
  return rgbHex(c, alphaOf(fill))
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
  const outer = rings[0]
  if (!outer || outer.length < 6 || input.bevelPx <= 0) return null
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
  const powder = !texture && (scene.material === 'translucentPowder' || scene.material === 'powder')
  const eye: Vec3 = [0, 0, 1]
  const lit = (normal: Vec3) => parseRgb(shadeBevel(base, normal, eye, rig, lightXf))
  const litFace = lit(eye)
  const reliefAt = (normal: Vec3) =>
    reliefLight(bevelLight(normal, eye, rig, lightXf, undefined, true))
  const relief: ReliefFaceRender[] = []
  // translucentPowder lifts the face toward the rig's light and shows a softer bevel
  const face = powder ? parseRgb(bevelMaterialFaceColor(input.frontColor, scene)) : litFace
  const band = (normal: Vec3): string => {
    const c = lit(normal)
    return rgbHex(powder ? c.map((v, i) => face[i]! + (v - litFace[i]!) * 0.7) : c, alpha)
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
  // test point is always inside the outline and would flip them)
  const n = outer.length / 2
  const normals: Array<[number, number] | null> = []
  for (let i = 0; i < n; i++) {
    const j = (i + 1) % n
    const ex = outer[j * 2]! - outer[i * 2]!
    const ey = outer[j * 2 + 1]! - outer[i * 2 + 1]!
    const el = Math.hypot(ex, ey)
    if (el < 1e-6) {
      normals.push(null)
      continue
    }
    let nx = ey / el
    let ny = -ex / el
    const mx = (outer[i * 2]! + outer[j * 2]!) / 2
    const my = (outer[i * 2 + 1]! + outer[j * 2 + 1]!) / 2
    if (insideRings(rings, mx + nx * 0.75, my + ny * 0.75)) {
      nx = -nx
      ny = -ny
    }
    normals.push([nx, ny])
  }
  let prevRing = outer
  const section = bevelSection(bevel?.preset ?? 'circle', texture ? RELIEF_ROUND_STEPS : undefined)
  const round = texture && isRoundSection(section)
  // softRound is lit as a groove: its bands take the light the opposite bands of a circle
  // bevel take (PowerPoint under threePt: bottom 1.28 of the face, top 0.97)
  const lean = bevel?.preset === 'softRound' ? -1 : 1
  for (let k = 1; k < section.length; k++) {
    const [inset, height] = section[k]!
    const [inset0, height0] = section[k - 1]!
    const ring = insetRing(outer, rings, inset * bw)
    // the strip rises `rise` over `run` on its way in: its normal leans outward by that slope
    const run = (inset - inset0) * bw
    const rise = (height - height0) * bh
    const len = Math.hypot(run, rise)
    if (len > 1e-6 && run > 1e-6) {
      for (let i = 0; i < n; i++) {
        const j = (i + 1) % n
        const nrm = normals[i]
        if (!nrm) continue
        const normal: Vec3 = [(lean * nrm[0] * rise) / len, (lean * nrm[1] * rise) / len, run / len]
        const color = band(normal)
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
        out.push({
          path: poly(quad),
          ...(veil ? { color: veil, veil: true as const } : { color }),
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
    color: input.frontUsesFill ? input.frontColor : rgbHex(face, alpha),
    ...(input.frontUsesFill ? { front: true } : {}),
  })
  if (input.strokeColor) out.push(bevelOutline(contour, input.strokeColor, input.strokeWidthPx))
  return { faces: out, shadowPath: contour, flat: true }
}

/**
 * Bevel cross-section from the outline to the front face, as (inset 0..1 of the bevel
 * width, height 0..1 of the bevel height) points. The circle is a quarter round and the
 * angle a straight chamfer; the others carry the one point PowerPoint's silhouette of a
 * tilted bevel gives away (how far the far corner stands above the outline), not their
 * full relief.
 */
function bevelSection(preset: string, roundSteps = 6): Array<[number, number]> {
  const line = (...mid: Array<[number, number]>): Array<[number, number]> => [
    [0, 0],
    ...mid,
    [1, 1],
  ]
  switch (preset) {
    case 'angle':
    case 'artDeco':
      return line()
    // a rim that stands up at the outline and then leans gently in to the face
    case 'slope':
      return line([0.1, 0.9])
    case 'hardEdge':
      return line([0.1, 0.85])
    case 'coolSlant':
      return line([0.1, 0.4])
    case 'relaxedInset':
      return line([0.4, 1])
    // a ledge, a step up, a ledge
    case 'cross':
      return line([0.45, 0.15], [0.55, 0.85])
    case 'convex':
      return line([0.5, 0.6])
    case 'riblet':
      return line([0.3, 0.7])
    case 'divot':
      return line([0.25, 0.75])
    // a tight round at the outline, flat from there in
    case 'softRound':
      return line([0.06, 0.72], [0.25, 0.93])
    default: {
      const steps = roundSteps
      return Array.from({ length: steps + 1 }, (_, k): [number, number] => {
        const a = (k / steps) * (Math.PI / 2)
        return [1 - Math.cos(a), Math.sin(a)]
      })
    }
  }
}

/** The quarter round is the one section of more than three strips */
const isRoundSection = (section: Array<[number, number]>) => section.length > 4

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

  // 3D mesh: front cap at z=zOff, the bevel down to the outline, walls from there to the
  // back cap, one per outline edge.
  const faces: Face3[] = []
  const frontRings: Vec3[][] = []
  const rimRings: Vec3[][] = []
  const backRings: Vec3[][] = []
  for (const ring of rings) {
    const fr: Vec3[] = []
    const br: Vec3[] = []
    for (let i = 0; i < ring.length; i += 2) {
      fr.push([ring[i]! - cx, ring[i + 1]! - cy, rimZ])
      br.push([ring[i]! - cx, ring[i + 1]! - cy, rimZ - depthPx])
    }
    rimRings.push(fr)
    if (bevelB) {
      // the same strips at the back: from the walls' far edge in, and further back
      let prev = br
      for (const [inset, height] of bevelSection(bevelB.preset).slice(1)) {
        const moved = insetRing(ring, rings, inset * bevelBW)
        const z = rimZ - depthPx - height * bevelB.hPx
        const next: Vec3[] = br.map((_, i) => [moved[i * 2]! - cx, moved[i * 2 + 1]! - cy, z])
        for (let i = 0; i < br.length; i++) {
          const j = (i + 1) % br.length
          const verts = [prev[i]!, prev[j]!, next[j]!, next[i]!]
          const up = stripNormal(verts)
          if (!up) continue
          // of the strip's two normals the one that looks back is the outward one
          faces.push({ verts, normal: [-up[0], -up[1], -up[2]], kind: 'backBevel' })
        }
        prev = next
      }
      backRings.push(prev)
    } else backRings.push(br)
    if (bevel) {
      // strips between consecutive rings of the cross-section, each ring the outline
      // moved into the shape and raised
      let prev = fr
      const section = bevelSection(bevel.preset, texture ? RELIEF_ROUND_STEPS : undefined)
      const steps = section.length - 1
      const round = texture && isRoundSection(section)
      for (let k = 1; k <= steps; k++) {
        const [inset, height] = section[k]!
        const moved = insetRing(ring, rings, inset * bevelW)
        const z = rimZ + height * bevel.hPx
        const next: Vec3[] = fr.map((_, i) => [moved[i * 2]! - cx, moved[i * 2 + 1]! - cy, z])
        for (let i = 0; i < fr.length; i++) {
          const j = (i + 1) % fr.length
          const verts = [prev[i]!, prev[j]!, next[j]!, next[i]!]
          const normal = stripNormal(verts)
          if (!normal) continue
          // lit for the way it leans, drawn on the bitmap's own plane
          const drawn = texture ? verts.map((v): Vec3 => [v[0], v[1], rimZ]) : verts
          faces.push({
            verts: drawn,
            normal,
            kind: 'bevel',
            ...(texture ? { raised: verts, uv: verts.flatMap((v) => [v[0] + cx, v[1] + cy]) } : {}),
            ...(round
              ? { turn: [((k - 1) / steps) * (Math.PI / 2), (k / steps) * (Math.PI / 2)] }
              : {}),
          })
        }
        prev = next
      }
      frontRings.push(prev)
    } else frontRings.push(fr)
    if (depthPx <= 0) continue
    for (let i = 0; i < fr.length; i++) {
      const j = (i + 1) % fr.length
      const ex = fr[j]![0] - fr[i]![0]
      const ey = fr[j]![1] - fr[i]![1]
      const elen = Math.hypot(ex, ey)
      if (elen < 1e-6) continue
      // Outward 2D wall normal: probe both perpendiculars against the even-odd interior.
      let nx = ey / elen
      let ny = -ex / elen
      const mx = (fr[i]![0] + fr[j]![0]) / 2 + cx
      const my = (fr[i]![1] + fr[j]![1]) / 2 + cy
      if (insideRings(rings, mx + nx * 0.75, my + ny * 0.75)) {
        nx = -nx
        ny = -ny
      }
      const verts = [fr[i]!, fr[j]!, br[j]!, br[i]!]
      // a bitmap's wall is drawn out of the pixels along that edge of it
      const edge = (v: Vec3, d: number) => [v[0] + cx - nx * d, v[1] + cy - ny * d]
      faces.push({
        verts,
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
  for (const f of faces) {
    f.verts = f.verts.map((v) => apply(m, v))
    if (f.raised) f.raised = f.raised.map((v) => apply(m, v))
    f.normal = apply(m, f.normal)
  }
  const frontR = frontRings.map((r) => r.map((v) => apply(m, v)))
  const rimR = rimRings.map((r) => r.map((v) => apply(m, v)))
  const backR = backRings.map((r) => r.map((v) => apply(m, v)))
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
  const wireframe = scene.material === 'legacyWireframe'
  // Material shading only for an explicit prstMaterial: the default (absent) keeps the
  // plain Lambert look every calibrated deck was measured with
  const mat = scene.material ? (MATERIALS[scene.material] ?? DEFAULT_MATERIAL) : LAMBERT
  // Caps keep the authored look — PowerPoint puts the material highlight on the walls only
  const capMat = { ...mat, spec: 0 }
  // a file that names no material has PowerPoint's default one, whose sheen a bevel shows
  const bevelMat = scene.material ? mat : DEFAULT_MATERIAL
  // the camera matrix is orthonormal: its transpose takes the eye's direction back to the shape
  const eyeInShape: Vec3 = [m[6], m[7], m[8]]

  const out: ExtrusionFaceRender[] = []
  const rnd = (n: number) => Math.round(n * 100) / 100
  const ringPath = (verts: Vec3[]): string => {
    const pts = verts.map(project)
    return `M ${pts.map((p) => `${rnd(p[0])} ${rnd(p[1])}`).join(' L ')} Z`
  }
  const capPath = (ringsOf: Vec3[][]): string => ringsOf.map(ringPath).join(' ')
  const meanZ = (verts: Vec3[]) => verts.reduce((s, v) => s + v[2], 0) / verts.length

  if (wireframe) {
    const sw = Math.max(input.strokeWidthPx ?? 1, 0.75)
    const stroke = input.strokeColor ?? '#000000'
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
  // with view-space normals); rotating cameras (isometric/perspective/orthographic) move
  // the camera with the rig attached (shade with shape-space normals, so the authored
  // appearance survives every preset and the back cap goes dark).
  const legacy = preset.skewAmount > 0 || scene.cameraPreset.startsWith('legacy')
  // a bitmap with no depth is seen from behind as itself, mirrored: nothing stands in for it
  if (backR[0] && facing(backNormal, backR[0]) && !(texture && depthPx <= 0)) {
    out.push({
      path: capPath(backR),
      color: legacy
        ? shade(sideBase, backNormal, rig, lightXf, capMat)
        : shade(frontBase, [0, 0, -1], rig, lightXf, capMat, backNormal),
    })
  }
  const wallIdx = faces
    .map((f, i) => i)
    .filter((i) => facing(faces[i]!.normal, faces[i]!.verts))
    .sort((a, b) => meanZ(faces[a]!.verts) - meanZ(faces[b]!.verts))
  const bevelEye: Vec3 = legacy ? [0, 0, 1] : eyeInShape
  const veilFace = texture
    ? shadeBevel(frontBase, legacy ? frontNormal : [0, 0, 1], bevelEye, rig, lightXf, bevelMat)
    : ''
  const veils: ExtrusionFaceRender[] = []
  for (const i of wallIdx) {
    const f = faces[i]!
    const lit = legacy ? f.normal : shapeNormals[i]!
    if (texture && f.kind === 'bevel') {
      const veil = veilColor(shadeBevel(frontBase, lit, bevelEye, rig, lightXf, bevelMat), veilFace)
      if (veil) veils.push({ path: ringPath(f.verts), color: veil, veil: true })
      continue
    }
    out.push({
      path: ringPath(f.verts),
      // a bevel is the front face turning down to the walls: it takes the face's colour;
      // one at the back of a bitmap, which has no colour of its own, takes the walls'
      color:
        f.kind === 'bevel' || (f.kind === 'backBevel' && !texture)
          ? shadeBevel(frontBase, lit, bevelEye, rig, lightXf, bevelMat)
          : shade(sideBase, lit, rig, lightXf, mat, f.normal),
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
            bevelLight(
              legacy ? apply(m, shapeNormal) : shapeNormal,
              bevelEye,
              rig,
              lightXf,
              bevelMat,
              true,
            ),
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
              ...light,
              ...(inner ? { inner } : {}),
            })
          }
        }
        relief = {
          faces: pieces,
          cap: { path: capPath(frontR), plane: planeMap(zOff) },
          face: lightAt([0, 0, 1]),
        }
      }
    }
  } else if (frontR[0] && facing(frontNormal, frontR[0])) {
    out.push({
      path: capPath(frontR),
      color: input.frontUsesFill
        ? input.frontColor
        : shade(frontBase, legacy ? frontNormal : [0, 0, 1], rig, lightXf, capMat, frontNormal),
      ...(input.frontUsesFill ? { front: true } : {}),
      ...(input.strokeColor && !bevel
        ? { stroke: input.strokeColor, strokeWidthPx: input.strokeWidthPx ?? 1 }
        : {}),
    })
    // the line belongs to the front cap: seen and ordered with it, on a bevelled shape too
    if (bevel && input.strokeColor && rimR[0])
      out.push(bevelOutline(capPath(rimR), input.strokeColor, input.strokeWidthPx))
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
  // The shadow hangs on the front cap: the back cap is culled on most cameras and a wall
  // would cast a sliver
  return {
    faces: [...ringed, ...out],
    ...(rimR[0] ? { shadowPath: capPath(rimR) } : {}),
    ...plane,
    ...(relief ? { relief } : {}),
  }
}
