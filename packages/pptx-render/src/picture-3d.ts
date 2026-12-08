/**
 * A picture under <a:scene3d>/<a:sp3d>: where the camera draws its flat frame, the walls
 * behind it and the bevel over it. The picture's pixels are drawn by the adapter through
 * `matrix`; everything else is built by the shape pass (scene3d.ts).
 */
import type { ExtrusionFaceRender, ReliefRender, Scene3DProps } from './scene3d'
import {
  buildBevelFaces,
  buildExtrusion,
  contourUnderlay,
  inPlaneRotationDeg,
  insetRing,
  outlinePath,
  projectPlanePoint,
} from './scene3d'

export interface PictureProjection {
  /** Row-major 3x3 map from the flat frame's local px to where they are drawn */
  matrix: number[]
  /** A parallel camera: `matrix` has no perspective row */
  affine: boolean
  /** Back cap and walls, painter order, under the picture */
  behind: ExtrusionFaceRender[]
  /** Bevel strips over the picture, for a drawing that cannot raise it */
  veils: ExtrusionFaceRender[]
  /** The lit surface as a mesh the picture is laid on, walls and bevel; `cap.plane` is scaled as `matrix` is */
  relief?: ReliefRender
  /** Drawn outline of the frame, for the shadow */
  silhouette: string
  /** Everything drawn, local px */
  bounds: { x: number; y: number; w: number; h: number }
}

export interface PictureProjectionInput {
  scene: Scene3DProps
  w: number
  h: number
  /** Outline of the frame (local px) */
  rings: number[][]
  /** px per EMU */
  scale: number
  strokeColor?: string
  /** How far the line reaches outside the frame */
  padPx: number
}

const IDENTITY = [1, 0, 0, 0, 1, 0, 0, 0, 1]
// Under the walls a drawing lays out of the picture's own edge, and where there is none
const WALL_COLOR = '#808080'

function grow(b: number[], x: number, y: number): void {
  if (x < b[0]!) b[0] = x
  if (y < b[1]!) b[1] = y
  if (x > b[2]!) b[2] = x
  if (y > b[3]!) b[3] = y
}

/**
 * The picture's 3-D, or null when the camera leaves it flat and unbevelled. `spinDeg` is a
 * camera that only turns the picture in its plane: the caller adds it to the box.
 */
export function pictureProjection(
  input: PictureProjectionInput,
): { projection?: PictureProjection; spinDeg: number } | null {
  const { scene, w, h, padPx } = input
  if (w <= 0 || h <= 0 || !input.rings.length) return null
  // PowerPoint's solid is the picture with its line: bevel, walls and shadow start at the line's outer edge
  const rings = padPx > 0 ? input.rings.map((r) => insetRing(r, input.rings, -padPx)) : input.rings
  const px = (emu: number) => emu * input.scale
  const flatBounds = { x: 0 - padPx, y: 0 - padPx, w: w + 2 * padPx, h: h + 2 * padPx }
  const spin = inPlaneRotationDeg(scene)
  if (spin != null) {
    const bev = scene.bevelTop
      ? buildBevelFaces({
          rings,
          w,
          h,
          scene,
          frontColor: WALL_COLOR,
          bevelPx: px(scene.bevelTop.wEmu),
          texture: true,
        })
      : null
    // a contour is drawn straight on too, under the picture and around its outline
    const contour =
      scene.contour && scene.contour.wEmu > 0
        ? { wPx: px(scene.contour.wEmu), color: scene.contour.color }
        : null
    if (!bev?.faces.length && !contour) return spin ? { spinDeg: spin } : null
    const outline = outlinePath(rings)
    const out = contour?.wPx ?? 0
    return {
      spinDeg: spin,
      projection: {
        matrix: IDENTITY,
        affine: true,
        behind: contour ? [contourUnderlay(outline, contour)] : [],
        veils: bev?.faces ?? [],
        ...(bev?.faces.length && bev.relief ? { relief: bev.relief } : {}),
        silhouette: bev?.shadowPath ?? outline,
        bounds: {
          x: flatBounds.x - out,
          y: flatBounds.y - out,
          w: flatBounds.w + 2 * out,
          h: flatBounds.h + 2 * out,
        },
      },
    }
  }
  const ext = buildExtrusion({
    rings,
    w,
    h,
    depthPx: px(scene.extrusionEmu ?? 0),
    zPx: px(scene.zEmu ?? 0),
    scene,
    frontColor: WALL_COLOR,
    sideColor: scene.extrusionColor ?? input.strokeColor ?? WALL_COLOR,
    ...(input.strokeColor ? { strokeColor: input.strokeColor } : {}),
    hairlinePx: px(3175),
    ...(scene.bevelTop
      ? {
          bevel: {
            wPx: px(scene.bevelTop.wEmu),
            hPx: px(scene.bevelTop.hEmu),
            preset: scene.bevelTop.preset,
          },
        }
      : {}),
    ...(scene.bevelBottom
      ? {
          bevelBottom: {
            wPx: px(scene.bevelBottom.wEmu),
            hPx: px(scene.bevelBottom.hEmu),
            preset: scene.bevelBottom.preset,
          },
        }
      : {}),
    ...(scene.contour
      ? { contour: { wPx: px(scene.contour.wEmu), color: scene.contour.color } }
      : {}),
    texture: true,
  })
  // scaled so that a map without a perspective row is a plain affine one
  const unit = ext?.plane?.[8] ?? 0
  if (!ext?.plane || !(unit > 1e-9)) return null
  const matrix = ext.plane.map((v) => v / unit + 0)
  const b = [Infinity, Infinity, -Infinity, -Infinity]
  for (const [x, y] of [
    [flatBounds.x, flatBounds.y],
    [flatBounds.x + flatBounds.w, flatBounds.y],
    [flatBounds.x + flatBounds.w, flatBounds.y + flatBounds.h],
    [flatBounds.x, flatBounds.y + flatBounds.h],
  ] as const) {
    const p = projectPlanePoint(matrix, x, y)
    // a corner behind the eye has no drawing: the picture stays flat
    if (!p) return null
    grow(b, p[0], p[1])
  }
  const behind = ext.faces.filter((f) => !f.veil)
  for (const f of behind) {
    const nums = f.path.match(/-?\d+(?:\.\d+)?(?:e-?\d+)?/g) ?? []
    // a stroked face reaches half its width past its points: the contour is such a one
    const reach = f.stroke ? (f.strokeWidthPx ?? 1) / 2 : 0
    for (let i = 0; i + 1 < nums.length; i += 2) {
      grow(b, Number(nums[i]) - reach, Number(nums[i + 1]) - reach)
      grow(b, Number(nums[i]) + reach, Number(nums[i + 1]) + reach)
    }
  }
  let relief: ReliefRender | undefined
  const capUnit = ext.relief?.cap?.plane[8] ?? 0
  if (ext.relief?.cap && capUnit > 1e-9) {
    relief = {
      ...ext.relief,
      cap: { path: ext.relief.cap.path, plane: ext.relief.cap.plane.map((v) => v / capUnit + 0) },
    }
    const nums = relief.cap!.path.match(/-?\d+(?:\.\d+)?(?:e-?\d+)?/g) ?? []
    for (let i = 0; i + 1 < nums.length; i += 2) grow(b, Number(nums[i]), Number(nums[i + 1]))
    for (const f of relief.faces)
      for (let i = 0; i + 1 < f.dst.length; i += 2) grow(b, f.dst[i]!, f.dst[i + 1]!)
  }
  if (!b.every(Number.isFinite)) return null
  return {
    spinDeg: 0,
    projection: {
      matrix,
      affine: matrix[6] === 0 && matrix[7] === 0,
      behind,
      veils: ext.faces.filter((f) => f.veil),
      ...(relief ? { relief } : {}),
      silhouette: ext.shadowPath ?? '',
      bounds: { x: b[0]!, y: b[1]!, w: b[2]! - b[0]!, h: b[3]! - b[1]! },
    },
  }
}

export interface WarpTriangle {
  /** Destination corners, x0 y0 x1 y1 x2 y2 */
  dst: number[]
  /** Canvas transform (a b c d e f) that lays the source over this triangle */
  m: [number, number, number, number, number, number]
}

/** Canvas transform (a b c d e f) that takes the triangle `src` onto `dst`; null for one of no area */
export function triangleMap(src: number[], dst: number[]): WarpTriangle['m'] | null {
  const [x0, y0, x1, y1, x2, y2] = src as [number, number, number, number, number, number]
  const det = (x1 - x0) * (y2 - y0) - (x2 - x0) * (y1 - y0)
  if (Math.abs(det) < 1e-12) return null
  const solve = (u0: number, u1: number, u2: number): [number, number, number] => {
    const p = ((u1 - u0) * (y2 - y0) - (u2 - u0) * (y1 - y0)) / det
    const q = ((u2 - u0) * (x1 - x0) - (u1 - u0) * (x2 - x0)) / det
    return [p, q, u0 - p * x0 - q * y0]
  }
  const [ma, mc, me] = solve(dst[0]!, dst[2]!, dst[4]!)
  const [mb, md, mf] = solve(dst[1]!, dst[3]!, dst[5]!)
  return [ma, mb, mc, md, me, mf]
}

/**
 * A perspective drawing of the source rectangle as triangles, each an affine piece of the
 * map: clip to `dst`, set `m`, draw the whole source. Cells behind the eye are left out.
 */
export function warpTriangles(
  matrix: number[],
  src: { x: number; y: number; w: number; h: number },
  cells = 16,
): WarpTriangle[] {
  const n = Math.max(1, Math.min(64, Math.floor(cells)))
  const sx = (i: number) => src.x + (src.w * i) / n
  const sy = (j: number) => src.y + (src.h * j) / n
  const grid: Array<[number, number] | null> = []
  for (let j = 0; j <= n; j++)
    for (let i = 0; i <= n; i++) grid.push(projectPlanePoint(matrix, sx(i), sy(j)))
  const out: WarpTriangle[] = []
  const tri = (a: [number, number], b: [number, number], c: [number, number]) => {
    const [pa, pb, pc] = [a, b, c].map(([i, j]) => grid[j * (n + 1) + i])
    if (!pa || !pb || !pc) return
    const dst = [...pa, ...pb, ...pc]
    const m = triangleMap([sx(a[0]), sy(a[1]), sx(b[0]), sy(b[1]), sx(c[0]), sy(c[1])], dst)
    if (m) out.push({ dst, m })
  }
  for (let j = 0; j < n; j++)
    for (let i = 0; i < n; i++) {
      tri([i, j], [i + 1, j], [i, j + 1])
      tri([i + 1, j], [i + 1, j + 1], [i, j + 1])
    }
  return out
}
