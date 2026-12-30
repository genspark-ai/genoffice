import { useId } from 'react'
import {
  buildBevelFaces,
  buildExtrusion,
  contourUnderlay,
  outlinePath,
  shadowSigma,
  type ExtrusionFaceRender,
  type Scene3DProps,
} from '@genoffice/pptx-render'
import { accentColors, type EffectPick, type EffectSection } from '../effect-presets'

/** The effect galleries shown as tiles: their grid, the picture's side and the shape's scale */
export const EFFECT_TILES: Partial<
  Record<EffectSection['id'], { grid: string; side: number; scale: number }>
> = {
  preset: { grid: 'rb-tiles-fx', side: 44, scale: 0.45 },
  bevel: { grid: 'rb-tiles-fx', side: 44, scale: 0.45 },
  shadow: { grid: 'rb-tiles-shadow', side: 56, scale: 1 },
}

// a sample of document content: the default first accent on a white slide
const FILL = `#${accentColors(null)[0]}`
const PAPER = '#FFFFFF'
const SHAPE = 26
const RINGS = [[0, 0, SHAPE, 0, SHAPE, SHAPE, 0, SHAPE]]
const OUTLINE = outlinePath(RINGS)
const DEFAULT_BEVEL = 76200
/** a shadow thrown further than this (px) is drawn nearer, to stay in the tile */
const FAR = 8

const bevelOf = (b: NonNullable<EffectPick['bevel']>) => ({
  wEmu: b.w ?? DEFAULT_BEVEL,
  hEmu: b.h ?? DEFAULT_BEVEL,
  preset: b.prst,
})

function facesOf(fx: EffectPick, px: (emu: number) => number): ExtrusionFaceRender[] {
  const flat: ExtrusionFaceRender[] = [{ path: OUTLINE, color: FILL }]
  if (!fx.bevel && !fx.camera) return flat
  const { camera, lightRig: light, bevel, bevelBottom, contour, material } = fx
  const scene: Scene3DProps = {
    cameraPreset: camera?.prst ?? 'orthographicFront',
    ...(camera?.rot ? { cameraRot: camera.rot } : {}),
    ...(camera?.fov ? { cameraFov: camera.fov } : {}),
    lightRig: light?.rig ?? 'threePt',
    lightDir: light?.dir ?? 't',
    ...(light?.rot ? { lightRot: light.rot } : {}),
    ...(material ? { material } : {}),
    ...(bevel ? { bevelTop: bevelOf(bevel) } : {}),
    ...(bevelBottom ? { bevelBottom: bevelOf(bevelBottom) } : {}),
  }
  const base = { rings: RINGS, w: SHAPE, h: SHAPE, scene, frontColor: FILL }
  const line = contour ? { wPx: px(contour.w), color: contour.color } : null
  const cut = (b: ReturnType<typeof bevelOf>) => ({
    wPx: px(b.wEmu),
    hPx: px(b.hEmu),
    preset: b.preset,
  })
  if (scene.cameraPreset === 'orthographicFront') {
    const faces = scene.bevelTop
      ? buildBevelFaces({ ...base, bevelPx: px(scene.bevelTop.wEmu) })?.faces
      : undefined
    return [...(line ? [contourUnderlay(OUTLINE, line)] : []), ...(faces ?? flat)]
  }
  return (
    buildExtrusion({
      ...base,
      depthPx: px(fx.extrusion ?? 0),
      zPx: 0,
      sideColor: FILL,
      ...(scene.bevelTop ? { bevel: cut(scene.bevelTop) } : {}),
      ...(scene.bevelBottom ? { bevelBottom: cut(scene.bevelBottom) } : {}),
      ...(line ? { contour: line } : {}),
    })?.faces ?? flat
  )
}

/** Half the side of the square about the shape's middle that holds every face */
const reach = (faces: ExtrusionFaceRender[]) =>
  Math.max(
    ...faces.flatMap((f) =>
      (f.path.match(/-?\d+(\.\d+)?/g) ?? []).map((n) => Math.abs(Number(n) - SHAPE / 2)),
    ),
  )

/** the point of the shape a shadow is scaled and leaned from */
const anchor = (algn = 'b'): [number, number] =>
  algn === 'ctr'
    ? [SHAPE / 2, SHAPE / 2]
    : [
        algn.includes('l') ? 0 : algn.includes('r') ? SHAPE : SHAPE / 2,
        algn.includes('t') ? 0 : algn.includes('b') ? SHAPE : SHAPE / 2,
      ]

/** A shape with the effect a pick writes, drawn from the values it writes */
export function EffectPreview({
  effects,
  side,
  scale,
}: {
  effects: EffectPick
  side: number
  scale: number
}) {
  const id = useId().replace(/[^a-zA-Z0-9]/g, '')
  const px = (emu: number) => (emu / 9525) * scale
  const faces = facesOf(effects, px)
  const half = Math.max(side / 2, reach(faces) + 3)
  const from = SHAPE / 2 - half
  const shadow = effects.shadow
  let cast = null
  if (shadow) {
    const dist = Math.min(px(shadow.dist), FAR)
    const angle = (shadow.dirDeg * Math.PI) / 180
    const dx = dist * Math.cos(angle)
    const dy = dist * Math.sin(angle)
    const [ax, ay] = anchor(shadow.algn)
    const lean = Math.tan(((shadow.kxDeg ?? 0) * Math.PI) / 180)
    cast = (
      <g filter={`url(#${id}b)`}>
        <path
          fillRule="evenodd"
          fill={shadow.color}
          // an inner shadow is cast by everything round the shape
          d={shadow.inner ? `M -99 -99 H 199 V 199 H -99 Z ${OUTLINE}` : OUTLINE}
          transform={
            shadow.inner
              ? `translate(${dx} ${dy})`
              : `translate(${dx + ax} ${dy + ay}) matrix(${shadow.sx ?? 1} 0 ${lean} ${shadow.sy ?? 1} 0 0) translate(${-ax} ${-ay})`
          }
        />
      </g>
    )
  }
  return (
    <svg width={side} height={side} viewBox={`${from} ${from} ${2 * half} ${2 * half}`} aria-hidden>
      {shadow && (
        <defs>
          <filter
            id={`${id}b`}
            filterUnits="userSpaceOnUse"
            x="-100"
            y="-100"
            width="300"
            height="300"
          >
            <feGaussianBlur stdDeviation={shadowSigma(px(shadow.blurRad))} />
          </filter>
          <clipPath id={`${id}c`}>
            <path d={OUTLINE} />
          </clipPath>
        </defs>
      )}
      <rect x={from} y={from} width={2 * half} height={2 * half} fill={PAPER} />
      {!shadow?.inner && cast}
      {faces.map((f, i) => (
        <path
          key={i}
          d={f.path}
          fillRule="evenodd"
          fill={f.color}
          stroke={f.stroke}
          strokeWidth={f.strokeWidthPx}
        />
      ))}
      {shadow?.inner && <g clipPath={`url(#${id}c)`}>{cast}</g>}
    </svg>
  )
}
