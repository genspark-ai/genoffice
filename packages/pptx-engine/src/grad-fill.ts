import { resolveColorNode } from './color'
import type { Theme } from './theme'
import type { Fill } from './types'
import { percentFraction } from './xml-utils'

/** a:gradFill as a fill: its stops, and the line or the path it runs along */
export function gradFillOf(grad: any, theme: Theme | undefined, phClr?: string): Fill | undefined {
  const gsLst = grad['a:gsLst']?.['a:gs']
  const list = gsLst ? (Array.isArray(gsLst) ? gsLst : [gsLst]) : []
  const stops = list
    .map((gs: any) => {
      const pos = percentFraction(gs['@_pos']) ?? 0 // 0..100000 → 0..1
      const color = resolveColorNode(gs, theme, phClr)
      return color ? { pos, color } : null
    })
    .filter((s: any): s is { pos: number; color: string } => !!s)
  if (!stops.length) return undefined
  // Linear gradient angle: <a:lin ang=""> (unit 1/60000 degree). A gradFill with neither
  // a:lin nor a:path renders top→bottom in PowerPoint (tdf104788 measured), not the spec's 0°
  const lin = grad['a:lin']
  const pathType = grad['a:path']?.['@_path']
  // An explicit a:lin without ang keeps the schema default 0; only a fully
  // directionless gradFill gets the measured vertical default
  const angle =
    lin != null ? parseInt(lin['@_ang'], 10) || 0 : grad['a:path'] == null ? 5400000 : undefined
  const scaled = lin != null && (lin['@_scaled'] === '1' || lin['@_scaled'] === 'true')
  const ftr = grad['a:path']?.['a:fillToRect']
  // Omitted fillToRect attributes default to 0 (whole tile rect), not to a centered inset.
  const frac = (v: unknown) => percentFraction(v) ?? 0
  const tr = grad['a:tileRect']
  const tileRect =
    tr != null && typeof tr === 'object'
      ? { l: frac(tr['@_l']), t: frac(tr['@_t']), r: frac(tr['@_r']), b: frac(tr['@_b']) }
      : undefined
  return {
    type: 'gradient',
    stops,
    ...(angle != null ? { angle } : {}),
    ...(scaled ? { scaled: true } : {}),
    ...(pathType === 'circle' || pathType === 'rect' || pathType === 'shape'
      ? { path: pathType }
      : {}),
    ...(ftr
      ? {
          fillTo: {
            l: frac(ftr['@_l']),
            t: frac(ftr['@_t']),
            r: frac(ftr['@_r']),
            b: frac(ftr['@_b']),
          },
        }
      : {}),
    ...(tileRect && (tileRect.l || tileRect.t || tileRect.r || tileRect.b) ? { tileRect } : {}),
  }
}
