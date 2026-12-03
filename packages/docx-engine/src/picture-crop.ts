/** the part of a picture its file cuts away on each side, as shares of its width / height (negative: space added) */
export interface PictureCrop {
  l: number
  t: number
  r: number
  b: number
}

const SIDES = ['l', 't', 'r', 'b'] as const
const VML_SIDES = { l: 'cropleft', t: 'croptop', r: 'cropright', b: 'cropbottom' } as const

function attrOf(tag: string, name: string): string | undefined {
  return new RegExp(`\\s${name}\\s*=\\s*["']([^"']*)["']`).exec(tag)?.[1]
}

/** a:srcRect side: 1000ths of a percent, or a percentage */
function drawingShare(value: string | undefined): number {
  const m = /^(-?\d*\.?\d+)(%?)$/.exec(value?.trim() ?? '')
  return m ? Number(m[1]) / (m[2] ? 100 : 100000) : 0
}

/** v:imagedata side: a fraction, 65536ths (`f`), or a percentage */
function vmlShare(value: string | undefined): number {
  const m = /^(-?\d*\.?\d+)([f%]?)$/.exec(value?.trim() ?? '')
  return m ? Number(m[1]) / (m[2] === 'f' ? 65536 : m[2] === '%' ? 100 : 1) : 0
}

/**
 * The crop a single-picture drawing (`w:drawing`, `w:pict` or `w:object`
 * fragment) gives its picture: `a:srcRect`, or the crop attributes of
 * `v:imagedata`. Null when there is none, or the fragment is a group or
 * canvas, whose pictures each carry their own.
 */
export function pictureCropOf(xml: string): PictureCrop | null {
  if (!xml || /<(?:wpg:wgp|wpc:wpc|v:group)[\s/>]/.test(xml)) return null
  const crop: PictureCrop = { l: 0, t: 0, r: 0, b: 0 }
  const blip = xml.indexOf('<a:blip')
  if (blip >= 0) {
    const rect = /<a:srcRect\b[^>]*>/.exec(xml.slice(blip))?.[0]
    if (!rect) return null
    for (const side of SIDES) crop[side] = drawingShare(attrOf(rect, side))
  } else {
    const data = /<v:imagedata\b[^>]*>/.exec(xml)?.[0]
    if (!data) return null
    for (const side of SIDES) crop[side] = vmlShare(attrOf(data, VML_SIDES[side]))
  }
  return SIDES.some((side) => crop[side] !== 0) ? crop : null
}
