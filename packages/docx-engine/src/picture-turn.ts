/**
 * The room Word keeps for a turned picture. The file gives the size of the
 * picture as it was before the turn; Word swaps its sides for a turn nearer to
 * a quarter (45° up to 135°, and across from there), and wp:effectExtent makes
 * up what is left to the box the turned picture covers. Files Word 2010 and
 * later saved at 30°, 110° and 320° add up to that box. Word 2007 leaves the
 * sides unswapped and puts the whole difference in wp:effectExtent, and so did
 * this app once.
 */

interface TurnedExtent {
  cx: number
  cy: number
  rotDeg: number
}

/** width and height of the upright box a picture covers once turned */
export function turnedBoxOf(w: number, h: number, rotDeg: number): { w: number; h: number } {
  const rot = ((rotDeg % 360) + 360) % 360
  // exact for quarter turns, where the sines are not
  if (rot % 180 === 0) return { w, h }
  if (rot % 90 === 0) return { w: h, h: w }
  const rad = (rot * Math.PI) / 180
  const sin = Math.abs(Math.sin(rad))
  const cos = Math.abs(Math.cos(rad))
  return { w: w * cos + h * sin, h: w * sin + h * cos }
}

/** what wp:effectExtent holds on each side for the turn alone */
export function turnRoomEmu(cx: number, cy: number, rotDeg: number): { x: number; y: number } {
  const half = ((rotDeg % 180) + 180) % 180
  const [w, h] = half >= 45 && half < 135 ? [cy, cx] : [cx, cy]
  const box = turnedBoxOf(cx, cy, rotDeg)
  const side = (whole: number, own: number) => Math.max(0, Math.round((whole - own) / 2))
  return { x: side(box.w, w), y: side(box.h, h) }
}

export function turnedExtentOf(xml: string): TurnedExtent | null {
  const extent = /<wp:extent\b[^>]*>/.exec(xml)?.[0] ?? ''
  const cx = /\bcx="(\d+)"/.exec(extent)
  const cy = /\bcy="(\d+)"/.exec(extent)
  if (!cx || !cy) return null
  const rot = /<pic:spPr[^>]*>[\s\S]*?<a:xfrm[^>]*?\brot="(-?\d+)"/.exec(xml)
  return { cx: Number(cx[1]), cy: Number(cy[1]), rotDeg: rot ? Number(rot[1]) / 60000 : 0 }
}

type Sides = { l: number; t: number; r: number; b: number }

/** wp:effectExtent without the share of the turn: the room of a shadow or a glow (EMU) */
export function effectBeyondTurn(xml: string, { cx, cy, rotDeg }: TurnedExtent): Sides {
  const effect = /<wp:effectExtent\b([^>]*)\/?>/.exec(xml)?.[1] ?? ''
  const side = (name: string) =>
    Math.max(0, parseInt(new RegExp(`\\b${name}="(-?\\d+)"`).exec(effect)?.[1] ?? '', 10) || 0)
  const all: Sides = { l: side('l'), t: side('t'), r: side('r'), b: side('b') }
  if (!rotDeg) return all
  const room = turnRoomEmu(cx, cy, rotDeg)
  const box = turnedBoxOf(cx, cy, rotDeg)
  const less = (a: number, b: number, swapped: number, whole: number): [number, number] => {
    // whole pixels, as Word rounds them
    const unswapped = whole - 2 * EMU_PER_PX
    const turn = whole > swapped && a >= unswapped && b >= unswapped ? whole : swapped
    return [Math.max(0, Math.round(a - turn)), Math.max(0, Math.round(b - turn))]
  }
  const [l, r] = less(all.l, all.r, room.x, (box.w - cx) / 2)
  const [t, b] = less(all.t, all.b, room.y, (box.h - cy) / 2)
  return { l, t, r, b }
}

const EMU_PER_PX = 9525

/** a drawing turned or resized from what `before` was, its wp:effectExtent brought in step */
export function noteTurnRoom(before: string, xml: string): string {
  const was = turnedExtentOf(before)
  const now = turnedExtentOf(xml)
  if (!was || !now) return xml
  const room = turnRoomEmu(now.cx, now.cy, now.rotDeg)
  // what the file keeps for a shadow or a glow stays on top of it
  const more = effectBeyondTurn(before, was)
  const noted =
    `<wp:effectExtent l="${room.x + more.l}" t="${room.y + more.t}" ` +
    `r="${room.x + more.r}" b="${room.y + more.b}"/>`
  return /<wp:effectExtent\b[^>]*\/>/.test(xml)
    ? xml.replace(/<wp:effectExtent\b[^>]*\/>/, noted)
    : xml.replace(/(<wp:extent\b[^>]*\/?>)/, `$1${noted}`)
}
