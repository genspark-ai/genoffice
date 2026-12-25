import type { SignatureData } from '../shared/ipc'

export type SealImage = Extract<SignatureData, { kind: 'image' }> & { sealWidthMm: number }

export const SEAL_DEFAULT_WIDTH_MM = 40
export const SEAL_MIN_WIDTH_MM = 5
export const SEAL_MAX_WIDTH_MM = 300

export const isSeal = (sig: SignatureData): sig is SealImage =>
  sig.kind === 'image' && sig.sealWidthMm !== undefined

export const sealWidthPt = (mm: number): number => (mm * 72) / 25.4

/** The typed width as a usable number, or null while it is empty or out of range */
export function parseSealWidthMm(text: string): number | null {
  const mm = Number(text.trim())
  if (text.trim() === '' || !Number.isFinite(mm)) return null
  return mm >= SEAL_MIN_WIDTH_MM && mm <= SEAL_MAX_WIDTH_MM ? mm : null
}

/** Below this a pixel is paper: JPEG noise around a scanned seal must not leave a haze */
const PAPER_ALPHA = 0.06
/** Faint specks under this alpha do not count as part of the seal when cropping */
const INK_ALPHA = 24

export function hasTransparency(rgba: Uint8ClampedArray): boolean {
  for (let i = 3; i < rgba.length; i += 4) if (rgba[i]! < 255) return true
  return false
}

/**
 * Take the white paper out of a scanned seal, in place. Each pixel becomes the color
 * and alpha that give the same pixel back when laid over white, so the seal looks the
 * same on a white page and lets the text under it show through, as ink does.
 */
export function whiteToAlpha(rgba: Uint8ClampedArray): void {
  for (let i = 0; i < rgba.length; i += 4) {
    const r = rgba[i]!
    const g = rgba[i + 1]!
    const b = rgba[i + 2]!
    const paper = Math.min(r, g, b)
    const alpha = 1 - paper / 255
    if (alpha < PAPER_ALPHA) {
      rgba[i + 3] = 0
      continue
    }
    rgba[i] = Math.round((r - paper) / alpha)
    rgba[i + 1] = Math.round((g - paper) / alpha)
    rgba[i + 2] = Math.round((b - paper) / alpha)
    rgba[i + 3] = Math.round(alpha * rgba[i + 3]!)
  }
}

/** Box around the visible pixels [x, y, w, h], so the width set is the seal's own; null when blank */
export function inkBounds(
  rgba: Uint8ClampedArray,
  width: number,
  height: number,
): [number, number, number, number] | null {
  let x1 = width
  let y1 = height
  let x2 = -1
  let y2 = -1
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      if (rgba[(y * width + x) * 4 + 3]! < INK_ALPHA) continue
      if (x < x1) x1 = x
      if (x > x2) x2 = x
      if (y < y1) y1 = y
      if (y > y2) y2 = y
    }
  }
  return x2 < 0 ? null : [x1, y1, x2 - x1 + 1, y2 - y1 + 1]
}

/** A seal to be split across the right edges of these pages (original page indices, in reading order) */
export type PagingSeal = SealImage & { pagingPages: number[] }

export const isPagingSeal = (sig: SignatureData): sig is PagingSeal =>
  isSeal(sig) && 'pagingPages' in sig

/** Most pages one seal is spread over: past this a 40 mm seal leaves under 2 mm a page */
export const PAGING_MAX_PAGES = 20
const PAGING_MIN_STRIP_PX = 4

/**
 * The runs of pages that each carry one whole seal. A long document is cut into
 * runs of near-equal length rather than one full run and a short rest, so the
 * strips of every run stay about as wide. Empty below two pages, and no run is a
 * single page: one page has no edge to share. Empty too for a picture under three
 * pixels wide, which cannot give every page of a run a column.
 */
export function pagingGroups<T>(pages: readonly T[], widthPx: number): T[][] {
  if (pages.length < 2 || widthPx < 3) return []
  const most = Math.max(2, Math.min(PAGING_MAX_PAGES, Math.floor(widthPx / PAGING_MIN_STRIP_PX)))
  // a seal too narrow for three strips over an odd page count: no run is left one page
  const count = Math.min(Math.ceil(pages.length / most), Math.floor(pages.length / 2))
  const out: T[][] = []
  let at = 0
  for (let g = 0; g < count; g++) {
    const size = Math.floor(pages.length / count) + (g < pages.length % count ? 1 : 0)
    out.push(pages.slice(at, at + size))
    at += size
  }
  return out
}

/** Pixel columns [x, width] of the n strips of a seal, left to right: together they are the seal, once */
export function pagingStrips(widthPx: number, n: number): [number, number][] {
  const edge = (i: number) => Math.round((i * widthPx) / n)
  return Array.from({ length: n }, (_, i) => [edge(i), edge(i + 1) - edge(i)])
}

/** Where a strip of the seal lands on its page (view coords, scale=1): at the right
    edge, centred on the height clicked and kept on the page. `k` is the page's
    signPlaceK, the scale the ghost is drawn at. */
export function pagingStripBox(
  seal: { height: number },
  strip: [number, number],
  disp: { width: number; height: number },
  vy: number,
  k: number,
): { left: number; top: number; width: number; height: number } {
  const width = strip[1] * k
  const height = seal.height * k
  const top = Math.min(Math.max(vy - height / 2, 0), Math.max(disp.height - height, 0))
  return { left: disp.width - width, top, width, height }
}

/** Which columns of the seal each page carries */
export function pagingStripByPage(seal: PagingSeal): Map<number, [number, number]> {
  const out = new Map<number, [number, number]>()
  for (const group of pagingGroups(seal.pagingPages, seal.width)) {
    const strips = pagingStrips(seal.width, group.length)
    group.forEach((page, i) => out.set(page, strips[i]!))
  }
  return out
}

/** The given columns of a picture as pictures of their own (base64 PNG), keyed "x:width" */
export async function cutColumns(
  image: string,
  height: number,
  columns: Iterable<[number, number]>,
): Promise<Map<string, string>> {
  const img = new Image()
  img.src = `data:image/png;base64,${image}`
  await img.decode()
  const out = new Map<string, string>()
  for (const [x, w] of columns) {
    const key = `${x}:${w}`
    if (w <= 0 || out.has(key)) continue
    const canvas = document.createElement('canvas')
    canvas.width = w
    canvas.height = height
    canvas.getContext('2d')?.drawImage(img, x, 0, w, height, 0, 0, w, height)
    const png = canvas.toDataURL('image/png').split(',')[1]
    if (png) out.set(key, png)
  }
  return out
}
