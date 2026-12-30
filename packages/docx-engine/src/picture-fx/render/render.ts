/**
 * Draws a picture with all its formatting, in page orientation, as the format
 * specifies: fill → colour effects → outline → bevel → soft edges → rotation or
 * 3-D projection → shadow, glow, reflection → inner shadow.
 */
import { has3D, toPage3D } from './camera'
import {
  applyBevel,
  applyBlipFx,
  applySoftEdge,
  glowMask,
  innerShadow,
  reflection,
  shadowMask,
  strokeMask,
} from './effects'
import { Img, type Mask, sampleBilinear } from './img'
import { geometry, rasterize } from './raster'
import type { Spec } from './spec'

export interface RenderResult {
  img: Img
  /** top-left of img relative to the shape centre (px, page space) */
  offX: number
  offY: number
  /** px per EMU */
  scale: number
}

export function renderPicture(s: Spec, pxPerEmu: number): RenderResult {
  const k = pxPerEmu
  const W = Math.max(1, s.extW * k)
  const H = Math.max(1, s.extH * k)
  let lineW = 0
  if (s.line) lineW = s.line.w > 0 ? Math.max(s.line.w * k, 0.75 * 12700 * k) : 0.75 * 12700 * k
  const pad = Math.ceil(lineW / 2 + 2)
  const lw = Math.ceil(W + 2 * pad)
  const lh = Math.ceil(H + 2 * pad)

  // 1. picture fill in local (unrotated) space
  const fill = pictureFill(s, W, H, pad, lw, lh)
  const outline = geometry(s.geom, pad, pad, W, H, s.adj)
  const cov = rasterize(outline, lw, lh)
  fill.mulMask(cov)

  // 2. colour effects
  for (const e of s.blipFx) applyBlipFx(fill, e)

  // 3. outline
  const shape = fill
  if (s.line && s.line.color.a > 0) {
    const lm = strokeMask(s, cov, pad, W, H, lineW, lw, lh, outline)
    const c = s.line.color
    shape.fillMask(lm, c.r, c.g, c.b, c.a)
  }

  // 4. bevel, 5. soft edges
  if (s.bevelT) applyBevel(shape, s, k)
  if (s.softEdge > 0) applySoftEdge(shape, s.softEdge * k)

  // 6. to page space
  const extra = effectPad(s, k)
  let page: Img
  let cx: number
  let cy: number
  let hole: Mask | null = null
  if (has3D(s)) {
    const r = toPage3D(shape, s, W, H, pad, extra, k)
    ;({ page, cx, cy, hole } = r)
  } else {
    ;({ page, cx, cy } = toPage(shape, s, W, H, pad, extra))
  }

  // 7. effects behind and around the shape
  const out = new Img(page.w, page.h)
  const alpha = page.alpha()
  if (s.outer && s.outer.color.a > 0) {
    const sh = shadowMask(alpha, s.outer, s, k)
    if (hole) for (let i = 0; i < hole.v.length; i++) sh.v[i]! *= 1 - hole.v[i]!
    const c = s.outer.color
    out.fillMask(sh, c.r, c.g, c.b, c.a)
  }
  if (s.glow && s.glow.color.a > 0) {
    const c = s.glow.color
    out.fillMask(glowMask(alpha, s.glow.rad * k), c.r, c.g, c.b, c.a)
  }
  if (s.refl) out.over(reflection(page, s.refl, k), 0, 0)
  out.over(page, 0, 0)
  if (s.inner && s.inner.color.a > 0) {
    const c = s.inner.color
    out.fillMask(innerShadow(alpha, s.inner, k), c.r, c.g, c.b, c.a)
  }

  // 8. trim
  const [x0, y0, x1, y1] = opaqueBounds(out)
  return { img: out.crop(x0, y0, x1 - x0, y1 - y0), offX: x0 - cx, offY: y0 - cy, scale: k }
}

/** the cropped / stretched picture on a local canvas, box at (pad, pad) size W × H */
function pictureFill(s: Spec, W: number, H: number, pad: number, lw: number, lh: number): Img {
  const src = s.src
  let vx = s.cropL * src.w
  let vy = s.cropT * src.h
  let vw = src.w * (1 - s.cropL - s.cropR)
  let vh = src.h * (1 - s.cropT - s.cropB)
  if (vw <= 0 || vh <= 0) [vx, vy, vw, vh] = [0, 0, src.w, src.h]
  const scx = vw / W
  const scy = vh / H
  const img = src.resize(vx - pad * scx, vy - pad * scy, lw * scx, lh * scy, lw, lh)
  return s.flipH || s.flipV ? flip(img, s.flipH, s.flipV) : img
}

function flip(im: Img, fh: boolean, fv: boolean): Img {
  const out = new Img(im.w, im.h)
  for (let y = 0; y < im.h; y++) {
    const sy = fv ? im.h - 1 - y : y
    for (let x = 0; x < im.w; x++) {
      const sx = fh ? im.w - 1 - x : x
      const si = (sy * im.w + sx) * 4
      out.pix.set(im.pix.subarray(si, si + 4), (y * im.w + x) * 4)
    }
  }
  return out
}

/** room effects need around the rotated bounding box (px) */
function effectPad(s: Spec, k: number): number {
  let p = 4
  const ext = Math.max(s.extW, s.extH) * k
  if (s.outer) {
    const sc = Math.max(Math.abs(s.outer.sx), Math.abs(s.outer.sy)) / 100000 || 1
    p = Math.max(
      p,
      s.outer.dist * k +
        s.outer.blur * k * 1.6 +
        ext * Math.max(0, sc - 1) +
        Math.abs(Math.tan(((s.outer.kx / 60000) * Math.PI) / 180)) * ext +
        8,
    )
  }
  if (s.glow) p = Math.max(p, s.glow.rad * k * 1.8 + 8)
  if (s.refl)
    p = Math.max(
      p,
      ext * Math.max(1, s.refl.endPos / 100000) + s.refl.dist * k + s.refl.blur * k * 2 + 8,
    )
  return Math.ceil(p)
}

/** rotates the local canvas onto a padded page canvas */
function toPage(
  local: Img,
  s: Spec,
  W: number,
  H: number,
  pad: number,
  extra: number,
): { page: Img; cx: number; cy: number } {
  let rot = s.rot % 360
  if (rot < 0) rot += 360
  if (rot === 0) {
    const out = new Img(local.w + 2 * extra, local.h + 2 * extra)
    out.over(local, extra, extra)
    return { page: out, cx: pad + W / 2 + extra, cy: pad + H / 2 + extra }
  }
  const th = (rot * Math.PI) / 180
  const cs = Math.cos(th)
  const sn = Math.sin(th)
  const hw = local.w / 2
  const hh = local.h / 2
  const bw = Math.abs(hw * cs) + Math.abs(hh * sn)
  const bh = Math.abs(hw * sn) + Math.abs(hh * cs)
  const ow = Math.ceil(2 * bw + 2 * extra)
  const oh = Math.ceil(2 * bh + 2 * extra)
  const out = new Img(ow, oh)
  const ocx = ow / 2
  const ocy = oh / 2
  const px = new Float32Array(4)
  for (let y = 0; y < oh; y++) {
    for (let x = 0; x < ow; x++) {
      const dx = x + 0.5 - ocx
      const dy = y + 0.5 - ocy
      sampleBilinear(local, dx * cs + dy * sn + hw - 0.5, -dx * sn + dy * cs + hh - 0.5, px)
      out.pix.set(px, (y * ow + x) * 4)
    }
  }
  return { page: out, cx: ocx, cy: ocy }
}

function opaqueBounds(im: Img): [number, number, number, number] {
  let x0 = im.w
  let y0 = im.h
  let x1 = 0
  let y1 = 0
  for (let y = 0; y < im.h; y++) {
    for (let x = 0; x < im.w; x++) {
      if (im.pix[(y * im.w + x) * 4 + 3]! > 1 / 1024) {
        if (x < x0) x0 = x
        if (x + 1 > x1) x1 = x + 1
        if (y < y0) y0 = y
        if (y + 1 > y1) y1 = y + 1
      }
    }
  }
  return x1 <= x0 || y1 <= y0 ? [0, 0, 1, 1] : [x0, y0, x1, y1]
}
