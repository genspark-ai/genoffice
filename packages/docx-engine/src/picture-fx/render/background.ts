/**
 * Automatic background removal: pixels outside the marquee are background;
 * inside, colour palettes learnt from the border and the centre decide,
 * refined a few times, keeping the connected foreground.
 */
import { straight } from './artistic'
import { blurMask, clamp, Img, Mask } from './img'

type Col = [number, number, number]

function kmeans(samples: Col[], k: number): Col[] {
  if (!samples.length) return []
  const c: Col[] = []
  for (let i = 0; i < k; i++) c.push([...samples[Math.floor((i * samples.length) / k)]!])
  for (let it = 0; it < 8; it++) {
    const acc: Col[] = Array.from({ length: k }, () => [0, 0, 0])
    const cnt = new Float64Array(k)
    for (const s of samples) {
      let bi = 0
      let bd = Infinity
      for (let j = 0; j < k; j++) {
        const cc = c[j]!
        const d = (s[0] - cc[0]) ** 2 + (s[1] - cc[1]) ** 2 + (s[2] - cc[2]) ** 2
        if (d < bd) {
          bd = d
          bi = j
        }
      }
      for (let q = 0; q < 3; q++) acc[bi]![q]! += s[q]!
      cnt[bi]!++
    }
    for (let j = 0; j < k; j++)
      if (cnt[j]! > 0) for (let q = 0; q < 3; q++) c[j]![q] = acc[j]![q]! / cnt[j]!
  }
  return c
}

function dist(c: Col, pal: Col[]): number {
  let bd = Infinity
  for (const cc of pal) {
    const d = (c[0] - cc[0]) ** 2 + (c[1] - cc[1]) ** 2 + (c[2] - cc[2]) ** 2
    if (d < bd) bd = d
  }
  return Math.sqrt(bd)
}

export function removeBackground(im: Img, num: Record<string, number>): void {
  const { w, h } = im
  let l = Math.trunc(((num.l ?? 0) / 100000) * w)
  let r = Math.trunc(((num.r ?? 100000) / 100000) * w)
  let t = Math.trunc(((num.t ?? 0) / 100000) * h)
  let b = Math.trunc(((num.b ?? 100000) / 100000) * h)
  if (r <= l || b <= t) return
  // default marquee: a margin inside the picture
  if (l === 0 && t === 0 && r === w && b === h) {
    const mx = Math.trunc(w / 14)
    const my = Math.trunc(h / 14)
    ;[l, t, r, b] = [mx, my, w - mx, h - my]
  }
  const [R, G, B] = straight(im)
  const px = (i: number): Col => [R.v[i]!, G.v[i]!, B.v[i]!]
  const inRect = (x: number, y: number) => x >= l && x < r && y >= t && y < b
  const step = Math.max(1, Math.trunc(Math.sqrt((w * h) / 40000)))
  const bgS: Col[] = []
  const fgS: Col[] = []
  for (let y = 0; y < h; y += step) {
    for (let x = 0; x < w; x += step) {
      const i = y * w + x
      if (im.pix[i * 4 + 3]! < 0.5) continue
      if (
        !inRect(x, y) ||
        x < l + (r - l) / 20 ||
        x > r - (r - l) / 20 ||
        y < t + (b - t) / 20 ||
        y > b - (b - t) / 20
      )
        bgS.push(px(i))
      else if (
        x > l + (r - l) / 4 &&
        x < r - (r - l) / 4 &&
        y > t + (b - t) / 4 &&
        y < b - (b - t) / 4
      )
        fgS.push(px(i))
    }
  }
  let bgC = kmeans(bgS, 6)
  let fgC = kmeans(fgS, 6)
  const prob = new Mask(w, h)
  for (let i = 0; i < w * h; i++) {
    if (!inRect(i % w, Math.floor(i / w))) continue
    const c = px(i)
    prob.v[i] = clamp(0.5 + (dist(c, bgC) - dist(c, fgC)) * 4, 0, 1)
  }
  // spatial smoothing and two refinement rounds
  for (let round = 0; round < 2; round++) {
    const sm = blurMask(prob, Math.max(1, Math.min(w, h) / 150))
    const nb: Col[] = []
    const nf: Col[] = []
    for (let y = 0; y < h; y += step) {
      for (let x = 0; x < w; x += step) {
        const i = y * w + x
        if (sm.v[i]! > 0.7) nf.push(px(i))
        else if (sm.v[i]! < 0.3) nb.push(px(i))
      }
    }
    if (nb.length > 20) bgC = kmeans([...nb, ...bgS], 8)
    if (nf.length > 20) fgC = kmeans(nf, 8)
    for (let i = 0; i < w * h; i++) {
      if (!inRect(i % w, Math.floor(i / w))) {
        prob.v[i] = 0
        continue
      }
      const c = px(i)
      const v = clamp(0.5 + (dist(c, bgC) - dist(c, fgC)) * 4, 0, 1)
      prob.v[i] = 0.5 * v + 0.5 * sm.v[i]!
    }
  }
  // keep the largest connected foreground region(s)
  const label = new Int32Array(w * h)
  const sizes: number[] = []
  const stack: number[] = []
  for (let i = 0; i < w * h; i++) {
    if (prob.v[i]! <= 0.5 || label[i]) continue
    const id = sizes.length + 1
    let n = 0
    stack.length = 0
    stack.push(i)
    label[i] = id
    while (stack.length) {
      const j = stack.pop()!
      n++
      const x = j % w
      const y = (j - x) / w
      const visit = (xx: number, yy: number) => {
        if (xx < 0 || yy < 0 || xx >= w || yy >= h) return
        const k = yy * w + xx
        if (prob.v[k]! > 0.5 && !label[k]) {
          label[k] = id
          stack.push(k)
        }
      }
      visit(x + 1, y)
      visit(x - 1, y)
      visit(x, y + 1)
      visit(x, y - 1)
    }
    sizes.push(n)
  }
  const big = sizes.length ? Math.max(...sizes) : 0
  let m = new Mask(w, h)
  for (let i = 0; i < w * h; i++) {
    const id = label[i]!
    if (id && sizes[id - 1]! >= Math.trunc(big / 8)) m.v[i] = 1
  }
  m = blurMask(m, 0.8)
  im.mulMask(m)
}
