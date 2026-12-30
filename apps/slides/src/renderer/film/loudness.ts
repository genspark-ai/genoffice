/**
 * Brings a film's soundtrack to one loudness whatever the script placed: integrated loudness
 * as ITU-R BS.1770 measures it, a gain to the target, and a soft ceiling for the peaks.
 */
export const FILM_AUDIO_RATE = 48000
const TARGET_LUFS = -14.5
const CEILING = 0.84

type Samples = Float32Array<ArrayBuffer>

// K-weighting at 48 kHz: a high shelf, then a high-pass
const STAGES = [
  {
    b: [1.53512485958697, -2.69169618940638, 1.19839281085285],
    a: [-1.69065929318241, 0.73248077421585],
  },
  { b: [1, -2, 1], a: [-1.99004745483398, 0.99007225036621] },
] as const

function weighted(x: Samples): Samples {
  let src = x
  for (const { b, a } of STAGES) {
    const y = new Float32Array(src.length)
    let x1 = 0
    let x2 = 0
    let y1 = 0
    let y2 = 0
    for (let i = 0; i < src.length; i++) {
      const v = b[0] * src[i]! + b[1] * x1 + b[2] * x2 - a[0] * y1 - a[1] * y2
      x2 = x1
      x1 = src[i]!
      y2 = y1
      y1 = v
      y[i] = v
    }
    src = y
  }
  return src
}

const lufs = (power: number): number => -0.691 + 10 * Math.log10(power)
const mean = (a: number[]): number => a.reduce((x, y) => x + y, 0) / a.length

/** Integrated loudness in LUFS; -Infinity for silence. */
export function integratedLoudness(left: Samples, right: Samples): number {
  const l = weighted(left)
  const r = weighted(right)
  const block = Math.round(0.4 * FILM_AUDIO_RATE)
  const hop = Math.round(0.1 * FILM_AUDIO_RATE)
  const powers: number[] = []
  for (let at = 0; at + block <= l.length; at += hop) {
    let s = 0
    for (let i = at; i < at + block; i++) s += l[i]! * l[i]! + r[i]! * r[i]!
    powers.push(s / block)
  }
  const heard = powers.filter((p) => lufs(p) > -70)
  if (!heard.length) return -Infinity
  const gate = lufs(mean(heard)) - 10
  const kept = heard.filter((p) => lufs(p) > gate)
  return kept.length ? lufs(mean(kept)) : -Infinity
}

/** Masters in place; false when there is nothing to hear. */
export function masterFilmSound(left: Samples, right: Samples): boolean {
  const knee = CEILING * 0.8
  // the ceiling takes a little loudness back, so the gain is found in a few passes
  for (let pass = 0; pass < 3; pass++) {
    const now = integratedLoudness(left, right)
    if (!Number.isFinite(now)) return false
    const gain = 10 ** ((TARGET_LUFS - now) / 20)
    for (const ch of [left, right])
      for (let i = 0; i < ch.length; i++) {
        const v = ch[i]! * gain
        const m = Math.abs(v)
        ch[i] =
          m <= knee
            ? v
            : Math.sign(v) * (knee + (CEILING - knee) * Math.tanh((m - knee) / (CEILING - knee)))
      }
  }
  return true
}
