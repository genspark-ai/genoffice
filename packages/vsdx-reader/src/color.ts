// Visio's built-in palette, used when document.xml carries no Colors table.
const DEFAULT_PALETTE = [
  '#000000',
  '#ffffff',
  '#ff0000',
  '#00ff00',
  '#0000ff',
  '#ffff00',
  '#ff00ff',
  '#00ffff',
  '#800000',
  '#008000',
  '#000080',
  '#808000',
  '#800080',
  '#008080',
  '#c0c0c0',
  '#e6e6e6',
  '#cdcdcd',
  '#b3b3b3',
  '#9a9a9a',
  '#808080',
  '#666666',
  '#4d4d4d',
  '#333333',
  '#1a1a1a',
]

const hex2 = (n: number): string =>
  Math.max(0, Math.min(255, Math.round(n)))
    .toString(16)
    .padStart(2, '0')

const rgb = (r: number, g: number, b: number): string => `#${hex2(r)}${hex2(g)}${hex2(b)}`

function hslToRgb(h: number, s: number, l: number): string {
  const hue = (((h / 255) * 360) % 360) / 60
  const sat = Math.min(1, s / 255)
  const lum = Math.min(1, l / 255)
  const chroma = (1 - Math.abs(2 * lum - 1)) * sat
  const x = chroma * (1 - Math.abs((hue % 2) - 1))
  const m = lum - chroma / 2
  const [r, g, b] =
    hue < 1
      ? [chroma, x, 0]
      : hue < 2
        ? [x, chroma, 0]
        : hue < 3
          ? [0, chroma, x]
          : hue < 4
            ? [0, x, chroma]
            : hue < 5
              ? [x, 0, chroma]
              : [chroma, 0, x]
  return rgb((r + m) * 255, (g + m) * 255, (b + m) * 255)
}

export type ParsedColor = { hex: string } | 'themed' | null

export function parseColor(raw: string | undefined, palette: Map<number, string>): ParsedColor {
  if (raw === undefined) return null
  const value = raw.trim()
  if (/^#[0-9a-fA-F]{6}$/.test(value)) return { hex: value.toLowerCase() }
  if (/^themed$/i.test(value)) return 'themed'
  const fn = /^(RGB|HSL)\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})\s*\)$/i.exec(value)
  if (fn) {
    const [a, b, c] = [Number(fn[2]), Number(fn[3]), Number(fn[4])]
    return { hex: fn[1].toUpperCase() === 'RGB' ? rgb(a, b, c) : hslToRgb(a, b, c) }
  }
  if (/^\d{1,4}$/.test(value)) {
    const index = Number(value)
    const hex = palette.get(index) ?? DEFAULT_PALETTE[index]
    return hex ? { hex } : null
  }
  return null
}

export function normalizeHex(raw: string | undefined): string | null {
  const match = /^#?([0-9a-fA-F]{6})$/.exec((raw ?? '').trim())
  return match ? `#${match[1].toLowerCase()}` : null
}
