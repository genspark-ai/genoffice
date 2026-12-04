/// Table Design ▸ Borders: the pens Word offers — line styles, weights, its
/// theme borders — and the line sample its pickers draw them with.
import type { CellBorder, ThemeColors } from '@genoffice/docx-engine'
import type { StringKey } from '../i18n/locale'

/** a line sample for the pen pickers */
export function LineSample({ pen, width = 64 }: { pen: CellBorder; width?: number }) {
  const px = Math.max(1, Math.min(6, ((pen.szEighths ?? 4) / 8) * 1.333))
  const dash =
    pen.style === 'dotted'
      ? `${px} ${px * 1.5}`
      : pen.style === 'dashed'
        ? `${px * 4} ${px * 2}`
        : pen.style === 'dotDash'
          ? `${px * 4} ${px * 1.5} ${px} ${px * 1.5}`
          : pen.style === 'dotDotDash'
            ? `${px * 4} ${px * 1.5} ${px} ${px * 1.5} ${px} ${px * 1.5}`
            : undefined
  const color = 'currentColor'
  const y = 6
  return (
    <svg className="tbl-line-sample" width={width} height={12} aria-hidden="true">
      {pen.style === 'double' ? (
        <>
          <line x1={0} x2={width} y1={y - 2} y2={y - 2} stroke={color} strokeWidth={1} />
          <line x1={0} x2={width} y1={y + 2} y2={y + 2} stroke={color} strokeWidth={1} />
        </>
      ) : pen.style === 'triple' ? (
        <>
          <line x1={0} x2={width} y1={y - 3} y2={y - 3} stroke={color} strokeWidth={1} />
          <line x1={0} x2={width} y1={y} y2={y} stroke={color} strokeWidth={1} />
          <line x1={0} x2={width} y1={y + 3} y2={y + 3} stroke={color} strokeWidth={1} />
        </>
      ) : (
        <line
          x1={0}
          x2={width}
          y1={y}
          y2={y}
          stroke={color}
          strokeWidth={pen.style === 'thick' ? Math.max(px, 2) : px}
          strokeDasharray={dash}
        />
      )}
    </svg>
  )
}

/** Word's pen weights, in eighths of a point, with the labels its picker shows */
export const PEN_WEIGHTS: ReadonlyArray<[number, string]> = [
  [2, '¼'],
  [4, '½'],
  [6, '¾'],
  [8, '1'],
  [12, '1½'],
  [18, '2¼'],
  [24, '3'],
  [36, '4½'],
  [48, '6'],
]

export const PEN_STYLES = [
  'single',
  'dotted',
  'dashed',
  'dotDash',
  'dotDotDash',
  'double',
  'triple',
  'thick',
] as const

/** each line style's name, for the pickers' labels */
export const PEN_STYLE_LABELS: Record<(typeof PEN_STYLES)[number], StringKey> = {
  single: 'ribbonPenSingle',
  dotted: 'ribbonPenDotted',
  dashed: 'ribbonPenDashed',
  dotDash: 'ribbonPenDotDash',
  dotDotDash: 'ribbonPenDotDotDash',
  double: 'ribbonPenDouble',
  triple: 'ribbonPenTriple',
  thick: 'ribbonPenThick',
}

/** a line style's name key; an unknown one (from a file) reads as a single line */
export function penStyleLabel(style: string): StringKey {
  return PEN_STYLE_LABELS[style as (typeof PEN_STYLES)[number]] ?? 'ribbonPenSingle'
}

/** Office theme accents for Border Styles when the document has no theme */
const OFFICE_ACCENTS = ['156082', 'E97132', '196B24', '0F9ED5', 'A02B93', '4EA72E']

/** Border Styles ▾: Word's theme borders, three pens in black and each accent */
export function themeBorderPens(themeColors: ThemeColors | null): CellBorder[][] {
  const accents = [1, 2, 3, 4, 5, 6].map(
    (n, i) => themeColors?.[`accent${n}` as keyof ThemeColors] ?? OFFICE_ACCENTS[i],
  )
  const colors = ['000000', ...accents]
  return [
    colors.map((color) => ({ style: 'single', szEighths: 4, color })),
    colors.map((color) => ({ style: 'single', szEighths: 12, color })),
    colors.map((color) => ({ style: 'double', szEighths: 4, color })),
  ]
}
