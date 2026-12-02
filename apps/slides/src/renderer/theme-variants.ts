/**
 * Design > Variants: the deck's theme with another colour scheme, layouts and
 * fonts as they are. Colour schemes are document data — fixed tables, never
 * chrome tokens.
 */
import { THEME_PRESETS } from './themes'

export interface ThemeScheme {
  name: string
  /** dk1/lt1/dk2/lt2/accent1..6/hlink/folHlink -> RRGGBB */
  colors: Record<string, string>
}

export const SCHEME_SLOTS = [
  'dk1',
  'lt1',
  'dk2',
  'lt2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
] as const

const ACCENTS = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'] as const

const scheme = (
  name: string,
  dk1: string,
  lt1: string,
  dk2: string,
  lt2: string,
  accents: readonly [string, string, string, string, string, string],
  hlink: string,
  folHlink: string,
): ThemeScheme => ({
  name,
  colors: {
    dk1,
    lt1,
    dk2,
    lt2,
    accent1: accents[0],
    accent2: accents[1],
    accent3: accents[2],
    accent4: accents[3],
    accent5: accents[4],
    accent6: accents[5],
    hlink,
    folHlink,
  },
})

/** Office's own colour schemes, offered for a deck whose theme is not one of the built-in ones */
export const OFFICE_SCHEMES: readonly ThemeScheme[] = [
  scheme(
    'Office',
    '000000',
    'FFFFFF',
    '44546A',
    'E7E6E6',
    ['4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47'],
    '0563C1',
    '954F72',
  ),
  scheme(
    'Office 2007-2010',
    '000000',
    'FFFFFF',
    '1F497D',
    'EEECE1',
    ['4F81BD', 'C0504D', '9BBB59', '8064A2', '4BACC6', 'F79646'],
    '0000FF',
    '800080',
  ),
  scheme(
    'Grayscale',
    '000000',
    'FFFFFF',
    '000000',
    'F8F8F8',
    ['DDDDDD', 'B2B2B2', '969696', '808080', '5F5F5F', '4D4D4D'],
    '5F5F5F',
    '919191',
  ),
]

const rotated = (base: ThemeScheme, by: number, name: string): ThemeScheme => ({
  name,
  colors: {
    ...base.colors,
    ...Object.fromEntries(ACCENTS.map((k, i) => [k, base.colors[ACCENTS[(i + by) % 6]!]!])),
  },
})

/**
 * A built-in theme's four variants: its own colours, and the same palette led
 * by its third, its fifth and its fourth accent. The ground (dk/lt) stays, so
 * a slide whose background is an explicit colour keeps its contrast.
 */
const builtinVariants = (base: ThemeScheme): ThemeScheme[] => [
  base,
  rotated(base, 2, `${base.name} 2`),
  rotated(base, 4, `${base.name} 3`),
  rotated(base, 3, `${base.name} 4`),
]

export const BUILTIN_VARIANTS: ReadonlyMap<string, readonly ThemeScheme[]> = new Map(
  THEME_PRESETS.map((tp) => [tp.name, builtinVariants({ name: tp.name, colors: tp.colors })]),
)

export const sameColors = (a: ThemeScheme, b: ThemeScheme): boolean =>
  SCHEME_SLOTS.every((k) => a.colors[k]?.toUpperCase() === b.colors[k]?.toUpperCase())

/** Distinct per offered scheme: a deck's own scheme may share a name with a stock one */
export const schemeKey = (s: ThemeScheme): string =>
  `${s.name}:${SCHEME_SLOTS.map((k) => s.colors[k]?.toUpperCase()).join('')}`

/**
 * The variants offered for a deck's theme. A scheme applied as a variant keeps
 * its family's name with a number, so the family is found again afterwards.
 */
export function variantsFor(current: ThemeScheme | null): readonly ThemeScheme[] {
  if (!current) return []
  const family = current.name.replace(/ [234]$/, '')
  const own = BUILTIN_VARIANTS.get(family)
  if (own?.some((v) => sameColors(v, current))) return own
  return OFFICE_SCHEMES.some((s) => sameColors(s, current))
    ? OFFICE_SCHEMES
    : [current, ...OFFICE_SCHEMES]
}
