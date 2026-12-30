import type { StringKey, TFunc } from './i18n/locale'

/** What the colours offered on the board are called. */
const NAMES: Record<string, StringKey> = {
  '#fef08a': 'colorYellow',
  '#fecdd3': 'colorPink',
  '#bfdbfe': 'colorLightBlue',
  '#bbf7d0': 'colorLightGreen',
  '#e9d5ff': 'colorLightPurple',
  '#ffffff': 'colorWhite',
  '#253247': 'colorNavy',
  '#0869d6': 'colorBlue',
  '#ef4444': 'colorRed',
  '#16a34a': 'colorGreen',
  '#f59e0b': 'colorOrange',
  '#7c3aed': 'colorPurple',
  '#db2777': 'colorMagenta',
  '#0891b2': 'colorTeal',
  '#64748b': 'colorGray',
}

/** The colour's name; its value for one the board does not offer. */
export function colorName(t: TFunc, color: string): string {
  const key = NAMES[color.toLowerCase()]
  return key ? t(key) : color
}
