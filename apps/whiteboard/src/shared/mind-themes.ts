import { z } from 'zod'

/**
 * The colour themes of a mind map: its central topic, the colours its main branches take in
 * turn (every topic of a branch its branch's), and its branch lines. Document colours.
 */
export const MAP_THEMES = {
  classic: {
    center: '#253247',
    words: '#ffffff',
    line: '#64748b',
    branch: ['#bfdbfe', '#bbf7d0', '#fef08a', '#fecdd3', '#e9d5ff', '#fed7aa'],
  },
  fresh: {
    center: '#0f766e',
    words: '#ffffff',
    line: '#0f766e',
    branch: ['#ccfbf1', '#d1fae5', '#ecfccb', '#fef9c3', '#e0f2fe', '#f3e8ff'],
  },
  business: {
    center: '#1e3a8a',
    words: '#ffffff',
    line: '#1e3a8a',
    branch: ['#dbeafe', '#e0e7ff', '#e2e8f0', '#cffafe', '#ede9fe', '#f1f5f9'],
  },
  warm: {
    center: '#9a3412',
    words: '#ffffff',
    line: '#9a3412',
    branch: ['#ffedd5', '#fef3c7', '#fee2e2', '#fce7f3', '#fef9c3', '#fae8ff'],
  },
  vivid: {
    center: '#7c3aed',
    words: '#ffffff',
    line: '#475569',
    branch: ['#93c5fd', '#6ee7b7', '#fcd34d', '#fca5a5', '#d8b4fe', '#fdba74'],
  },
  mono: {
    center: '#111827',
    words: '#ffffff',
    line: '#6b7280',
    branch: ['#f3f4f6', '#e5e7eb'],
  },
} as const
export type MapTheme = keyof typeof MAP_THEMES
export const MAP_THEME_NAMES = Object.keys(MAP_THEMES) as [MapTheme, ...MapTheme[]]

const colour = z.string().regex(/^#[0-9a-f]{6}$/i)
/** Colours of a theme given as they are, not by name: what a map is in, kept to use again. */
export const themeColoursSchema = z.object({
  center: colour,
  words: colour.optional(),
  line: colour,
  branch: z.array(colour).min(1).max(12),
})
export type ThemeColours = z.infer<typeof themeColoursSchema>

const KEPT_THEMES = 'whiteboard.mapThemes'
export const MAX_KEPT_THEMES = 6

/** The themes kept on this computer, newest last. */
export function keptThemes(): ThemeColours[] {
  try {
    const kept = z
      .array(themeColoursSchema)
      .safeParse(JSON.parse(globalThis.localStorage?.getItem(KEPT_THEMES) ?? '[]'))
    return kept.success ? kept.data.slice(-MAX_KEPT_THEMES) : []
  } catch {
    return []
  }
}

export function keepThemes(themes: readonly ThemeColours[]): void {
  globalThis.localStorage?.setItem(KEPT_THEMES, JSON.stringify(themes.slice(-MAX_KEPT_THEMES)))
}
