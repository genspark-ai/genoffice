/**
 * Colours Sheets hands Univer's canvas renderer, keyed by the canvas theme
 * (CLAUDE.md, theming rule 5). Canvas drawing cannot read the CSS tokens, so
 * each value mirrors a token in packages/ui/src/tokens.css; keep them in step.
 */
export type CanvasTheme = 'light' | 'dark'

export interface SheetsCanvasColors {
  /**
   * Where an authored white surface lands on screen: the formula bar's
   * editor page and white cell fills. Mirrors `--surface`. Univer
   * leaves colours alone in light mode; in dark mode its inversion is
   * compressed onto this tone instead of reaching `#000000` (genoffice#2838).
   */
  readonly surfaceFloor: string
}

export const CANVAS_COLORS: Readonly<Record<CanvasTheme, SheetsCanvasColors>> = {
  light: { surfaceFloor: '#ffffff' },
  dark: { surfaceFloor: '#1e1e1e' },
}
