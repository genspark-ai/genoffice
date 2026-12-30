import { nativeTheme, type WebContentsView } from 'electron'

/// What a window or view shows until its page has painted. Must equal
/// `--surface` in packages/ui/src/tokens.css (light and dark) so the handoff
/// to the page is invisible.
export const THEME_SURFACE_LIGHT = '#ffffff'
export const THEME_SURFACE_DARK = '#1e1e1e'

export function themeSurface(dark: boolean): string {
  return dark ? THEME_SURFACE_DARK : THEME_SURFACE_LIGHT
}

/** A view is white until its page paints; show the theme's surface instead, on every load. */
export function paintThemeSurfaceWhileLoading(view: WebContentsView): void {
  const paint = (): void => view.setBackgroundColor(themeSurface(nativeTheme.shouldUseDarkColors))
  paint()
  view.webContents.on('did-start-loading', paint)
}
