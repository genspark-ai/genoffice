/**
 * Puts the picked paper theme on the document root, and for a user theme
 * (genspark-ai/genoffice#3170) its CSS in a <style> after the app's own sheets,
 * rebuilt and confined to the document canvas (buildUserThemeCss).
 */
import { isUserMarkdownTheme, type MarkdownTheme } from '../shared/markdown-theme'
import { buildUserThemeCss } from './user-theme-css'

const STYLE_ID = 'md-user-theme'

/** the newest request; a slower read for an earlier pick is dropped */
let applyToken = 0

export function setMarkdownThemeAttribute(theme: MarkdownTheme): void {
  // a picked paper theme overrides the light/dark document theme for the paper
  if (theme === 'default') document.documentElement.removeAttribute('data-markdown-theme')
  else document.documentElement.setAttribute('data-markdown-theme', theme)
}

/**
 * Apply `theme`: the root attribute, and a user theme's stylesheet (read anew,
 * so an edited file shows). Resolves false when a user theme's file could not
 * be read; the caller falls back to the default paper.
 */
export async function applyMarkdownTheme(theme: MarkdownTheme): Promise<boolean> {
  const token = ++applyToken
  setMarkdownThemeAttribute(theme)
  if (!isUserMarkdownTheme(theme)) {
    document.getElementById(STYLE_ID)?.remove()
    return true
  }
  const css = (await window.markdownApi.readUserTheme?.(theme).catch(() => null)) ?? null
  if (token !== applyToken) return true
  if (css === null) {
    document.getElementById(STYLE_ID)?.remove()
    return false
  }
  const style =
    (document.getElementById(STYLE_ID) as HTMLStyleElement | null) ??
    document.createElement('style')
  style.id = STYLE_ID
  style.textContent = buildUserThemeCss(theme, css)
  // last in <head>: after the app's sheets and the built-in themes
  document.head.appendChild(style)
  return true
}
