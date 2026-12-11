/**
 * Markdown document themes: a paper-scoped palette selected in the markdown
 * app's ribbon (`data-markdown-theme` on the document root; the variable
 * blocks live in renderer/markdown-themes.css, loaded after styles.css so a
 * theme's `.doc-page` scope wins over the light/dark document theme).
 *
 * Licenses of the reference designs each palette is derived from:
 * - notion-light / notion-dark: MIT, github.com/adrian-fuertes/typora-notion-theme
 * - drake-dark: MIT, github.com/liangjingkanji/DrakeTyporaTheme
 * - blubook: Apache-2.0, github.com/FishionYu/typora-blubook-theme
 * - nord: the Nord palette (nordtheme.com) — clean-room reimplementation,
 *   not a port of the GPL typora theme
 * - newsprint: palette values from Typora's official newsprint theme
 *   (github.com/typora/typora-default-themes carries no license file) —
 *   reimplementation, rules written from scratch
 */
export const MARKDOWN_THEME_IDS = [
  'default',
  'notion-light',
  'notion-dark',
  'drake-dark',
  'blubook',
  'nord',
  'newsprint',
] as const

export type BuiltinMarkdownTheme = (typeof MARKDOWN_THEME_IDS)[number]

/**
 * A theme the user added as a CSS file in `<userData>/markdown-themes/`
 * (genspark-ai/genoffice#3170): `user:<file name>.css`.
 */
export type UserMarkdownTheme = `user:${string}`

export type MarkdownTheme = BuiltinMarkdownTheme | UserMarkdownTheme

export const USER_THEME_PREFIX = 'user:'

/** a plain CSS file name: no path, no quotes (the id sits in a CSS attribute selector) */
const USER_THEME_FILE = /^[^/\\:*?"'<>|]{1,120}\.css$/i
const hasControlChar = (text: string): boolean =>
  [...text].some((char) => char.charCodeAt(0) < 0x20 || char.charCodeAt(0) === 0x7f)

/** the CSS file a user theme id names, or null when it is not a valid user theme id */
export function userThemeFile(value: unknown): string | null {
  const id = String(value)
  if (!id.startsWith(USER_THEME_PREFIX)) return null
  const file = id.slice(USER_THEME_PREFIX.length)
  return USER_THEME_FILE.test(file) && !hasControlChar(file) && !file.startsWith('.') ? file : null
}

export const isUserMarkdownTheme = (value: unknown): value is UserMarkdownTheme =>
  userThemeFile(value) !== null

export const userThemeId = (file: string): UserMarkdownTheme => `user:${file}`

export function normalizeMarkdownTheme(value: unknown): MarkdownTheme {
  if ((MARKDOWN_THEME_IDS as readonly string[]).includes(String(value)))
    return String(value) as BuiltinMarkdownTheme
  return isUserMarkdownTheme(value) ? value : 'default'
}

/** a user theme as the theme menu lists it */
export interface UserMarkdownThemeInfo {
  id: UserMarkdownTheme
  name: string
}

/**
 * The menu name of a user theme: a `/* name: … *\/` comment at the top of the
 * file, else the file name without `.css`.
 */
export function userThemeName(file: string, css: string): string {
  const header = /^\s*(?:@charset\s+"[^"]*";\s*)?\/\*\s*name\s*:\s*([^*\n]{1,80}?)\s*\*\//i.exec(
    css,
  )
  const named = header?.[1]?.trim()
  return named || file.replace(/\.css$/i, '')
}

/**
 * A user theme's CSS as the editor injects it. The file is nested inside
 * `html[data-markdown-theme='user:…']`, so it applies only while the theme is
 * picked and its rules weigh the same as the built-in themes' (a `.doc-page`
 * rule becomes `html[data-markdown-theme='user:…'] .doc-page`, which wins over
 * the base paper because it comes later); `&` is the html element, where the
 * canvas variables live. `@font-face` and `@keyframes` cannot be nested and
 * are lifted out; `@import` and `@charset` are dropped (a theme is one
 * self-contained file).
 */
export function scopeUserThemeCss(id: UserMarkdownTheme, css: string): string {
  const lifted: string[] = []
  const body = css
    .replace(/@charset\s+"[^"]*"\s*;/gi, '')
    .replace(/@import\s+[^;]*;/gi, '')
    .replace(/@font-face\s*\{[^{}]*\}/gi, (rule) => {
      lifted.push(rule)
      return ''
    })
    // one level of inner blocks: `@keyframes x { 0% { … } 100% { … } }`
    .replace(/@keyframes\s+[\w-]+\s*\{(?:[^{}]*\{[^{}]*\})*[^{}]*\}/gi, (rule) => {
      lifted.push(rule)
      return ''
    })
  return [...lifted, `html[data-markdown-theme='${id}'] {`, body.trim(), '}'].join('\n')
}
