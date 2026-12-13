/**
 * A user theme's CSS as the editor injects it (genspark-ai/genoffice#3170).
 *
 * The file is parsed by the browser's own CSS parser (a constructed sheet that
 * is never adopted, so it applies nowhere and loads nothing) and rebuilt rule
 * by rule from the parsed sheet, never by wrapping its text, so a stray `}`
 * cannot close the wrapper.
 *
 * - Confinement: every selector is prefixed with
 *   `html[data-markdown-theme='user:…'] .editor-scroll` (a descendant), so a
 *   rule applies only while the theme is picked and its subject is always the
 *   document canvas or inside it (sibling combinators stay inside too); a rule
 *   aimed at the ribbon or the status bar matches nothing. `&`, `:root`,
 *   `html` and `body` mean the canvas itself, where the canvas variables are
 *   read. The prefix also makes a theme's rules outweigh the base paper's and
 *   the built-in themes' (`@scope` would not: its rules keep the specificity
 *   of the bare selector and lose to `html[data-doc-theme='light'] .doc-page`).
 * - No network: a declaration whose value references anything but a `data:`
 *   URL (`url()`, `image-set()`, `src()`) is dropped, `@import`, `@namespace`
 *   and `@page` are dropped, and in `@font-face` only `local()` and `data:`
 *   sources survive.
 * - `@keyframes` are lifted out of the scope and renamed with a per-theme
 *   prefix (the references in `animation` / `animation-name` follow), so a
 *   theme cannot replace the app's own animations.
 */
import type { UserMarkdownTheme } from '../shared/markdown-theme'

/** the element a theme is confined to: the canvas around the page, and the page */
export const USER_THEME_SCOPE = '.editor-scroll'

// CSSRule.type values (the constructors are not all exposed by every DOM)
const STYLE_RULE = 1
const IMPORT_RULE = 3
const MEDIA_RULE = 4
const FONT_FACE_RULE = 5
const KEYFRAMES_RULE = 7
const KEYFRAME_RULE = 8
const SUPPORTS_RULE = 12

/** true when every URL the value references is a `data:` URL */
export function onlyDataUrls(value: string): boolean {
  if (/\b(?:image-set|-webkit-image-set|src|image|cross-fade|element)\s*\(/i.test(value)) {
    return false
  }
  const urls = /url\(\s*(?:"((?:[^"\\]|\\.)*)"|'((?:[^'\\]|\\.)*)'|([^)\s]*))\s*\)/gi
  let match: RegExpExecArray | null
  while ((match = urls.exec(value))) {
    const target = (match[1] ?? match[2] ?? match[3] ?? '').trim()
    if (!/^data:/i.test(target)) return false
  }
  // an unbalanced or escaped `url` the pattern above did not read
  const opened = (value.match(/url\(/gi) ?? []).length
  const read = (value.match(urls) ?? []).length
  return opened === read
}

/** a `@font-face` source list keeping only `local()` and `data:` sources */
export function safeFontSources(src: string): string | null {
  const kept = splitTopLevel(src, ',')
    .map((part) => part.trim())
    .filter((part) => /^local\(/i.test(part) || (/^url\(/i.test(part) && onlyDataUrls(part)))
  return kept.length > 0 ? kept.join(', ') : null
}

/** split on `separator` outside parentheses, brackets and strings */
export function splitTopLevel(text: string, separator: string): string[] {
  const parts: string[] = []
  let depth = 0
  let quote: string | null = null
  let start = 0
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!
    if (quote) {
      if (ch === '\\') i++
      else if (ch === quote) quote = null
      continue
    }
    if (ch === '"' || ch === "'") quote = ch
    else if (ch === '(' || ch === '[') depth++
    else if (ch === ')' || ch === ']') depth = Math.max(0, depth - 1)
    else if (ch === separator && depth === 0) {
      parts.push(text.slice(start, i))
      start = i + 1
    }
  }
  parts.push(text.slice(start))
  return parts
}

const ROOT_NAMES = /^(?:&|:root|html|body|:scope)(?=$|[\s>+~.:#[])/i

/**
 * A top-level selector confined to `scope` (the theme's canvas selector): the
 * document root names become the canvas itself; everything else becomes a
 * descendant of it.
 */
export function scopeSelector(selector: string, scope: string): string {
  return splitTopLevel(selector, ',')
    .map((part) => {
      const trimmed = part.trim()
      // `html body .x`: every leading root name collapses into the canvas
      let rest = trimmed
      let rooted = false
      let spaced = false
      for (;;) {
        const match = ROOT_NAMES.exec(rest)
        if (!match) break
        rooted = true
        const after = rest.slice(match[0].length)
        spaced = /^\s/.test(after)
        rest = after.trimStart()
      }
      if (!rooted) return `${scope} ${trimmed}`
      if (!rest) return scope
      // a sibling of the canvas is app chrome (the source pane, the status bar)
      if (/^[+~]/.test(rest)) return ''
      return spaced || rest.startsWith('>') ? `${scope} ${rest}` : `${scope}${rest}`
    })
    .filter(Boolean)
    .join(', ')
}

interface Ruleish {
  readonly type: number
  readonly cssText: string
  readonly selectorText?: string
  readonly style?: CSSStyleDeclaration
  readonly cssRules?: CSSRuleList
  readonly conditionText?: string
  readonly media?: MediaList
  readonly name?: string
  readonly keyText?: string
}

/** the per-theme keyframes prefix: letters and digits of the theme id */
const keyframesPrefix = (id: UserMarkdownTheme): string =>
  `mdut-${id.slice('user:'.length).replace(/[^a-zA-Z0-9]/g, '_')}-`

function declarations(
  style: CSSStyleDeclaration | undefined,
  renameAnimation: (value: string) => string,
): string {
  if (!style) return ''
  const out: string[] = []
  for (let i = 0; i < style.length; i++) {
    const name = style[i]!
    let value = style.getPropertyValue(name)
    if (!onlyDataUrls(value)) continue
    if (/^(?:animation|animation-name|-webkit-animation|-webkit-animation-name)$/i.test(name)) {
      value = renameAnimation(value)
    }
    const important = style.getPropertyPriority(name) ? ' !important' : ''
    out.push(`${name}: ${value}${important};`)
  }
  return out.join(' ')
}

/**
 * The CSS to inject for user theme `id` whose file reads `css`, or '' when
 * nothing in it survives. `doc` provides the parser (the page's document).
 */
export function buildUserThemeCss(
  id: UserMarkdownTheme,
  css: string,
  doc: Document = document,
): string {
  // a constructed sheet that is never adopted: parsed, applied nowhere, and
  // nothing in it is fetched (replaceSync also drops @import)
  const Sheet = (doc.defaultView ?? globalThis).CSSStyleSheet
  let rules: CSSRuleList | undefined
  try {
    const sheet = new Sheet()
    sheet.replaceSync(css)
    rules = sheet.cssRules
  } catch {
    return ''
  }
  if (!rules) return ''

  const prefix = keyframesPrefix(id)
  const keyframeNames = new Set<string>()
  for (const rule of Array.from(rules) as Ruleish[]) {
    if (rule.type === KEYFRAMES_RULE && rule.name) keyframeNames.add(rule.name)
  }
  const renameAnimation = (value: string): string =>
    splitTopLevel(value, ',')
      .map((one) =>
        one.replace(/(^|\s)(-?[_a-zA-Z][\w-]*)(?=\s|$)/g, (whole, space: string, word: string) =>
          keyframeNames.has(word) ? `${space}${prefix}${word}` : whole,
        ),
      )
      .join(',')

  const scope = `html[data-markdown-theme='${id.replace(/['\\]/g, '')}'] ${USER_THEME_SCOPE}`
  const lifted: string[] = []
  const block = (list: CSSRuleList | undefined, top: boolean): string[] => {
    const out: string[] = []
    for (const rule of Array.from(list ?? []) as Ruleish[]) {
      switch (rule.type) {
        case STYLE_RULE: {
          const selector = top
            ? scopeSelector(rule.selectorText ?? '', scope)
            : (rule.selectorText ?? '')
          if (!selector.trim()) break
          const body = [
            declarations(rule.style, renameAnimation),
            ...block(rule.cssRules, false),
          ].filter(Boolean)
          if (body.length > 0) out.push(`${selector} { ${body.join(' ')} }`)
          break
        }
        case MEDIA_RULE:
        case SUPPORTS_RULE: {
          const condition =
            rule.type === MEDIA_RULE ? (rule.media?.mediaText ?? '') : (rule.conditionText ?? '')
          const inner = block(rule.cssRules, top)
          if (inner.length > 0) {
            out.push(
              `${rule.type === MEDIA_RULE ? '@media' : '@supports'} ${condition} { ${inner.join(' ')} }`,
            )
          }
          break
        }
        case FONT_FACE_RULE: {
          if (!top) break
          const face = rule.style
          const src = face?.getPropertyValue('src') ?? ''
          const safe = src ? safeFontSources(src) : null
          if (!face || !safe) break
          const parts: string[] = []
          for (let i = 0; i < face.length; i++) {
            const name = face[i]!
            if (name === 'src') parts.push(`src: ${safe};`)
            else {
              const value = face.getPropertyValue(name)
              if (onlyDataUrls(value)) parts.push(`${name}: ${value};`)
            }
          }
          lifted.push(`@font-face { ${parts.join(' ')} }`)
          break
        }
        case KEYFRAMES_RULE: {
          if (!top || !rule.name) break
          const frames = (Array.from(rule.cssRules ?? []) as Ruleish[])
            .filter((frame) => frame.type === KEYFRAME_RULE)
            .map((frame) => `${frame.keyText} { ${declarations(frame.style, (v) => v)} }`)
          lifted.push(`@keyframes ${prefix}${rule.name} { ${frames.join(' ')} }`)
          break
        }
        case IMPORT_RULE:
        default:
          // @import, @namespace, @page, @layer and anything newer: dropped
          break
      }
    }
    return out
  }

  // the rules first: walking them fills `lifted`
  const confined = block(rules, true)
  return [...lifted, ...confined].join('\n')
}
