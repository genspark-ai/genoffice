/**
 * A user theme's CSS as the editor injects it (genspark-ai/genoffice#3170).
 *
 * The file is parsed by the browser's own CSS parser (a constructed sheet that
 * is never adopted, so it applies nowhere and loads nothing) and rebuilt rule
 * by rule from the parsed sheet, never by wrapping its text, so a stray `}`
 * cannot close the wrapper.
 *
 * - Confinement: the rules sit in `@scope (html[data-markdown-theme='user:…']
 *   .editor-scroll)`, so whatever a selector says (nested rules that place `&`
 *   themselves included) its subject is the document canvas or inside it, and
 *   only while the theme is picked; a rule aimed at the ribbon or the status
 *   bar matches nothing. Every top-level selector is also prefixed with
 *   `html[data-markdown-theme='user:…'] :scope`: `&`, `:root`, `html` and
 *   `body` mean the canvas itself, where the canvas variables are read, and
 *   the prefix makes a theme's rules outweigh the base paper's and the
 *   built-in themes' (`@scope` alone adds no specificity and loses to
 *   `html[data-doc-theme='light'] .doc-page`).
 * - No network: a declaration is kept only when its value can be shown to
 *   reference no URL but a `data:` one (see `onlyDataUrls`); `@import`,
 *   `@namespace`, `@page`, `@property` and every other at-rule not named here
 *   are dropped, and in `@font-face` only `local()` and `data:` sources
 *   survive.
 * - A shorthand whose value uses `var()` has no value in the parsed sheet
 *   (its longhands are empty until substitution, and the shorthand itself
 *   reads empty once a later longhand overrides part of it), so the source is
 *   first given a custom property ahead of each such declaration that carries
 *   it as authored (`markAuthored`); the declaration is written from there.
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

const FETCHING =
  /^(?:url|src|image-set|-webkit-image-set|image|cross-fade|-webkit-cross-fade|element|-moz-element)$/
const CLOSER: Record<string, string> = { '(': ')', '[': ']', '{': '}' }

/** the index of the quote closing the string opened at `start`, or -1 for one that does not end on its line */
function stringEnd(text: string, start: number): number {
  for (let i = start + 1; i < text.length; i++) {
    const ch = text[i]!
    if (ch === '\\') i++
    else if (ch === text[start]) return i
    else if (ch === '\n' || ch === '\r' || ch === '\f') return -1
  }
  return -1
}

/**
 * True when `value`, read the way the CSS tokenizer reads it, can be shown to
 * reference no URL but `data:` ones. Refused besides the fetching functions:
 * an escape outside a string (`\75rl(…)` is `url(…)` once the custom property
 * holding it is substituted), a comment or a closing bracket that leaves no
 * space between two tokens (where substituted text would meet its neighbour),
 * `attr()` beyond `attr(name)`, and a string or a block that does not end.
 */
export function onlyDataUrls(value: string): boolean {
  const open: string[] = []
  let word = ''
  let spaced = false
  for (let i = 0; i < value.length; i++) {
    const ch = value[i]!
    if (/\s/.test(ch)) {
      spaced = true
      continue
    }
    const name = word.toLowerCase()
    const named = !spaced
    if (/[\w\-\u0080-\uffff]/.test(ch)) {
      word = spaced ? ch : word + ch
      spaced = false
      continue
    }
    word = ''
    spaced = false
    if (ch === '\\') return false
    if (ch === '"' || ch === "'") {
      i = stringEnd(value, i)
      if (i < 0) return false
    } else if (ch === '/' && value[i + 1] === '*') {
      const end = value.indexOf('*/', i + 2)
      if (end < 0) return false
      const before = value[i - 1]
      const after = value[end + 2]
      if (before && after && !/\s/.test(before) && !/\s/.test(after)) return false
      i = end + 1
    } else if (ch === '(' && FETCHING.test(name)) {
      if (name !== 'url' || !named) return false
      const end = dataUrlEnd(value, i + 1)
      if (end < 0 || !separated(value[end + 1])) return false
      i = end
    } else if (ch === '(' || ch === '[' || ch === '{') {
      if (name === 'attr' && !/^\s*-?[a-z_][\w-]*\s*\)/i.test(value.slice(i + 1))) return false
      open.push(CLOSER[ch]!)
    } else if (ch === ')' || ch === ']' || ch === '}') {
      if (open.pop() !== ch) return false
      if (ch === ')' && !separated(value[i + 1])) return false
    }
  }
  return open.length === 0
}

const separated = (next: string | undefined): boolean =>
  next === undefined || /[\s,;/*)\]}"']/.test(next)

/** the index of the `)` closing a `url(` whose body starts at `start` and is a `data:` URL, else -1 */
function dataUrlEnd(value: string, start: number): number {
  let i = start
  while (/\s/.test(value[i] ?? '')) i++
  let target: string
  if (value[i] === '"' || value[i] === "'") {
    const end = stringEnd(value, i)
    if (end < 0) return -1
    target = value.slice(i + 1, end)
    i = end + 1
    while (/\s/.test(value[i] ?? '')) i++
    if (value[i] !== ')') return -1
  } else {
    const end = value.indexOf(')', i)
    if (end < 0) return -1
    target = value.slice(i, end).trim()
    if (/[\s"'(\\]/.test(target)) return -1
    i = end
  }
  return /^data:/i.test(target.trim()) ? i : -1
}

const AUTHORED = '--mdut-authored-'
const SUBSTITUTED = /(?:^|[^\w-])(?:var|env|attr|if)\(|--[\w-]+\(/i

/**
 * `css` with `--mdut-authored-N: <property> <value>;` ahead of every
 * declaration whose value is substituted at computed-value time. Only a hint:
 * the result still goes through the browser's parser and every check, so a
 * misread here costs a declaration, never confinement.
 */
export function markAuthored(css: string): string {
  let out = ''
  let copied = 0
  let count = 0
  // open brackets: 'd' a block of declarations, 'v' a block inside a value, 'p' the rest
  const open: string[] = []
  let start = 0
  const declaration = (end: number): void => {
    const found = /^(?:\s|\/\*[\s\S]*?\*\/)*(-?[a-zA-Z][\w-]*)\s*:([\s\S]*)$/.exec(
      css.slice(start, end),
    )
    if (!found || !SUBSTITUTED.test(found[2]!)) return
    out += `${css.slice(copied, start)}${AUTHORED}${count++}:${found[1]} ${found[2]!.trim()};`
    copied = start
  }
  for (let i = 0; i < css.length; i++) {
    const ch = css[i]!
    const inBlock = open.at(-1) === 'd'
    if (ch === '\\') i++
    else if (ch === '"' || ch === "'") {
      const end = stringEnd(css, i)
      if (end >= 0) i = end
    } else if (ch === '/' && css[i + 1] === '*') {
      const end = css.indexOf('*/', i + 2)
      i = end < 0 ? css.length : end + 1
    } else if (ch === '(' && /(?:^|[^\w-])url$/i.test(css.slice(Math.max(0, i - 4), i))) {
      // an unquoted URL is one token whatever it holds (`;`, `/*`, quotes)
      const end = /^\s*["']/.test(css.slice(i + 1, i + 64)) ? -1 : css.indexOf(')', i)
      if (end >= 0) i = end
      else open.push('p')
    } else if (ch === '(' || ch === '[') open.push('p')
    else if (ch === ')' || ch === ']') {
      if (open.at(-1) === 'p') open.pop()
    } else if (ch === '{') {
      const top = open.at(-1)
      const custom = /^(?:\s|\/\*[\s\S]*?\*\/)*--[\w-]*\s*:/.test(css.slice(start, i))
      if (top === 'p' || top === 'v' || (inBlock && custom)) {
        open.push('v')
      } else {
        open.push('d')
        start = i + 1
      }
    } else if (ch === ';' && (inBlock || open.length === 0)) {
      if (inBlock) declaration(i)
      start = i + 1
    } else if (ch === '}') {
      // inside `(` or `[` it closes nothing
      if (open.at(-1) === 'v') open.pop()
      else if (open.at(-1) !== 'p') {
        if (open.pop()) declaration(i)
        start = i + 1
      }
    }
  }
  if (open.at(-1) === 'd') declaration(css.length)
  return out + css.slice(copied)
}

/** a `@font-face` source list keeping only `local()` and `data:` sources */
export function safeFontSources(src: string): string | null {
  const kept = splitTopLevel(src, ',')
    .map((part) => part.trim())
    .filter((part) => /^(?:local|url)\(/i.test(part) && onlyDataUrls(part))
  return kept.length > 0 ? kept.join(', ') : null
}

/** split on `separator` outside parentheses, brackets and strings; an escaped character is never a delimiter */
export function splitTopLevel(text: string, separator: string): string[] {
  const parts: string[] = []
  let depth = 0
  let quote: string | null = null
  let start = 0
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]!
    if (ch === '\\') {
      i++
      continue
    }
    if (quote) {
      if (ch === quote) quote = null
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

/** `name` as a CSS identifier (CSS.escape, which not every DOM has) */
const cssIdent = (name: string): string =>
  name.replace(/[^a-zA-Z0-9_\-\u0080-\uffff]/g, (ch) => `\\${ch.codePointAt(0)!.toString(16)} `)

function declarations(
  style: CSSStyleDeclaration | undefined,
  renameAnimation: (value: string) => string,
): string {
  if (!style) return ''
  const listed = new Set(Array.from(style))
  const out: string[] = []
  for (let i = 0; i < style.length; i++) {
    const name = style[i]!
    let property = name
    let value = style.getPropertyValue(name)
    if (name.startsWith(AUTHORED)) {
      const authored = /^([a-zA-Z-]+)\s+([\s\S]+)$/.exec(value.trim())
      // a longhand keeps its own value in the parsed sheet and is written from there
      if (!authored || listed.has(authored[1]!.toLowerCase())) continue
      property = authored[1]!.toLowerCase()
      value = authored[2]!
    } else if (value === '' && !name.startsWith('--')) {
      // a longhand of a shorthand that is written as authored
      continue
    }
    if (!onlyDataUrls(value)) continue
    if (/^(?:animation|animation-name|-webkit-animation|-webkit-animation-name)$/.test(property)) {
      value = renameAnimation(value)
    }
    const important = style.getPropertyPriority(name) ? ' !important' : ''
    // the parsed name of `--\7d` is `--}`, which would close the rule if written as is
    out.push(`${cssIdent(property)}: ${value}${important};`)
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
    sheet.replaceSync(markAuthored(css))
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

  const picked = `html[data-markdown-theme='${id.replace(/['\\]/g, '')}']`
  // inside @scope a selector without `:scope` is taken as a descendant of the
  // scope root, so the prefix names the canvas as `:scope` (same weight as the class)
  const scope = `${picked} :scope`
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
              if (onlyDataUrls(value)) parts.push(`${cssIdent(name)}: ${value};`)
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
          lifted.push(`@keyframes ${cssIdent(prefix + rule.name)} { ${frames.join(' ')} }`)
          break
        }
        case IMPORT_RULE:
          break
        default:
          // declarations after a nested rule, or bare ones in a nested @media, are a rule of their own
          if (!top && rule.style && rule.selectorText === undefined) {
            const bare = declarations(rule.style, renameAnimation)
            if (bare) out.push(bare)
          }
          // @import, @namespace, @page, @layer and anything newer: dropped
          break
      }
    }
    return out
  }

  // the rules first: walking them fills `lifted`
  const confined = block(rules, true)
  const scoped =
    confined.length > 0 ? [`@scope (${picked} ${USER_THEME_SCOPE}) {`, ...confined, '}'] : []
  return [...lifted, ...scoped].join('\n')
}
