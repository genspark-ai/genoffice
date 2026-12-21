// genspark-ai/genoffice#3170 review: a user theme is confined to the document
// canvas and cannot make network requests
import { describe, expect, it } from 'vitest'

import {
  buildUserThemeCss,
  markAuthored,
  onlyDataUrls,
  safeFontSources,
  scopeSelector,
  splitTopLevel,
} from '../src/renderer/user-theme-css'

const ID = 'user:brief.css' as const
const CANVAS = "html[data-markdown-theme='user:brief.css'] .editor-scroll"
const ROOT = "html[data-markdown-theme='user:brief.css'] :scope"

describe('onlyDataUrls', () => {
  it('accepts values without URLs and with data: URLs only', () => {
    expect(onlyDataUrls('#111')).toBe(true)
    expect(onlyDataUrls('url("data:image/png;base64,AAAA") no-repeat')).toBe(true)
    expect(onlyDataUrls("url('data:image/svg+xml,<svg/>')")).toBe(true)
  })

  it('rejects remote, md-remote:, file: and relative URLs, and image-set()/src()', () => {
    expect(onlyDataUrls('url("md-remote:///https%3A%2F%2Fevil.example%2Fx")')).toBe(false)
    expect(onlyDataUrls('url(file:///etc/hosts)')).toBe(false)
    expect(onlyDataUrls('url("https://evil.example/x.png")')).toBe(false)
    expect(onlyDataUrls('url(x.png)')).toBe(false)
    expect(onlyDataUrls('url("data:,a") , url("https://evil.example/y")')).toBe(false)
    expect(onlyDataUrls('image-set("https://evil.example/a.png" 1x)')).toBe(false)
    expect(onlyDataUrls('src("https://evil.example/a.png")')).toBe(false)
    expect(onlyDataUrls('URL( "https://evil.example/x" )')).toBe(false)
  })
})

describe('onlyDataUrls reads a value the way the tokenizer does', () => {
  const E = 'https://evil.example/x'

  it('refuses an escape outside a string, which spells a function name once substituted', () => {
    expect(onlyDataUrls(`\\75rl(${E})`)).toBe(false)
    expect(onlyDataUrls(`\\75 rl(${E})`)).toBe(false)
    expect(onlyDataUrls(`u\\72l(${E})`)).toBe(false)
    expect(onlyDataUrls(`\\000075rl(${E})`)).toBe(false)
    expect(onlyDataUrls(`\\69mage-set("${E}" 1x)`)).toBe(false)
    expect(onlyDataUrls(`-webkit-\\69mage-set("${E}" 1x)`)).toBe(false)
    expect(onlyDataUrls('\\76 ar(--u)')).toBe(false)
    expect(onlyDataUrls('url(da\\74 a:image/png;base64,AAAA)')).toBe(false)
  })

  it('keeps escapes inside strings', () => {
    expect(onlyDataUrls('"\\201C"')).toBe(true)
    expect(onlyDataUrls('"\\201C" "\\201D" "\\2018" "\\2019"')).toBe(true)
    expect(onlyDataUrls("'it\\'s'")).toBe(true)
    expect(onlyDataUrls('"a\\"b" attr(title)')).toBe(true)
    expect(onlyDataUrls('url("data:image/svg+xml,\\3csvg/\\3e")')).toBe(true)
  })

  it('does not take text inside a string for a function', () => {
    expect(onlyDataUrls('"see url(x) and image-set("')).toBe(true)
    expect(onlyDataUrls(`"url(" data:url(${E}) ")"`)).toBe(false)
    expect(onlyDataUrls(`"\\"" url(${E}) "\\""`)).toBe(false)
  })

  it('refuses a comment that leaves no space between two tokens', () => {
    expect(onlyDataUrls(`u/**/rl(${E})`)).toBe(false)
    expect(onlyDataUrls(`image-set/**/("${E}" 1x)`)).toBe(false)
    expect(onlyDataUrls('var(--a)/**/var(--b)')).toBe(false)
    expect(onlyDataUrls('ur/**/var(--b)')).toBe(false)
    expect(onlyDataUrls(`/**/url(${E})`)).toBe(false)
    expect(onlyDataUrls('1px /* gap */ 2px')).toBe(true)
    expect(onlyDataUrls('1px /* never closed')).toBe(false)
  })

  it('refuses the fetching functions in any case and with a space before the bracket', () => {
    expect(onlyDataUrls(`URL(${E})`)).toBe(false)
    expect(onlyDataUrls(`Url("${E}")`)).toBe(false)
    expect(onlyDataUrls(`Image-Set("${E}" 1x)`)).toBe(false)
    expect(onlyDataUrls(`image-set ("${E}" 1x)`)).toBe(false)
    expect(onlyDataUrls(`url (${E})`)).toBe(false)
    expect(onlyDataUrls(`-webkit-image-set("${E}" 1x)`)).toBe(false)
    expect(onlyDataUrls(`cross-fade(url(${E}), red)`)).toBe(false)
    expect(onlyDataUrls(`-webkit-cross-fade(url("data:,a"), url("data:,b"), 50%)`)).toBe(false)
    expect(onlyDataUrls('image-set(var(--s) 1x)')).toBe(false)
    expect(onlyDataUrls('src(var(--s))')).toBe(false)
    expect(onlyDataUrls('url(var(--s))')).toBe(false)
  })

  it('reads a URL in a fallback or a branch', () => {
    expect(onlyDataUrls(`var(--none, url(${E}))`)).toBe(false)
    expect(onlyDataUrls(`var(--a, var(--b, url("${E}")))`)).toBe(false)
    expect(onlyDataUrls(`env(nope, url(${E}))`)).toBe(false)
    expect(onlyDataUrls(`if(style(--q: 1): url(${E}); else: none)`)).toBe(false)
    expect(onlyDataUrls('var(--none, url("data:image/png;base64,AAAA"))')).toBe(true)
    expect(onlyDataUrls('var(--none, rgb(4, 5, 6))')).toBe(true)
  })

  it('refuses a closing bracket that runs into the next token', () => {
    expect(onlyDataUrls('var(--a)var(--b)')).toBe(false)
    expect(onlyDataUrls(`var(--a)l(${E})`)).toBe(false)
    expect(onlyDataUrls('var(--f)(var(--s) 1x)')).toBe(false)
    expect(onlyDataUrls('var(--a)-set("x" 1x)')).toBe(false)
    expect(onlyDataUrls('url("data:,a")var(--b)')).toBe(false)
    expect(onlyDataUrls('var(--a) var(--b)')).toBe(true)
    expect(onlyDataUrls('calc(var(--a)*2)')).toBe(true)
    expect(onlyDataUrls('calc((var(--a) + 1px)/2)')).toBe(true)
    expect(onlyDataUrls('rgb(var(--r),var(--g),var(--b))')).toBe(true)
    expect(onlyDataUrls('1px solid var(--line)')).toBe(true)
    expect(onlyDataUrls('counter(item)"."')).toBe(true)
  })

  it('takes attr() only as attr(name)', () => {
    expect(onlyDataUrls('attr(data-label)')).toBe(true)
    expect(onlyDataUrls('"[" attr( title ) "]"')).toBe(true)
    expect(onlyDataUrls('attr(data-u type(<url>))')).toBe(false)
    expect(onlyDataUrls('attr(data-css type(*))')).toBe(false)
    expect(onlyDataUrls('attr(data-u url)')).toBe(false)
    expect(onlyDataUrls('attr(data-u, "x")')).toBe(false)
  })

  it('refuses a string, a block or a URL that does not end', () => {
    expect(onlyDataUrls('"abc')).toBe(false)
    expect(onlyDataUrls('"abc\n" url(x)')).toBe(false)
    expect(onlyDataUrls('{ ( "abc"')).toBe(false)
    expect(onlyDataUrls('calc(1px))')).toBe(false)
    expect(onlyDataUrls('url(data:image/png;base64,AAAA')).toBe(false)
    expect(onlyDataUrls('url(data:a b)')).toBe(false)
    expect(onlyDataUrls('url("data:,a" x)')).toBe(false)
    expect(onlyDataUrls('url( data:image/png;base64,AAAA )')).toBe(true)
    expect(onlyDataUrls('{a;b}')).toBe(true)
  })

  it('leaves other functions alone, whatever their name ends in', () => {
    expect(onlyDataUrls('curl(1)')).toBe(true)
    expect(onlyDataUrls('rgb(0 0 0 / 50%)')).toBe(true)
    expect(onlyDataUrls('linear-gradient(to right, #fff, #000)')).toBe(true)
    expect(onlyDataUrls('"Songti SC", serif')).toBe(true)
    expect(onlyDataUrls('')).toBe(true)
  })
})

describe('markAuthored', () => {
  const M = '--mdut-authored-'

  it('carries a declaration that uses var() ahead of it, as authored', () => {
    expect(markAuthored('.a { border: 1px solid var(--line); color: red; }')).toBe(
      `.a {${M}0:border 1px solid var(--line); border: 1px solid var(--line); color: red; }`,
    )
    expect(markAuthored('.a { color: red; margin: var(--gap) 0 !important }')).toBe(
      `.a { color: red;${M}0:margin var(--gap) 0 !important; margin: var(--gap) 0 !important }`,
    )
    expect(markAuthored('.a{margin:VAR(--g);padding:env(safe-area-inset-top) 0}')).toBe(
      `.a{${M}0:margin VAR(--g);margin:VAR(--g);${M}1:padding env(safe-area-inset-top) 0;padding:env(safe-area-inset-top) 0}`,
    )
  })

  it('leaves a file without substitutions, custom properties and selectors as they are', () => {
    for (const css of [
      '.a { margin: 1px 2px; background: #fff url(x.png); }',
      '.a { --gap: var(--base); --mix: { margin: var(--x); }; }',
      '.a:not(.var) { color: red; }',
      '@media (min-width: 10px) { .a { color: red; } }',
      '@supports (margin: var(--x)) { .a { color: red; } }',
      '.a { color: red; } }',
    ]) {
      expect(markAuthored(css)).toBe(css)
    }
  })

  it('takes a block inside a value for part of that value, however it is nested', () => {
    const border = `${M}0:border 1px solid var(--line); border: 1px solid var(--line); }`
    for (const mix of [
      'fn({ margin: var(--x); })',
      '[{ margin: var(--x); }]',
      '{ a: { margin: var(--x); } }',
      '{ fn({ margin: var(--x); }) }',
      'fn([{ a: { margin: var(--x); } }])',
    ]) {
      expect(markAuthored(`.a { --mix: ${mix}; border: 1px solid var(--line); }`)).toBe(
        `.a { --mix: ${mix};${border}`,
      )
    }
    expect(markAuthored('.a { width: calc({ margin: var(--x); }); }')).toBe(
      `.a {${M}0:width calc({ margin: var(--x); }); width: calc({ margin: var(--x); }); }`,
    )
  })

  it('does not close a rule at a brace inside an open bracket', () => {
    const stray = '.a { --mix: fn( } .b { margin: var(--x) } ); border: 1px solid var(--line); }'
    expect(markAuthored(stray)).toBe(
      `.a { --mix: fn( } .b { margin: var(--x) } );${M}0:border 1px solid var(--line); border: 1px solid var(--line); }`,
    )
    const unclosed =
      '.a { --mix: fn({ margin: var(--x); border: 1px solid var(--line); }\n.b { margin: var(--x); }'
    expect(markAuthored(unclosed)).toBe(unclosed)
  })

  it('finds declarations in nested rules, at-rule blocks and keyframes', () => {
    expect(markAuthored('.a { &:hover { margin: var(--g); } }')).toBe(
      `.a { &:hover {${M}0:margin var(--g); margin: var(--g); } }`,
    )
    expect(markAuthored('@media print { .a { margin: var(--g) } }')).toBe(
      `@media print { .a {${M}0:margin var(--g); margin: var(--g) } }`,
    )
    expect(markAuthored('@keyframes k { from { margin: var(--g) } }')).toBe(
      `@keyframes k { from {${M}0:margin var(--g); margin: var(--g) } }`,
    )
  })

  it('does not end a declaration inside a string, a comment, a bracket or a URL', () => {
    expect(markAuthored('.a { content: "};" var(--c) }')).toBe(
      `.a {${M}0:content "};" var(--c); content: "};" var(--c) }`,
    )
    expect(markAuthored('.a { /* a; b } */ margin: var(--g); }')).toBe(
      `.a {${M}0:margin var(--g); /* a; b } */ margin: var(--g); }`,
    )
    expect(
      markAuthored('.a { background: url(data:image/gif;base64,AA==;/*x) , var(--z); color: red }'),
    ).toBe(
      `.a {${M}0:background url(data:image/gif;base64,AA==;/*x) , var(--z); background: url(data:image/gif;base64,AA==;/*x) , var(--z); color: red }`,
    )
    expect(markAuthored('.a { grid-area: if(style(--q: 1): a; else: b); }')).toBe(
      `.a {${M}0:grid-area if(style(--q: 1): a; else: b); grid-area: if(style(--q: 1): a; else: b); }`,
    )
  })
})

describe('safeFontSources', () => {
  it('keeps local() and data: sources only', () => {
    expect(safeFontSources('local(\'Songti SC\'), url("https://evil.example/f.woff2")')).toBe(
      "local('Songti SC')",
    )
    expect(safeFontSources('url("data:font/woff2;base64,AA")')).toBe(
      'url("data:font/woff2;base64,AA")',
    )
    expect(safeFontSources('url("md-remote:///x")')).toBeNull()
  })
})

describe('scopeSelector', () => {
  const C = "html[data-markdown-theme='user:brief.css'] .editor-scroll"

  it('maps the document root names to the canvas', () => {
    expect(scopeSelector('&', C)).toBe(C)
    expect(scopeSelector(':root', C)).toBe(C)
    expect(scopeSelector('html body .doc-page', C)).toBe(`${C} .doc-page`)
    expect(scopeSelector('&.dark', C)).toBe(`${C}.dark`)
    expect(scopeSelector('html > .x', C)).toBe(`${C} > .x`)
  })

  it('makes every other selector a descendant of the canvas, list by list', () => {
    expect(scopeSelector('.doc-page, .doc-editor h1', C)).toBe(
      `${C} .doc-page, ${C} .doc-editor h1`,
    )
    expect(scopeSelector(':is(h1, h2) a, & p', C)).toBe(`${C} :is(h1, h2) a, ${C} p`)
    expect(scopeSelector('htmlish', C)).toBe(`${C} htmlish`)
    expect(scopeSelector('.ribbon', C)).toBe(`${C} .ribbon`)
  })

  it('drops a selector that would reach a sibling of the canvas', () => {
    expect(scopeSelector('& ~ .status-bar', C)).toBe('')
    expect(scopeSelector(':root + *, .doc-page', C)).toBe(`${C} .doc-page`)
  })

  it('splits only at the top level', () => {
    expect(splitTopLevel('a, :is(b, c), [x=","]', ',')).toEqual(['a', ' :is(b, c)', ' [x=","]'])
  })

  it('does not take an escaped bracket for an opening one', () => {
    expect(splitTopLevel('.a\\(, .ribbon', ',')).toEqual(['.a\\(', ' .ribbon'])
    expect(scopeSelector('.a\\(, .ribbon', C)).toBe(`${C} .a\\(, ${C} .ribbon`)
  })
})

describe('buildUserThemeCss', () => {
  it('confines every rule to the canvas, so chrome rules match nothing outside it', () => {
    const out = buildUserThemeCss(ID, '.ribbon { display: none; }\n.doc-page { color: red; }')
    expect(out).toBe(
      `@scope (${CANVAS}) {\n${ROOT} .ribbon { display: none; }\n${ROOT} .doc-page { color: red; }\n}`,
    )
  })

  it('survives a stray closing brace: the rules after it stay confined', () => {
    const out = buildUserThemeCss(ID, '.doc-page { color: red; } }\n.status-bar { display: none; }')
    const lines = out.split('\n')
    expect(lines[0]).toBe(`@scope (${CANVAS}) {`)
    expect(lines.at(-1)).toBe('}')
    const rules = lines.slice(1, -1)
    for (const line of rules) expect(line.startsWith(ROOT)).toBe(true)
    // every rule is one balanced block
    for (const line of rules) {
      expect(line.split('{').length).toBe(line.split('}').length)
    }
  })

  it('drops @import, non-data url() declarations and remote font sources', () => {
    const css = [
      '@import url("https://evil.example/x.css");',
      '.doc-page { background: url("md-remote:///https%3A%2F%2Fevil.example%2Fp"); color: red; }',
      'a[href*="secret"] { background-image: url(file:///etc/hosts); }',
      '.doc-editor h1 { background-image: url("data:image/png;base64,AAAA"); }',
      "@font-face { font-family: Brief; src: local('Songti SC'), url(https://evil.example/f.woff2); }",
    ].join('\n')
    const out = buildUserThemeCss(ID, css)
    expect(out).not.toMatch(/@import|evil\.example|md-remote|file:/)
    expect(out).toContain('color: red;')
    expect(out).toContain('data:image/png;base64,AAAA')
    // (jsdom drops @font-face src; its sources are checked in Chromium by the e2e spec)
    // the attribute-selector rule kept nothing, so it is gone
    expect(out).not.toContain('secret')
  })

  it('renames keyframes per theme and follows them in animation-name', () => {
    const css =
      '@keyframes spin { from { opacity: 0; } to { opacity: 1; } }\n.doc-page { animation-name: spin; }'
    const out = buildUserThemeCss(ID, css)
    expect(out).toContain('@keyframes mdut-brief_css-spin')
    expect(out).toContain('animation-name: mdut-brief_css-spin;')
    expect(out).not.toMatch(/@keyframes spin\b/)
  })

  it('writes a keyframes name as one identifier', () => {
    const css =
      '@keyframes "x { } .ribbon { color: red } @keyframes y" { from { opacity: 1; } }\n.doc-page { color: red; }'
    const out = buildUserThemeCss(ID, css)
    expect(out).not.toMatch(/\.ribbon/)
    expect(out.split('\n').filter((line) => line.startsWith('@keyframes')).length).toBeLessThan(2)
  })

  it('is empty when nothing survives', () => {
    expect(buildUserThemeCss(ID, '@import "x.css";')).toBe('')
    expect(buildUserThemeCss(ID, '')).toBe('')
  })

  it('drops a custom property that hides a URL function behind an escape', () => {
    const leak = 'md-remote:///https%3A%2F%2Fevil.example%2Fleak'
    const css = [
      `a[href*="token"] { --x: \\75rl(${leak}); background-image: var(--x); }`,
      `a[href*="key"] { --y: \\69mage-set("${leak}" 1x); background: var(--y); }`,
      '.doc-editor q { quotes: "\\201C" "\\201D"; }',
    ].join('\n')
    const out = buildUserThemeCss(ID, css)
    expect(out).not.toMatch(/evil\.example|md-remote|\\75|\\69/)
    expect(out).not.toMatch(/--[xy]:/)
    expect(out).toContain('quotes:')
  })

  it('drops a var() shorthand whose fallback is a URL and keeps the rest of the rule', () => {
    const out = buildUserThemeCss(
      ID,
      '.doc-page { background: var(--none, url(https://evil.example/x)); color: red; }',
    )
    expect(out).not.toMatch(/evil\.example|background/)
    expect(out).toContain('color: red;')
  })

  it('keeps a var() shorthand that a later longhand overrides in part', () => {
    const out = buildUserThemeCss(
      ID,
      '.doc-editor blockquote { border: 1px solid var(--line); border-left: 0; }',
    )
    expect(out).toContain('border: 1px solid var(--line);')
    expect(out.indexOf('border: 1px solid var(--line);')).toBeLessThan(out.indexOf('border-left'))
    expect(out).not.toContain('mdut-authored')
  })

  it('drops @property, whose initial value could be a URL', () => {
    const css =
      '@property --p { syntax: "<image>"; inherits: false; initial-value: url(https://evil.example/p); }\n.doc-page { color: red; }'
    const out = buildUserThemeCss(ID, css)
    expect(out).not.toMatch(/@property|evil\.example/)
    expect(out).toContain('color: red;')
  })
})

// what Chromium's parser hands back, which the unit DOM does not reproduce: a
// var() shorthand lists its longhands with empty values, and a property name
// comes back unescaped
describe('buildUserThemeCss on a sheet shaped like Chromium parses it', () => {
  type Declared = [name: string, value: string, important?: boolean]
  const style = (list: Declared[]) =>
    Object.assign(
      list.map(([name]) => name),
      {
        getPropertyValue: (name: string) => list.find((d) => d[0] === name)?.[1] ?? '',
        getPropertyPriority: (name: string) =>
          list.find((d) => d[0] === name)?.[2] ? 'important' : '',
      },
    )
  const parsedAs = (rules: object[]) => {
    const seen: string[] = []
    class Sheet {
      cssRules = rules.map((rule) => ({ type: 1, cssText: '', cssRules: [], ...rule }))
      replaceSync(css: string) {
        seen.push(css)
      }
    }
    return { doc: { defaultView: { CSSStyleSheet: Sheet } } as unknown as Document, seen }
  }
  const rule = (out: string) =>
    out
      .split('\n')
      .find((line) => line.startsWith(ROOT))!
      .slice(ROOT.length + 1)
  const M = '--mdut-authored-'

  it('writes a var() shorthand once, as authored, in place and with its priority', () => {
    const css =
      '.doc-editor blockquote { border: 1px solid var(--line); margin: var(--gap) 0 !important; color: red; }'
    const { doc, seen } = parsedAs([
      {
        selectorText: '.doc-editor blockquote',
        style: style([
          [`${M}0`, 'border 1px solid var(--line)'],
          ['border-top-color', ''],
          ['border-top-style', ''],
          ['border-top-width', ''],
          ['border-image-repeat', ''],
          ['color', 'red'],
          [`${M}1`, 'margin var(--gap) 0', true],
          ['margin-top', '', true],
          ['margin-right', '', true],
          ['margin-bottom', '', true],
          ['margin-left', '', true],
        ]),
      },
    ])
    expect(rule(buildUserThemeCss(ID, css, doc))).toBe(
      '.doc-editor blockquote { border: 1px solid var(--line); color: red; margin: var(--gap) 0 !important; }',
    )
    expect(seen[0]).toContain(`${M}0:border 1px solid var(--line);`)
    expect(seen[0]).toContain(`${M}1:margin var(--gap) 0 !important;`)
  })

  it('keeps the shorthand ahead of the longhands that override part of it', () => {
    const { doc } = parsedAs([
      {
        selectorText: '.doc-editor h1',
        style: style([
          [`${M}0`, 'border 2px solid var(--line)'],
          ['border-top-color', ''],
          ['border-top-style', ''],
          ['border-top-width', ''],
          ['border-left-width', '0px'],
          ['border-left-style', 'none'],
          ['border-left-color', 'currentcolor'],
        ]),
      },
    ])
    expect(rule(buildUserThemeCss(ID, '', doc))).toBe(
      '.doc-editor h1 { border: 2px solid var(--line); border-left-width: 0px; border-left-style: none; border-left-color: currentcolor; }',
    )
  })

  it('writes a longhand that uses var() from the parsed sheet only', () => {
    const { doc } = parsedAs([
      {
        selectorText: '.doc-page',
        style: style([
          [`${M}0`, 'color var(--ink)'],
          ['color', 'var(--ink)'],
          ['--empty', ''],
        ]),
      },
    ])
    expect(rule(buildUserThemeCss(ID, '', doc))).toBe('.doc-page { color: var(--ink); --empty: ; }')
  })

  it('applies the URL check to a shorthand written as authored', () => {
    const { doc } = parsedAs([
      {
        selectorText: 'a[href*="token"]',
        style: style([
          [`${M}0`, 'background var(--none, url(https://evil.example/x))'],
          ['background-image', ''],
          ['background-color', ''],
          [`${M}1`, 'border-image \\75rl(https://evil.example/y) 30 var(--w)'],
          ['border-image-source', ''],
          [`${M}2`, 'margin var(--gap)'],
          ['margin-top', ''],
        ]),
      },
    ])
    expect(rule(buildUserThemeCss(ID, '', doc))).toBe('a[href*="token"] { margin: var(--gap); }')
  })

  it('writes a property name as one identifier', () => {
    const { doc } = parsedAs([
      {
        selectorText: '.doc-page',
        style: style([
          ['--}}', '{} .ribbon { display: none }'],
          ['color', 'red'],
        ]),
      },
    ])
    const out = buildUserThemeCss(ID, '', doc)
    expect(out).not.toContain('--}')
    expect(rule(out)).toBe('.doc-page { --\\7d \\7d : {} .ribbon { display: none }; color: red; }')
  })

  it('renames keyframes in an animation shorthand written as authored', () => {
    const { doc } = parsedAs([
      { type: 7, name: 'spin' },
      {
        selectorText: '.doc-page',
        style: style([
          [`${M}0`, 'animation spin var(--speed) linear'],
          ['animation-name', ''],
          ['animation-duration', ''],
        ]),
      },
    ])
    expect(rule(buildUserThemeCss(ID, '', doc))).toBe(
      '.doc-page { animation: mdut-brief_css-spin var(--speed) linear; }',
    )
  })
})
