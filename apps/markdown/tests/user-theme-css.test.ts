// genspark-ai/genoffice#3170 review: a user theme is confined to the document
// canvas and cannot make network requests
import { describe, expect, it } from 'vitest'

import {
  buildUserThemeCss,
  onlyDataUrls,
  safeFontSources,
  scopeSelector,
  splitTopLevel,
} from '../src/renderer/user-theme-css'

const ID = 'user:brief.css' as const
const CANVAS = "html[data-markdown-theme='user:brief.css'] .editor-scroll"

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
})

describe('buildUserThemeCss', () => {
  it('confines every rule to the canvas, so chrome rules match nothing outside it', () => {
    const out = buildUserThemeCss(ID, '.ribbon { display: none; }\n.doc-page { color: red; }')
    expect(out).toBe(`${CANVAS} .ribbon { display: none; }\n${CANVAS} .doc-page { color: red; }`)
  })

  it('survives a stray closing brace: the rules after it stay confined', () => {
    const out = buildUserThemeCss(ID, '.doc-page { color: red; } }\n.status-bar { display: none; }')
    for (const line of out.split('\n')) expect(line.startsWith(CANVAS)).toBe(true)
    // every rule is one balanced block
    for (const line of out.split('\n')) {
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

  it('is empty when nothing survives', () => {
    expect(buildUserThemeCss(ID, '@import "x.css";')).toBe('')
    expect(buildUserThemeCss(ID, '')).toBe('')
  })
})
