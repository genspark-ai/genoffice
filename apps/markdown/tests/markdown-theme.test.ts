import { describe, expect, it } from 'vitest'
import {
  normalizeMarkdownTheme,
  scopeUserThemeCss,
  userThemeFile,
  userThemeName,
} from '../src/shared/markdown-theme'

describe('normalizeMarkdownTheme', () => {
  it('passes known ids through', () => {
    expect(normalizeMarkdownTheme('nord')).toBe('nord')
    expect(normalizeMarkdownTheme('notion-light')).toBe('notion-light')
    expect(normalizeMarkdownTheme('drake-dark')).toBe('drake-dark')
    expect(normalizeMarkdownTheme('blubook')).toBe('blubook')
    expect(normalizeMarkdownTheme('newsprint')).toBe('newsprint')
    expect(normalizeMarkdownTheme('default')).toBe('default')
  })

  it('falls back to the default paper for missing or unknown values', () => {
    expect(normalizeMarkdownTheme(undefined)).toBe('default')
    expect(normalizeMarkdownTheme(null)).toBe('default')
    expect(normalizeMarkdownTheme('solarized')).toBe('default')
    expect(normalizeMarkdownTheme(42)).toBe('default')
    expect(normalizeMarkdownTheme({})).toBe('default')
  })
})

// genspark-ai/genoffice#3170: themes the user adds as CSS files
describe('user theme ids', () => {
  it('passes a user theme file through', () => {
    expect(normalizeMarkdownTheme('user:legal-brief.css')).toBe('user:legal-brief.css')
    expect(normalizeMarkdownTheme('user:公文 主题.css')).toBe('user:公文 主题.css')
    expect(userThemeFile('user:legal-brief.css')).toBe('legal-brief.css')
  })

  it('refuses anything that is not a plain CSS file name', () => {
    for (const id of [
      'user:../secrets.css',
      'user:sub/theme.css',
      'user:sub\\theme.css',
      'user:theme.txt',
      'user:.css',
      'user:.hidden.css',
      'user:tab\there.css',
      "user:it's.css",
      'user:a"b.css',
      'user:',
      'legal-brief.css',
    ]) {
      expect(userThemeFile(id)).toBeNull()
      expect(normalizeMarkdownTheme(id)).toBe('default')
    }
  })
})

describe('userThemeName', () => {
  it('reads a name header at the top of the file', () => {
    expect(userThemeName('brief.css', '/* name: Legal brief */\n.doc-page {}')).toBe('Legal brief')
    expect(userThemeName('brief.css', '@charset "utf-8";\n/* Name:  公文 */')).toBe('公文')
  })

  it('falls back to the file name', () => {
    expect(userThemeName('Company memo.css', '.doc-page { color: red }')).toBe('Company memo')
    expect(userThemeName('x.css', '.a {}\n/* name: too late */')).toBe('x')
  })
})

describe('scopeUserThemeCss', () => {
  it('nests the rules under the theme so they apply only while it is picked', () => {
    const out = scopeUserThemeCss('user:brief.css', '.doc-page { --text: #111; }')
    expect(out).toBe("html[data-markdown-theme='user:brief.css'] {\n.doc-page { --text: #111; }\n}")
  })

  it('lifts @font-face and @keyframes out, and drops @import and @charset', () => {
    const css = [
      '@charset "utf-8";',
      '@import url("https://example.com/x.css");',
      "@font-face { font-family: Brief; src: local('Songti SC'); }",
      '@keyframes fade { from { opacity: 0 } to { opacity: 1 } }',
      'h1 { font-family: Brief; }',
    ].join('\n')
    const out = scopeUserThemeCss('user:brief.css', css)
    expect(out).not.toContain('@import')
    expect(out).not.toContain('@charset')
    expect(out.indexOf('@font-face')).toBe(0)
    expect(out.indexOf('@keyframes')).toBeLessThan(out.indexOf('html[data-markdown-theme='))
    expect(out).toMatch(
      /html\[data-markdown-theme='user:brief\.css'\] \{\nh1 \{ font-family: Brief; \}\n\}$/,
    )
  })
})
