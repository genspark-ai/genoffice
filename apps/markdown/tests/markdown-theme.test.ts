import { describe, expect, it } from 'vitest'
import { normalizeMarkdownTheme, userThemeFile, userThemeName } from '../src/shared/markdown-theme'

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
    expect(normalizeMarkdownTheme('user:\u516c\u6587 \u4e3b\u9898.css')).toBe(
      'user:\u516c\u6587 \u4e3b\u9898.css',
    )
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
    expect(userThemeName('brief.css', '@charset "utf-8";\n/* Name:  \u516c\u6587 */')).toBe(
      '\u516c\u6587',
    )
  })

  it('falls back to the file name', () => {
    expect(userThemeName('Company memo.css', '.doc-page { color: red }')).toBe('Company memo')
    expect(userThemeName('x.css', '.a {}\n/* name: too late */')).toBe('x')
  })
})
