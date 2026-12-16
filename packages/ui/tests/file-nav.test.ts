import { describe, expect, it, vi } from 'vitest'
import { FILE_NAV_SCHEME, createFileNav, fileNavHref, parseFileNavHref } from '../src/file-nav'

describe('filenav href generation', () => {
  it('keeps a plain POSIX path readable', () => {
    expect(fileNavHref('/Users/me/report.docx')).toBe('filenav:///Users/me/report.docx')
  })

  it('encodes spaces, parens and CJK so the markdown link regex accepts the href', () => {
    const href = fileNavHref('/Users/\u738b\u5c0f\u660e/\u62a5\u544a (final v2).docx')
    // nothing left that the inline-link href grammar rejects: no space, no raw paren
    expect(href).not.toMatch(/[\s()]/)
    // encodeURIComponent already handles spaces/CJK; parens are encoded on top
    expect(href).toBe(
      'filenav:///Users/%E7%8E%8B%E5%B0%8F%E6%98%8E/%E6%8A%A5%E5%91%8A%20%28final%20v2%29.docx',
    )
  })

  it('appends a #page=N fragment when a positive integer page is given', () => {
    expect(fileNavHref('/Users/me/report.pdf', 3)).toBe('filenav:///Users/me/report.pdf#page=3')
    expect(fileNavHref('/Users/me/report #2.pdf', 4)).toBe(
      'filenav:///Users/me/report%20%232.pdf#page=4',
    )
    expect(fileNavHref('/Users/me/report.pdf', 0)).toBe('filenav:///Users/me/report.pdf')
    expect(fileNavHref('/Users/me/report.pdf', -2)).toBe('filenav:///Users/me/report.pdf')
  })

  it('round-trips through parseFileNavHref exactly', () => {
    const paths = [
      '/Users/me/report.docx',
      '/Users/\u738b\u5c0f\u660e/\u62a5\u544a (final v2).docx',
      '/tmp/50%off (1).md',
      "/tmp/odd'!*.pdf",
      '/tmp/report #2.pdf',
    ]
    for (const path of paths) {
      expect(parseFileNavHref(fileNavHref(path))).toEqual({ path })
      expect(parseFileNavHref(fileNavHref(path, 5))).toEqual({ path, page: 5 })
    }
  })
})

describe('filenav href parsing', () => {
  it('decodes an encoded href', () => {
    expect(parseFileNavHref('filenav:///a%20b/(1).docx')).toEqual({ path: '/a b/(1).docx' })
  })

  it('parses an optional #page=N fragment without clobbering literal # in filenames', () => {
    expect(parseFileNavHref('filenav:///a%20b/doc.pdf#page=12')).toEqual({
      path: '/a b/doc.pdf',
      page: 12,
    })
    expect(parseFileNavHref('filenav:///a/draft%20%231.pdf#page=2')).toEqual({
      path: '/a/draft #1.pdf',
      page: 2,
    })
    expect(parseFileNavHref('filenav:///a/draft%20%231.pdf')).toEqual({
      path: '/a/draft #1.pdf',
    })
  })

  it('passes a raw hand-written href through when it has no valid percent escapes', () => {
    expect(parseFileNavHref('filenav:///a b/report.docx')).toEqual({ path: '/a b/report.docx' })
  })

  it('rejects other schemes and empty paths', () => {
    expect(parseFileNavHref('docnav://block/3')).toBeNull()
    expect(parseFileNavHref('filenav://')).toBeNull()
    expect(parseFileNavHref('filenav://#page=3')).toBeNull()
    expect(parseFileNavHref('https://example.com/x.pdf')).toBeNull()
  })
})

describe('createFileNav', () => {
  it('opens the decoded path of a matching href', () => {
    const openPath = vi.fn()
    const nav = createFileNav(openPath)
    expect(nav.scheme).toBe(FILE_NAV_SCHEME)
    nav.onNavigate(fileNavHref('/Users/me/\u5b63\u5ea6\u62a5\u544a (2).xlsx'))
    expect(openPath).toHaveBeenCalledWith('/Users/me/\u5b63\u5ea6\u62a5\u544a (2).xlsx')
  })

  it('forwards the parsed page number when a #page=N fragment is present', () => {
    const openPath = vi.fn()
    const nav = createFileNav(openPath)
    nav.onNavigate(fileNavHref('/Users/me/handbook.pdf', 7))
    expect(openPath).toHaveBeenCalledWith('/Users/me/handbook.pdf', 7)
  })

  it('ignores hrefs without a path or of another scheme', () => {
    const openPath = vi.fn()
    createFileNav(openPath).onNavigate('docnav://block/3')
    createFileNav(openPath).onNavigate('filenav://')
    createFileNav(openPath).onNavigate('filenav://#page=3')
    expect(openPath).not.toHaveBeenCalled()
  })
})
