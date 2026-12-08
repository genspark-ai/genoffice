import { describe, expect, it } from 'vitest'

import {
  normalizeMarkdownPageSize,
  pageViewWidthPx,
  sheetFromRequest,
  pageSizeInches,
} from '../src/shared/markdown-page'

describe('markdown page size', () => {
  it('normalizes unknown values to auto', () => {
    expect(normalizeMarkdownPageSize('a4')).toBe('a4')
    expect(normalizeMarkdownPageSize('letter-landscape')).toBe('letter-landscape')
    expect(normalizeMarkdownPageSize('tabloid')).toBe('auto')
    expect(normalizeMarkdownPageSize(undefined)).toBe('auto')
    expect(normalizeMarkdownPageSize(42)).toBe('auto')
  })

  it('maps the picked sheet to printToPDF inches and the reading width', () => {
    expect(pageSizeInches('a4')).toEqual({ width: 8.27, height: 11.69 })
    expect(pageSizeInches('a4-landscape')).toEqual({ width: 11.69, height: 8.27 })
    expect(pageSizeInches('letter')).toEqual({ width: 8.5, height: 11 })
    expect(pageSizeInches('letter-landscape')).toEqual({ width: 11, height: 8.5 })
    expect(pageSizeInches('auto')).toBeNull()
    // the view shows the sheet at 96 px/inch; 'auto' keeps the stock width
    expect(pageViewWidthPx('a4')).toBe(794)
    expect(pageViewWidthPx('letter-landscape')).toBe(1056)
    expect(pageViewWidthPx('auto')).toBeNull()
  })

  it('takes a sheet from a request only when both sides are plausible inches', () => {
    expect(sheetFromRequest({ width: 8.5, height: 11 })).toEqual({ width: 8.5, height: 11 })
    expect(sheetFromRequest({ width: 8.5, height: 11, extra: 1 })).toEqual({
      width: 8.5,
      height: 11,
    })
    expect(sheetFromRequest({ width: 0, height: 11 })).toBeUndefined()
    expect(sheetFromRequest({ width: Number.NaN, height: 11 })).toBeUndefined()
    expect(sheetFromRequest({ width: '8.5', height: 11 })).toBeUndefined()
    expect(sheetFromRequest(undefined)).toBeUndefined()
  })
})
