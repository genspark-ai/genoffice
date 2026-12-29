/**
 * Which painter the canvas uses for a document's columns. Equal columns shared
 * by every section once went to a whole-document CSS multicol box, which knows
 * no pages: the text was balanced into long columns, every page gap covered one
 * column only and the lines ran on past the page bottom. Every multi-column
 * document is painted block by block from the page slices instead.
 */
import { describe, expect, it } from 'vitest'
import type { SectionInfo, SectionSettings } from '@genoffice/docx-engine'
import { canvasColumnMode, readModeColumnFlow } from '../src/renderer/pagination-sections'

const LETTER = {
  pageWidth: 12240,
  pageHeight: 15840,
  marginLeft: 1440,
  marginRight: 1440,
  columns: 1,
  colSpace: 720,
} as SectionSettings

const sectionOf = (settings: Partial<SectionSettings>, sectPrXml = ''): SectionInfo =>
  ({ settings: { ...LETTER, ...settings }, sectPrXml }) as SectionInfo

describe('canvas column mode', () => {
  it('leaves a document without columns alone', () => {
    expect(canvasColumnMode([])).toBe('none')
    expect(canvasColumnMode([sectionOf({})])).toBe('none')
    expect(canvasColumnMode([sectionOf({}), sectionOf({ columns: 1 })])).toBe('none')
  })

  it('paints equal columns shared by the whole document page by page', () => {
    expect(canvasColumnMode([sectionOf({ columns: 2 })])).toBe('mixed')
    expect(canvasColumnMode([sectionOf({ columns: 3, colSpace: 360 })])).toBe('mixed')
    expect(canvasColumnMode([sectionOf({ columns: 2 }), sectionOf({ columns: 2 })])).toBe('mixed')
  })

  it('paints unequal columns and sections that disagree the same way', () => {
    const unequal =
      '<w:sectPr><w:cols w:num="2" w:equalWidth="0"><w:col w:w="2880" w:space="720"/><w:col w:w="5760"/></w:cols></w:sectPr>'
    expect(canvasColumnMode([sectionOf({ columns: 2 }, unequal)])).toBe('mixed')
    expect(canvasColumnMode([sectionOf({}), sectionOf({ columns: 2 })])).toBe('mixed')
  })

  it('reads a column count too large for the page as one column', () => {
    // sectionColumns falls back to one-column flow for corrupt counts
    expect(canvasColumnMode([sectionOf({ columns: 60 })])).toBe('none')
  })
})

describe('column flow of Read Mode', () => {
  const startsAs = (startType: SectionInfo['startType'], settings: Partial<SectionSettings>) =>
    ({ ...sectionOf(settings), startType }) as SectionInfo
  const unequal =
    '<w:sectPr><w:cols w:num="2" w:equalWidth="0"><w:col w:w="2880" w:space="720"/><w:col w:w="5760"/></w:cols></w:sectPr>'

  it('keeps equal columns shared by the whole document as columns', () => {
    // Letter with 1in margins: 624px of text; two columns half an inch apart
    expect(readModeColumnFlow([sectionOf({ columns: 2 })])).toEqual({
      cols: 2,
      colWidthPx: 288,
      gapPx: 48,
    })
    expect(readModeColumnFlow([sectionOf({ columns: 3, colSpace: 360 })])).toEqual({
      cols: 3,
      colWidthPx: 192,
      gapPx: 24,
    })
    expect(
      readModeColumnFlow([sectionOf({ columns: 2 }), startsAs('nextPage', { columns: 2 })]),
    ).toEqual({ cols: 2, colWidthPx: 288, gapPx: 48 })
  })

  it('reads a document without columns as one flow', () => {
    expect(readModeColumnFlow([])).toBeNull()
    expect(readModeColumnFlow([sectionOf({})])).toBeNull()
    expect(readModeColumnFlow([sectionOf({ columns: 60 })])).toBeNull()
  })

  it('reads columns that differ in width or between sections as one flow', () => {
    expect(readModeColumnFlow([sectionOf({ columns: 2 }, unequal)])).toBeNull()
    expect(readModeColumnFlow([sectionOf({}), sectionOf({ columns: 2 })])).toBeNull()
    expect(readModeColumnFlow([sectionOf({ columns: 2 }), sectionOf({ columns: 3 })])).toBeNull()
    expect(
      readModeColumnFlow([sectionOf({ columns: 2 }), sectionOf({ columns: 2, colSpace: 360 })]),
    ).toBeNull()
  })

  it('reads columns that turn inside a page or fill right to left as one flow', () => {
    expect(
      readModeColumnFlow([sectionOf({ columns: 2 }), startsAs('continuous', { columns: 2 })]),
    ).toBeNull()
    expect(
      readModeColumnFlow([sectionOf({ columns: 2 }), startsAs('nextColumn', { columns: 2 })]),
    ).toBeNull()
    expect(
      readModeColumnFlow([sectionOf({ columns: 2 }, '<w:sectPr><w:bidi/></w:sectPr>')]),
    ).toBeNull()
  })
})
