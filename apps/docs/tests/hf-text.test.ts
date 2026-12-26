import { describe, expect, it } from 'vitest'
import { PAGE_MARK, TOTAL_PAGES_MARK, type HeaderFooter } from '@genoffice/docx-engine'
import {
  applyHfText,
  hfEditText,
  hfShownOnlyText,
  hfTextLines,
} from '../src/renderer/editor/hf-text'

describe('hfEditText', () => {
  it('renders paragraphs as lines with field sentinels as tokens', () => {
    const value: HeaderFooter = {
      text: '',
      paras: [
        { align: 'left', runs: [{ text: 'Confidential' }] },
        { align: 'center', runs: [{ text: `Page ${PAGE_MARK} of ${TOTAL_PAGES_MARK}` }] },
      ],
    }
    expect(hfEditText(value)).toBe('Confidential\nPage {PAGE} of {NUMPAGES}')
  })

  it('falls back to the legacy single line and appends the page mark', () => {
    expect(hfEditText({ text: 'Draft', pageNumber: true })).toBe(`Draft {PAGE}`)
    expect(hfEditText({ text: '' })).toBe('')
  })

  it('skips layout-table rows', () => {
    const value: HeaderFooter = {
      text: '',
      paras: [
        { runs: [], cells: [{ paras: [[{ text: 'cell' }]] }] },
        { align: 'right', runs: [{ text: 'visible' }] },
      ],
    }
    expect(hfEditText(value)).toBe('visible')
  })
})

describe('applyHfText', () => {
  it('keeps per-line paragraph format and first-run styling', () => {
    const value: HeaderFooter = {
      text: '',
      paras: [
        { align: 'left', runs: [{ text: 'old', bold: true }] },
        { align: 'right', runs: [{ text: 'other' }] },
      ],
    }
    const next = applyHfText(value, 'new first\nnew second')
    expect(next.paras).toEqual([
      { align: 'left', runs: [{ text: 'new first', bold: true }] },
      { align: 'right', runs: [{ text: 'new second' }] },
    ])
    expect(next.text).toBe('new firstnew second')
  })

  it('converts tokens back to field sentinels', () => {
    const next = applyHfText(null, '{PAGE} / {NUMPAGES}')
    expect(next.paras?.[0]?.runs[0]?.text).toBe(`${PAGE_MARK} / ${TOTAL_PAGES_MARK}`)
  })

  it('splices cells rows back at their original positions', () => {
    const value: HeaderFooter = {
      text: '',
      paras: [
        { runs: [], cells: [{ paras: [[{ text: 'logo row' }]] }] },
        { align: 'center', runs: [{ text: 'title' }] },
      ],
    }
    const next = applyHfText(value, 'edited title')
    expect(next.paras?.[0]?.cells).toBeTruthy()
    expect(next.paras?.[1]?.runs[0]?.text).toBe('edited title')
  })

  it('extra lines reuse the last template; empty text clears', () => {
    const value: HeaderFooter = {
      text: '',
      paras: [{ align: 'right', runs: [{ text: 'one', italic: true }] }],
    }
    const next = applyHfText(value, 'a\nb')
    expect(next.paras).toEqual([
      { align: 'right', runs: [{ text: 'a', italic: true }] },
      { align: 'right', runs: [{ text: 'b', italic: true }], samePlace: true },
    ])
    const cleared = applyHfText(value, '')
    expect(cleared.text).toBe('')
    expect(cleared.paras).toEqual([{ align: 'right', runs: [] }])
  })
})

describe('text of a header that is shown and not set', () => {
  const value: HeaderFooter = {
    text: '',
    sourcePlaces: true,
    paras: [
      { runs: [{ text: 'Above' }], source: { at: '0' } },
      { runs: [{ text: 'In the box' }], source: { at: '1', box: true } },
      { runs: [{ text: `Title ${PAGE_MARK}` }], source: { at: '2/0', bound: true } },
      {
        runs: [{ text: PAGE_MARK, link: { href: '', anchor: 'top' } }, { text: '!' }],
        source: { at: '3' },
      },
    ],
  }

  it('leaves box and bound-control text out of the lines and returns it apart', () => {
    expect(hfEditText(value)).toBe('Above\n{PAGE}!')
    expect(hfTextLines(value.paras!)).toEqual([value.paras![0], value.paras![3]])
    expect(hfShownOnlyText(value)).toBe('In the box\nTitle {PAGE}')
    expect(hfShownOnlyText({ text: 'Plain' })).toBe('')
  })

  it('a line set to the text it has stays the paragraph that was read', () => {
    const next = applyHfText(value, 'Changed\n{PAGE}!')
    expect(next.paras![0].runs).toEqual([{ text: 'Changed' }])
    expect(next.paras![1]).toBe(value.paras![1])
    expect(next.paras![2]).toBe(value.paras![2])
    expect(next.paras![3]).toBe(value.paras![3])
    expect(hfEditText(next)).toBe('Changed\n{PAGE}!')
    const again = applyHfText(next, hfEditText(next))
    expect(again.paras).toEqual(next.paras)
    again.paras!.forEach((para, i) => expect(para).toBe(next.paras![i]))
  })
})
