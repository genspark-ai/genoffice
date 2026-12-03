import { describe, expect, it } from 'vitest'
import { en } from '../src/renderer/i18n/ribbon/en'

describe('dialog wording, as PowerPoint for Mac has it', () => {
  it('names the controls of the text dialogs with their colons', () => {
    expect([
      en.ribbonTdLatinFont,
      en.ribbonTdFontStyle,
      en.ribbonTdSize,
      en.ribbonTdFontColor,
      en.ribbonTdUnderlineStyle,
      en.ribbonTdEffects,
    ]).toEqual([
      'Latin text font:',
      'Font style:',
      'Font size:',
      'Font color:',
      'Underline style:',
      'Effects:',
    ])
    expect([
      en.ribbonTdAlignment,
      en.ribbonTdSpacing,
      en.ribbonTdBefore,
      en.ribbonTdAfter,
      en.ribbonTdLineSpacing,
      en.ribbonTdLineAt,
    ]).toEqual(['Alignment:', 'Spacing:', 'Before:', 'After:', 'Line Spacing:', 'At:'])
  })

  it('names columns, by count on the ribbon and by field in the dialog', () => {
    expect([en.ribbonTdColOne, en.ribbonTdColTwo, en.ribbonTdColThree]).toEqual([
      'One Column',
      'Two Columns',
      'Three Columns',
    ])
    expect([en.ribbonTdColNumber, en.ribbonTdColSpacing]).toEqual([
      'Number of columns:',
      'Spacing between columns:',
    ])
  })

  it('names the other dialogs checked against it', () => {
    expect(en.ribbonSetupShowUseTimings).toBe('Using timings, if present')
    expect([en.ribbonPasteSpecialAs, en.ribbonPasteFormatPicture]).toEqual([
      'Paste as:',
      'Picture (PNG)',
    ])
    expect([
      en.ribbonReplaceFontTitle,
      en.ribbonReplaceFontReplace,
      en.ribbonReplaceFontWith,
    ]).toEqual(['Replace Font', 'Replace:', 'With:'])
    expect([en.ribbonZoomPercent, en.ribbonPicNormalStep]).toEqual(['Percent:', '0% (Normal)'])
  })
})
