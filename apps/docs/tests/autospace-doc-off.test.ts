/**
 * Word turns autoSpaceDE/DN off document-wide when the declared default East
 * Asian face does not resolve to an installed font (Word probe 2026-09-01,
 * SAS prod 049/047/044: docDefaults eastAsia "Noto Sans CJK KR/JP" renders
 * without any CJK-Latin gaps while an installed face keeps the ~1/4em gap).
 * jsdom has no canvas, so every non-bundled face measures as missing here.
 */
import { describe, expect, it } from 'vitest'
import type { DocDefaults, ParsedDocFull, StyleInfo } from '@genoffice/docx-engine'
import { docAutospaceOff, docStyleCss } from '../src/renderer/doc-style-css'

;(globalThis as { CSS?: unknown }).CSS ??= { escape: (s: string) => s }

function parsedDoc(opts: { docDefaults?: DocDefaults; styles?: StyleInfo[] }): ParsedDocFull {
  const styles = new Map<string, StyleInfo>()
  for (const s of opts.styles ?? []) styles.set(s.styleId, s)
  return {
    styles,
    docDefaults: opts.docDefaults ?? {},
    blocks: [],
  } as unknown as ParsedDocFull
}

const KILL_RULE =
  '.page-wrap, .note-measure, .doc-page, .pv-page { text-autospace:no-autospace; --doc-autospace-pad:0 }'

describe('docAutospaceOff', () => {
  it('suppresses when docDefaults w:lang w:val is an East Asian language (Word probe 2026-09-11)', () => {
    // a Yu Gothic docDefaults with w:lang w:val="ja-JP": Word lays "\u7b2c3\u90e8" with no gap;
    // en-US in the same package restores the ~1/4em gap
    const doc = parsedDoc({ docDefaults: { eastAsiaFont: 'Yu Gothic', lang: 'ja-JP' } })
    expect(docAutospaceOff(doc)).toBe(true)
    expect(docStyleCss(doc)).toContain(KILL_RULE)
    expect(
      docAutospaceOff(parsedDoc({ docDefaults: { eastAsiaFont: 'Yu Gothic', lang: 'en-US' } })),
    ).toBe(false)
    expect(
      docAutospaceOff(parsedDoc({ docDefaults: { eastAsiaFont: 'Yu Gothic', lang: 'jam' } })),
    ).toBe(false)
  })

  it('suppresses when docDefaults declares an unavailable EA face', () => {
    const doc = parsedDoc({ docDefaults: { eastAsiaFont: 'Noto Sans CJK KR' } })
    expect(docAutospaceOff(doc)).toBe(true)
    expect(docStyleCss(doc)).toContain(KILL_RULE)
  })

  it('treats bundled subset faces as missing (Word never sees them)', () => {
    expect(docAutospaceOff(parsedDoc({ docDefaults: { eastAsiaFont: 'Noto Sans CJK SC' } }))).toBe(
      true,
    )
  })

  it('keeps the pads when the EA face is a w:lang backfill, not a document choice', () => {
    const doc = parsedDoc({ docDefaults: { eastAsiaFont: 'Noto Sans CJK KR', eaFromLang: true } })
    expect(docAutospaceOff(doc)).toBe(false)
    expect(docStyleCss(doc)).not.toContain('no-autospace')
  })

  it('keeps the pads for an empty EA theme slot', () => {
    const doc = parsedDoc({ docDefaults: { eastAsiaFont: 'Noto Sans CJK KR', eaSlotEmpty: true } })
    expect(docAutospaceOff(doc)).toBe(false)
  })

  it('keeps the pads for per-script Google names Word resolves as cloud fonts', () => {
    // SAS prod_098: Word keeps the gaps under docDefaults eastAsia "Noto Sans KR"
    expect(docAutospaceOff(parsedDoc({ docDefaults: { eastAsiaFont: 'Noto Sans KR' } }))).toBe(
      false,
    )
    expect(docAutospaceOff(parsedDoc({ docDefaults: { eastAsiaFont: 'Noto Serif JP' } }))).toBe(
      false,
    )
  })

  it('suppresses for the Source Han superfamily names', () => {
    expect(
      docAutospaceOff(parsedDoc({ docDefaults: { eastAsiaFont: 'Source Han Sans KR' } })),
    ).toBe(true)
  })

  it('trusts Word to resolve its private DFonts names the canvas cannot see', () => {
    expect(docAutospaceOff(parsedDoc({ docDefaults: { eastAsiaFont: '宋体' } }))).toBe(false)
    expect(docAutospaceOff(parsedDoc({ docDefaults: { eastAsiaFont: 'ＭＳ 明朝' } }))).toBe(false)
    expect(docAutospaceOff(parsedDoc({ docDefaults: { eastAsiaFont: 'Batang' } }))).toBe(false)
  })

  it('keeps the pads without any EA default', () => {
    expect(docAutospaceOff(parsedDoc({}))).toBe(false)
  })

  const notoNormal = {
    styleId: 'Normal',
    name: 'Normal',
    type: 'paragraph',
    isDefault: true,
    display: { font: 'Noto Sans CJK JP', fontAscii: 'Calibri' },
  } as StyleInfo

  it('the default paragraph style EA face gates when docDefaults declare none', () => {
    expect(docAutospaceOff(parsedDoc({ styles: [notoNormal] }))).toBe(true)
  })

  it('a docDefaults theme EA slot keeps the gaps over a missing Normal-style face', () => {
    // prod corpus 20261020 sample 023: empty minorEastAsia slot + themeFontLang,
    // Normal "Noto Sans CJK KR"; Word pads every digit-hangul seam
    const doc = parsedDoc({
      docDefaults: { eaThemeSlot: true, lang: 'en-US' },
      styles: [
        { ...notoNormal, display: { font: 'Noto Sans CJK KR', fontAscii: 'Noto Sans CJK KR' } },
      ],
    })
    expect(docAutospaceOff(doc)).toBe(false)
  })

  it('a declared installed docDefaults face outranks the Normal-style face', () => {
    const doc = parsedDoc({ docDefaults: { eastAsiaFont: 'Batang' }, styles: [notoNormal] })
    expect(docAutospaceOff(doc)).toBe(false)
  })
})
