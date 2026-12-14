import { describe, expect, it } from 'vitest'
import {
  blockSeedLooks,
  mirrorSegments,
  parseSeedLookKey,
  seedDisplayLooks,
  seedLookCss,
  seedLookKey,
  spliceSeedLooks,
} from '../src/renderer/seed-looks'
import type { DocFontStyle } from '../src/renderer/doc-font'
import { createElement, Fragment } from 'react'
import { renderToStaticMarkup } from 'react-dom/server'
import {
  commitLooks,
  mergeTextDraft,
  textEditPreviewContent,
} from '../src/renderer/text-edit-preview'
import type { TextDraft } from '../src/renderer/text-edit-preview'
import type { TextBlock } from '../src/renderer/text-block'

const H = seedLookKey('f_bold', 9)
const B = seedLookKey('f_reg', 9)
const line = (text: string, font: string, fontSize = 9) => ({ text, font, fontSize })
const faces = new Map<string, DocFontStyle>([
  ['f_bold', { css: '"Inter", sans-serif', weight: 600, name: 'Inter SemiBold' }],
  ['f_reg', { css: '"Inter", sans-serif', name: 'Inter Regular' }],
  ['f_it', { css: '"Inter", sans-serif', italic: true }],
])
const base = { face: faces.get('f_reg')!, fontSize: 9 }

describe('seed look keys', () => {
  it('round-trips font id and size', () => {
    expect(parseSeedLookKey(seedLookKey('g_d0_f1', 9.004))).toEqual({ font: 'g_d0_f1', size: 9 })
    expect(parseSeedLookKey(seedLookKey(undefined, 12))).toEqual({ size: 12 })
    expect(parseSeedLookKey('')).toBeNull()
  })
})

describe('blockSeedLooks', () => {
  const lines = [
    line('Bill to', 'f_bold'),
    line('Jane Doe', 'f_reg'),
    line('1 Main Street', 'f_reg'),
  ]

  it('keys every char of the box text by its own line', () => {
    const value = 'Bill to\nJane Doe 1 Main Street'
    const looks = blockSeedLooks(lines, [1], value)!
    expect(looks).toHaveLength(value.length)
    expect(looks.slice(0, 7).every((k) => k === H)).toBe(true)
    expect(looks.slice(8).every((k) => k === B)).toBe(true)
  })

  it('is undefined for a box of one look', () => {
    expect(
      blockSeedLooks([line('one', 'f_reg'), line('two', 'f_reg')], undefined, 'one two'),
    ).toBeUndefined()
  })

  it('aligns a value one edit away from the box text', () => {
    const looks = blockSeedLooks(lines, [1], 'Bill to\nJohn Doe 1 Main Street')!
    expect(looks.slice(0, 7).every((k) => k === H)).toBe(true)
    expect(looks.slice(8).every((k) => k === B)).toBe(true)
  })

  it('keys a size change as its own look', () => {
    const looks = blockSeedLooks(
      [line('Title', 'f_reg', 14), line('body', 'f_reg', 9)],
      [1],
      'Title\nbody',
    )!
    expect(looks[0]).toBe(seedLookKey('f_reg', 14))
    expect(looks[6]).toBe(B)
  })
})

describe('spliceSeedLooks', () => {
  const value = 'Bill to\nJane'
  const looks = [...Array<string>(8).fill(H), ...Array<string>(4).fill(B)]

  it('typed text takes the look of the char before it', () => {
    const v = 'Bill to:\nJane'
    const out = spliceSeedLooks(value, looks, v)
    expect(out).toHaveLength(v.length)
    expect(out[7]).toBe(H)
    const w = 'Bill to\nJaneX'
    expect(spliceSeedLooks(value, looks, w)[12]).toBe(B)
  })

  it('at a paragraph start typed text takes the look of the char after it', () => {
    const v = 'Bill to\nMs Jane'
    const out = spliceSeedLooks(value, looks, v)
    expect(out.slice(8)).toEqual(Array<string>(7).fill(B))
    const atStart = spliceSeedLooks(value, looks, 'ABill to\nJane')
    expect(atStart[0]).toBe(H)
  })

  it('a new paragraph after the last char of one keeps that look', () => {
    // Enter at the end of the heading, then typing on the new line
    const v1 = 'Bill to\n\nJane'
    const l1 = spliceSeedLooks(value, looks, v1)
    const v2 = 'Bill to\nx\nJane'
    const l2 = spliceSeedLooks(v1, l1, v2)
    expect(l2[8]).toBe(H)
    expect(l2.slice(10)).toEqual(Array<string>(4).fill(B))
  })

  it('deletions drop their looks and keep the rest aligned', () => {
    const v = 'Bill\nJane'
    const out = spliceSeedLooks(value, looks, v)
    expect(out).toEqual([H, H, H, H, H, B, B, B, B])
    expect(spliceSeedLooks(value, looks, '')).toEqual([])
  })

  it('a replaced selection takes the look before it', () => {
    const out = spliceSeedLooks(value, looks, 'Bill to\nJoe')
    expect(out).toEqual([...Array<string>(8).fill(H), B, B, B])
  })
})

describe('seed look display', () => {
  it('draws only what differs from the base face', () => {
    expect(seedLookCss(B, faces, base, 2)).toEqual({})
    expect(seedLookCss(H, faces, base, 2)).toEqual({ fontWeight: 600 })
    expect(seedLookCss(seedLookKey('f_it', 9), faces, base, 2)).toEqual({ fontStyle: 'italic' })
    expect(seedLookCss(seedLookKey('f_reg', 14), faces, base, 2)).toEqual({
      fontSize: 14 * 2,
    })
    // a heavier base: a regular line goes back to 400
    expect(seedLookCss(B, faces, { face: faces.get('f_bold')!, fontSize: 9 }, 1)).toEqual({
      fontWeight: 400,
    })
    // size noise is not a look
    expect(seedLookCss(seedLookKey('f_reg', 9.08), faces, base, 1)).toEqual({})
  })

  it('needs resolved faces and aligned looks', () => {
    const value = 'Bill\nJane'
    const looks = [H, H, H, H, H, B, B, B, B]
    expect(seedDisplayLooks(value, looks, faces, base)).toEqual([H, H, H, H, H, '', '', '', ''])
    expect(seedDisplayLooks(value, looks, faces, { fontSize: 9 })).toBeUndefined()
    expect(seedDisplayLooks(value, looks, new Map(), base)).toBeUndefined()
    expect(seedDisplayLooks(`${value}!`, looks, faces, base)).toBeUndefined()
    expect(seedDisplayLooks(value, Array<string>(9).fill(B), faces, base)).toBeUndefined()
  })

  it('cuts the mirror at style and look changes', () => {
    expect(
      mirrorSegments(
        'Bill\nJane',
        ['', '', 'x', 'x', '', '', '', '', ''],
        [H, H, H, H, H, '', '', '', ''],
      ),
    ).toEqual([
      { text: 'Bi', style: '', look: H },
      { text: 'll', style: 'x', look: H },
      { text: '\n', style: '', look: H },
      { text: 'Jane', style: '', look: '' },
    ])
    expect(mirrorSegments('', undefined, undefined)).toEqual([{ text: '', style: '', look: '' }])
  })
})

describe('seed looks never commit', () => {
  const value = 'Bill to\nJane'
  const looks = blockSeedLooks([line('Bill to', 'f_bold'), line('Jane', 'f_reg')], [1], value)!
  const d: TextDraft = {
    origIdx: 0,
    rect: [10, 20, 200, 40],
    oldText: value,
    fontSize: 9,
    value,
    seedLooks: looks,
    block: {
      leftPt: 10,
      firstBaseline: 30,
      widthPt: 190,
      lineHeight: 12,
      align: 'left',
      bottomPt: 8,
      paraGaps: [12],
    },
  }
  const ctx = { pageBlocks: new Map<number, TextBlock[]>(), newId: () => 'n1' }

  it('an untouched draft of mixed looks commits nothing', () => {
    expect(mergeTextDraft([], d, ctx)).toBeNull()
  })

  it('an edited one carries no style runs for them', () => {
    const v = 'Bill to\nJane Doe'
    const merged = mergeTextDraft(
      [],
      { ...d, value: v, seedLooks: spliceSeedLooks(value, looks, v) },
      ctx,
    )
    expect(Array.isArray(merged)).toBe(true)
    expect(Array.isArray(merged) && merged[0]!.input.styleRuns).toBeUndefined()
  })
})

describe('the pending preview of a box of mixed looks', () => {
  const value = 'Bill to\nJane'
  const looks = blockSeedLooks([line('Bill to', 'f_bold'), line('Jane', 'f_reg')], [1], value)!
  const d: TextDraft = {
    origIdx: 0,
    rect: [10, 20, 200, 40],
    oldText: value,
    fontSize: 9,
    value,
    seedLooks: looks,
    seedFont: faces.get('f_reg'),
    block: {
      leftPt: 10,
      firstBaseline: 30,
      widthPt: 190,
      lineHeight: 12,
      align: 'left',
      bottomPt: 8,
      paraGaps: [12],
    },
  }
  const ctx = { pageBlocks: new Map<number, TextBlock[]>(), newId: () => 'n1', faces }
  const typed = 'Bill to test\nJane'
  const commit = () => {
    const merged = mergeTextDraft(
      [],
      { ...d, value: typed, seedLooks: spliceSeedLooks(value, looks, typed) },
      ctx,
    )
    if (!Array.isArray(merged)) throw new Error('not merged')
    return merged[0]!
  }

  it('carries each char of the committed text with its own line look', () => {
    const te = commit()
    expect(te.input.newText).toBe(typed)
    expect(te.baseLooks!.at).toEqual([...Array<string>(13).fill(H), B, B, B, B])
    expect(te.baseLooks!.faces).toEqual({
      f_bold: faces.get('f_bold'),
      f_reg: faces.get('f_reg'),
    })
  })

  it('draws the heading in its own weight and the body in the base face', () => {
    const html = renderToStaticMarkup(
      createElement(Fragment, null, textEditPreviewContent(commit(), 1)),
    )
    expect(html).toContain('<span style="font-weight:600">Bill to test</span>')
    expect(html).toContain('margin-top:0">Jane</span>')
    expect(html).not.toMatch(/font-weight:600">[^<]*Jane/)
  })

  it('has no looks of its own once the whole box is restyled', () => {
    expect(commitLooks({ ...d, value: typed, bold: true }, typed, faces)).toBeUndefined()
    expect(commitLooks({ ...d, value: typed, size: 12 }, typed, faces)).toBeUndefined()
    expect(
      commitLooks({ ...d, seedLooks: Array<string>(value.length).fill(B) }, value, faces),
    ).toBeUndefined()
  })
})
