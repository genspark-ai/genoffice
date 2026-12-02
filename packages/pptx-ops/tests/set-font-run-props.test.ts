/** setFont takes an underline style and colour, a strike style, an offset and an East Asian face; the text editor's commit states the same per run. */
import { describe, it, expect, beforeEach } from 'vitest'
import {
  createBlankPptx,
  openPptx,
  type OpenedPptx,
  type Paragraph,
  type TableElement,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import { applyEditParagraphs } from '../src/edit-text'
import '../src/ops/index'

let opened: OpenedPptx
const table = () =>
  opened.deck.slides[0]!.elements.find((el) => el.type === 'table') as TableElement
const firstRun = () => table().rows[0]![0]!.text!.paragraphs[0]!.runs[0]!
const setFont = (font: Record<string, unknown>) =>
  runTxn(opened, { ops: [{ op: 'setFont', target: { slide: 0, el: table().id }, font }] })

beforeEach(async () => {
  opened = await openPptx(await createBlankPptx())
  const r = runTxn(opened, {
    ops: [
      {
        op: 'addTable',
        target: { slide: 0 },
        rows: 1,
        cols: 1,
        offset: { x: 0, y: 0, cx: 2743200, cy: 914400 },
      },
    ],
  })
  expect(r.applied).toBe(true)
  const filled = runTxn(opened, {
    ops: [
      {
        op: 'setTableCell',
        target: { slide: 0, el: table().id },
        row: 0,
        col: 0,
        paragraphs: [{ runs: [{ text: 'cell' }] }],
      },
    ],
  })
  expect(filled.applied).toBe(true)
})

describe('setFont run properties', () => {
  it('sets them on every run', () => {
    const r = setFont({
      underlineStyle: 'wavy',
      underlineColor: '#00AA00',
      strikeStyle: 'dblStrike',
      baselinePct: 30,
      eaFontFamily: 'SimSun',
    })
    expect(r.applied).toBe(true)
    expect(firstRun()).toMatchObject({
      underline: true,
      underlineStyle: 'wavy',
      underlineColor: '#00AA00',
      strike: true,
      strikeStyle: 'dblStrike',
      baseline: 30,
      eaFont: 'SimSun',
    })
    expect(setFont({ underlineColor: null }).applied).toBe(true)
    expect(firstRun().underlineColor).toBeUndefined()
  })

  it('refuses values the file format does not have', () => {
    for (const font of [
      { underlineStyle: 'squiggle' },
      { underlineColor: 'green' },
      { strikeStyle: 'double' },
      { baselinePct: 250 },
      { baselinePct: 'high' },
      { eaFontFamily: ' ' },
    ])
      expect(setFont(font).applied).toBe(false)
    expect(firstRun().underline).toBeFalsy()
  })
})

describe('applyEditParagraphs: the marks the editor states per run', () => {
  const old: Paragraph[] = [
    {
      runs: [
        {
          text: 'styled',
          fontSize: 20,
          cap: 'small',
          capExplicit: 'small',
          letterSpacing: 3,
          underline: true,
          underlineStyle: 'wavy',
          underlineColor: '#FF0000',
          strike: true,
          strikeStyle: 'dblStrike',
          baseline: 40,
          fontFamily: 'Arial',
          latinFont: 'Arial',
        },
        { text: ' plain', fontSize: 20, cap: 'all' },
      ],
    },
  ]
  const BASE = { bold: false, italic: false, underline: true, strike: true }
  const commit = (run: Record<string, unknown>, srcRun = 0) =>
    applyEditParagraphs(old, [{ srcPara: 0, runs: [{ text: 'x', srcRun, ...BASE, ...run }] }])[0]!
      .runs[0]!

  it('absent keeps what the run had; the same value restated changes nothing', () => {
    const kept = commit({ baseline: 30 })
    expect(kept).toMatchObject({ ...old[0]!.runs[0], text: 'x' })
    expect(kept.underlineColorDirty).toBeUndefined()
    const restated = commit({
      baseline: 30,
      baselinePct: 40,
      cap: 'small',
      letterSpacing: 3,
      underlineStyle: 'wavy',
      underlineColor: '#ff0000',
      strikeStyle: 'dblStrike',
    })
    expect(restated).toEqual(kept)
    // an inherited casing is not stamped onto the run
    const inherited = commit({ cap: 'all', underline: false, strike: false, baseline: 0 }, 1)
    expect(inherited.capExplicit).toBeUndefined()
  })

  it('takes each mark as stated', () => {
    expect(commit({ cap: 'none' })).toMatchObject({ capExplicit: 'none' })
    expect(commit({ cap: 'none' }).cap).toBeUndefined()
    expect(commit({ cap: 'all' })).toMatchObject({ cap: 'all', capExplicit: 'all' })
    expect(commit({ letterSpacing: 0 }).letterSpacing).toBe(0)
    expect(commit({ underlineStyle: 'sng' }).underlineStyle).toBe('sng')
    expect(commit({ strikeStyle: 'sngStrike' }).strikeStyle).toBe('sngStrike')
    expect(commit({ baseline: 30, baselinePct: 55 }).baseline).toBe(55)
    expect(commit({ baseline: 0, baselinePct: 0 }).baseline).toBe(0)
    expect(commit({ baseline: -25, baselinePct: -30 }).baseline).toBe(-30)
  })

  it('an underline colour is set, cleared with an empty string, and goes with the underline', () => {
    expect(commit({ underlineColor: '#00AA00' })).toMatchObject({
      underlineColor: '#00AA00',
      underlineColorDirty: true,
    })
    const auto = commit({ underlineColor: '' })
    expect(auto.underlineColor).toBeUndefined()
    expect(auto.underlineColorDirty).toBe(true)
    const off = commit({ underline: false, underlineColor: '#00AA00' })
    expect(off.underlineColor).toBeUndefined()
    expect(off.underlineColorDirty).toBe(true)
  })

  it('an East Asian face leaves the Latin one where it was', () => {
    expect(commit({ eaFont: 'SimSun' })).toMatchObject({
      fontFamily: 'Arial',
      latinFont: 'Arial',
      eaFont: 'SimSun',
      eaFontDirty: true,
    })
    const cjk = applyEditParagraphs(old, [
      { srcPara: 0, runs: [{ text: '\u4e2d', srcRun: 0, ...BASE, eaFont: 'SimSun' }] },
    ])[0]!.runs[0]!
    expect(cjk).toMatchObject({ fontFamily: 'SimSun', latinFamily: 'Arial', eaFont: 'SimSun' })
  })
})
