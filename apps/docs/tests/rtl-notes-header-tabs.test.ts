import { describe, expect, it } from 'vitest'
import { hfStripGeom, hfTabLines, makeGapHfEl } from '../src/renderer/editor/hf-dom'
import { appendNoteRuns, noteIsRtl, noteRowBox } from '../src/renderer/editor/note-dom'

const ARABIC = 'أخرجه البخاري'

describe('right-to-left note rows', () => {
  it('reads right-to-left by w:bidi, else by its first strong character', () => {
    expect(noteIsRtl({ bidi: true, richParas: [[{ text: 'abc' }]] })).toBe(true)
    expect(noteIsRtl({ richParas: [[{ text: `(1) ${ARABIC}` }]] })).toBe(true)
    expect(noteIsRtl({ text: ARABIC })).toBe(true)
    expect(noteIsRtl({ richParas: [[{ text: 'plain' }]] })).toBe(false)
    const box = noteRowBox({ richParas: [[{ text: ARABIC }]] })
    expect(box.style.direction).toBe('rtl')
    expect(box.style.textAlign).toBe('right')
    expect(noteRowBox({ richParas: [[{ text: 'plain' }]] }).style.textAlign).toBeUndefined()
  })

  it('draws the number where the note text has it', () => {
    const row = document.createElement('div')
    appendNoteRuns(
      row,
      {
        no: 3,
        text: `() ${ARABIC}`,
        richParas: [
          [
            { text: '(', vertAlign: 'superscript' },
            { text: '', refMark: true },
            { text: ')' },
            { text: ` ${ARABIC}` },
          ],
        ],
      },
      'footnote',
    )
    expect(row.textContent).toBe(`(3) ${ARABIC}`)
    expect(row.querySelectorAll('sup')).toHaveLength(1)
    const first = row.querySelector('.note-para')?.firstElementChild as HTMLElement
    expect(first.tagName).toBe('SPAN')
    expect(first.style.verticalAlign).toBe('super')
  })

  it('leads with the number otherwise', () => {
    const row = document.createElement('div')
    appendNoteRuns(row, { no: 3, text: 'plain', richParas: [[{ text: 'plain' }]] }, 'footnote')
    expect(row.querySelector('.note-para')?.firstElementChild?.tagName).toBe('SUP')
    expect(row.textContent).toBe('3 plain')
  })
})

describe('tab-laid header line of a right-to-left paragraph', () => {
  const para = (extra: object) =>
    ({
      runs: [{ text: `${ARABIC}\t\t23` }],
      tabStops: [
        { pos: 4153, val: 'center' },
        { pos: 8306, val: 'right' },
      ],
      ...extra,
    }) as never

  it('measures its stops from the right edge', () => {
    const el = makeGapHfEl({
      kind: 'header',
      value: { text: '', paras: [para({ bidi: true, align: 'right' })] } as never,
      pageNo: 1,
      pageTotal: 1,
    })
    const line = el.querySelector<HTMLElement>('.page-hf-tabbed')!
    expect(line.classList.contains('page-hf-tabbed-rtl')).toBe(true)
    expect(line.style.textAlign).toBe('right')
    const seg = line.querySelector<HTMLElement>('.page-hf-tabseg')!
    expect(seg.style.right).not.toBe('')
    expect(seg.style.left).toBe('')
  })

  it('lays out like the left-to-right line of the mirrored alignment', () => {
    const centered = { runs: [{ text: 'a\tb' }], tabStops: [{ pos: 2000, val: 'left' }] }
    const shiftOf = (extra: object) => hfTabLines({ ...centered, ...extra } as never)![0].shift
    expect(shiftOf({ align: 'right' })?.align).toBe('right')
    expect(shiftOf({ bidi: true, align: 'left' })).toEqual(shiftOf({ align: 'right' }))
    expect(shiftOf({ bidi: true, align: 'right' })).toBeUndefined()
    expect(shiftOf({ bidi: true, align: 'center' })).toEqual(shiftOf({ align: 'center' }))
  })

  it('runs a stop past the column into the left margin', () => {
    const geom = hfStripGeom({
      pageWidth: 11906,
      pageHeight: 16838,
      marginLeft: 1418,
      marginRight: 1418,
      marginTop: 1418,
      marginBottom: 1134,
    } as Parameters<typeof hfStripGeom>[0])
    const wide = {
      runs: [{ text: '\t\tPage 3 of 3' }],
      tabStops: [
        { pos: 4680, val: 'center' },
        { pos: 9360, val: 'right' },
      ],
    }
    const el = (extra: object) =>
      makeGapHfEl({
        kind: 'footer',
        value: { text: '', paras: [{ ...wide, ...extra }] } as never,
        pageNo: 3,
        pageTotal: 3,
        geom,
      })
    const ltr = el({})
    const rtl = el({ bidi: true })
    expect(ltr.style.getPropertyValue('--hf-tab-over')).toBe('19.3px')
    expect(ltr.style.getPropertyValue('--hf-ind-over')).toBe('')
    expect(rtl.style.getPropertyValue('--hf-tab-over')).toBe('')
    expect(rtl.style.getPropertyValue('--hf-ind-over')).toBe('19.3px')
  })

  it('leaves a left-to-right line on its left offsets', () => {
    const el = makeGapHfEl({
      kind: 'header',
      value: { text: '', paras: [para({})] } as never,
      pageNo: 1,
      pageTotal: 1,
    })
    const seg = el.querySelector<HTMLElement>('.page-hf-tabseg')!
    expect(el.querySelector('.page-hf-tabbed-rtl')).toBeNull()
    expect(seg.style.left).not.toBe('')
  })
})
