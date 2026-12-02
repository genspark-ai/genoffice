/**
 * A date or slide number field in a text box being edited: one unit in the
 * editor, and still the same field (type, id, cached text) after the commit.
 */
import { describe, it, expect } from 'vitest'
import { layoutText, makeViewport, HeuristicMetrics } from '@genoffice/pptx-render'
import {
  addElement,
  createBlankPptx,
  materializeSlide,
  openPptx,
  patchSlideXml,
  type Paragraph,
  type TextElement,
} from '@genoffice/pptx-engine'
import { applyEditParagraphs, runTxn } from '@genoffice/pptx-ops'
import {
  adoptTextBesideFields,
  extractParagraphs,
  populateEditorDom,
} from '../src/renderer/TextEditOverlay'

const vp = makeViewport({ cx: 12192000, cy: 6858000 }, 1280)
const metrics = new HeuristicMetrics()
const ID = '{11111111-2222-3333-4444-555555555555}'

const model = (): Paragraph[] => [
  {
    runs: [
      { text: 'Date: ' },
      { text: '1/3/2020', field: 'datetime1', fieldId: ID, bold: true },
      { text: ' end' },
    ],
  },
]

/** The editor opened on the model, the field showing `shown` in place of its cached text. */
function editor(paragraphs: Paragraph[], shown = '11/29/2026'): HTMLElement {
  const div = document.createElement('div')
  document.body.appendChild(div)
  const drawn = paragraphs.map((p) => ({
    ...p,
    runs: p.runs.map((r) => (r.field ? { ...r, text: shown } : r)),
  }))
  const { lines } = layoutText({
    body: { paragraphs: drawn, insets: { l: 0, t: 0, r: 0, b: 0 } },
    boxWidthPx: 800,
    boxHeightPx: 400,
    metrics,
    vp,
  })
  populateEditorDom(div, lines)
  return div
}

const commit = (paragraphs: Paragraph[], div: HTMLElement): Paragraph[] => {
  adoptTextBesideFields(div)
  const out = applyEditParagraphs(paragraphs, extractParagraphs(div, 1))
  div.remove()
  return out
}

describe('a field in the text editor', () => {
  it('is one non-editable unit that names its type', () => {
    const div = editor(model())
    const fields = div.querySelectorAll<HTMLElement>('[data-field]')
    expect(fields).toHaveLength(1)
    expect(fields[0]!.dataset.field).toBe('datetime1')
    expect(fields[0]!.contentEditable).toBe('false')
    expect(fields[0]!.textContent).toBe('11/29/2026')
    div.remove()
  })

  it('left alone keeps its type, id and the text the file caches', () => {
    const paragraphs = model()
    const div = editor(paragraphs)
    const first = div.querySelector<HTMLElement>('[data-src-run="0"] [data-layout-fragment]')!
    first.textContent = 'When:'
    const [para] = commit(paragraphs, div)
    expect(para!.runs.map((r) => r.text)).toEqual(['When: ', '1/3/2020', ' end'])
    expect(para!.runs[1]).toMatchObject({ field: 'datetime1', fieldId: ID, bold: true })
    expect(para!.runs[0]!.field).toBeUndefined()
  })

  it('text typed right after it is plain text in the look of the field', () => {
    const paragraphs: Paragraph[] = [{ runs: [model()[0]!.runs[1]!] }]
    const div = editor(paragraphs)
    const field = div.querySelector<HTMLElement>('[data-field]')!
    field.after(document.createTextNode(' sharp'))
    const [para] = commit(paragraphs, div)
    expect(para!.runs).toHaveLength(2)
    expect(para!.runs[0]).toMatchObject({ text: '1/3/2020', field: 'datetime1', fieldId: ID })
    expect(para!.runs[1]).toMatchObject({ text: ' sharp', bold: true })
    expect(para!.runs[1]!.field).toBeUndefined()
    expect(para!.runs[1]!.fieldId).toBeUndefined()
  })

  it('goes whole when deleted, and a copy of it is a field of its own', () => {
    const paragraphs = model()
    const gone = editor(paragraphs)
    gone.querySelector('[data-field]')!.remove()
    expect(commit(paragraphs, gone)[0]!.runs.map((r) => r.text)).toEqual(['Date: ', ' end'])

    const twice = editor(paragraphs)
    const field = twice.querySelector<HTMLElement>('[data-field]')!
    twice.firstElementChild!.appendChild(field.cloneNode(true))
    const fields = commit(paragraphs, twice)[0]!.runs.filter((r) => r.field)
    expect(fields.map((r) => r.fieldId)).toEqual([ID, undefined])
  })

  it('stays one run when a format command splits what it shows', () => {
    const paragraphs = model()
    const div = editor(paragraphs)
    const field = div.querySelector<HTMLElement>('[data-field]')!
    const italic = document.createElement('i')
    italic.textContent = 'x'
    field.appendChild(italic)
    const fields = commit(paragraphs, div)[0]!.runs.filter((r) => r.field)
    expect(fields).toHaveLength(1)
    expect(fields[0]!.text).toBe('1/3/2020')
  })
})

describe('setText on a text box with a field', () => {
  it('writes the field back with the id the file gave it', async () => {
    const opened = await openPptx(await createBlankPptx())
    addElement(opened.deck.slides[0]!, {
      kind: 'textbox',
      offset: { x: 0, y: 0, cx: 3000000, cy: 1000000 },
      paragraphs: [{ runs: [{ text: 'Page ' }, { text: '1', field: 'slidenum' }] }],
    })
    materializeSlide(opened, 0)
    const box = () => opened.deck.slides[0]!.elements.at(-1) as TextElement
    const id = box().text!.paragraphs[0]!.runs[1]!.fieldId
    expect(id).toMatch(/^\{[0-9A-F-]{36}\}$/)

    const r = runTxn(opened, {
      ops: [
        {
          op: 'setText',
          target: { slide: 0, el: box().id },
          paragraphs: [
            {
              srcPara: 0,
              runs: [
                { text: 'Slide ', srcRun: 0 },
                { text: '7', srcRun: 1, field: 'slidenum' },
                { text: ' of 9', srcRun: 1, field: null },
              ],
            },
          ],
        },
      ],
    })
    expect(r.applied).toBe(true)
    const xml = patchSlideXml(opened.deck.slides[0]!)
    expect(xml).toContain(`<a:fld id="${id}" type="slidenum">`)
    expect(xml.match(/<a:fld\b/g)).toHaveLength(1)
    expect(xml).toMatch(
      /<a:fld\b[^>]*>(?:<a:rPr[^>]*\/>|<a:rPr[^>]*>.*?<\/a:rPr>)<a:t>1<\/a:t><\/a:fld>/,
    )
    expect(xml).toContain('<a:t> of 9</a:t>')
  })
})
