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
  fieldSelectionMarkup,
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

  it('text pasted in front of it, in a span of its own, is plain text and the field stays one', () => {
    const paragraphs = model()
    const div = editor(paragraphs)
    const field = div.querySelector<HTMLElement>('[data-field]')!
    const pasted = document.createElement('span')
    pasted.textContent = 'noon '
    field.before(pasted)
    const runs = commit(paragraphs, div)[0]!.runs
    expect(runs.map((r) => r.text)).toEqual(['Date: ', 'noon ', '1/3/2020', ' end'])
    expect(runs.map((r) => r.field)).toEqual([undefined, undefined, 'datetime1', undefined])
    expect(runs.map((r) => r.fieldId)).toEqual([undefined, undefined, ID, undefined])
  })

  it('is copied with the text around it as the editor has it, and pasted is a field', () => {
    const paragraphs = model()
    const div = editor(paragraphs)
    const range = document.createRange()
    range.setStart(div.firstElementChild!, 0)
    range.setEndAfter(div.querySelector('[data-field]')!)
    const selection = window.getSelection()!
    selection.removeAllRanges()
    selection.addRange(range)
    const copied = fieldSelectionMarkup(div)!
    expect(copied.text).toBe('Date: 11/29/2026')
    expect(copied.html).not.toContain('data-src-run')
    selection.removeAllRanges()
    expect(fieldSelectionMarkup(div)).toBeNull()

    div.firstElementChild!.insertAdjacentHTML('beforeend', copied.html)
    const runs = commit(paragraphs, div)[0]!.runs
    expect(runs.map((r) => r.text).join('')).toBe('Date: 1/3/2020 endDate: 11/29/2026')
    expect(runs.filter((r) => r.field).map((r) => r.fieldId)).toEqual([ID, undefined])
    expect(runs.filter((r) => r.field).map((r) => r.field)).toEqual(['datetime1', 'datetime1'])
  })

  it('is copied with its whole paragraph when everything is selected', () => {
    const div = editor(model())
    // what a paste left beside the paragraph is part of the selection too
    div.append('stray')
    const selection = window.getSelection()!
    selection.selectAllChildren(div)
    const copied = fieldSelectionMarkup(div)!
    expect(copied.text).toBe('Date: 11/29/2026 endstray')
    expect(copied.html).toContain('data-field="datetime1"')
    expect(copied.html).not.toContain('data-src-para')
    selection.removeAllRanges()
    div.remove()
  })

  it('is copied with a selection over several paragraphs, and pasted in other text is a field in its own paragraph', () => {
    const source: Paragraph[] = [{ runs: [{ text: 'Intro line' }] }, ...model(), ...model()]
    const div = editor(source)
    const [intro, dated] = [div.children[0]!, div.children[1]!]
    const texts = document.createTreeWalker(intro, NodeFilter.SHOW_TEXT)
    let tail: Node | null = null
    for (let n = texts.nextNode(); n; n = texts.nextNode()) tail = n
    const range = document.createRange()
    range.setStart(tail!, 0)
    range.setEndAfter(dated.querySelector('[data-field]')!)
    const selection = window.getSelection()!
    selection.removeAllRanges()
    selection.addRange(range)
    const copied = fieldSelectionMarkup(div)!
    selection.removeAllRanges()
    div.remove()
    expect(copied.text).toBe(`${tail!.textContent}\nDate: 11/29/2026`)
    expect(copied.html).toContain('data-field="datetime1"')
    // where it lands, a paragraph or run of that number is another one
    expect(copied.html).not.toContain('data-src-para')
    expect(copied.html).not.toContain('data-src-run')
    expect(copied.html).not.toContain('margin-top')

    const target: Paragraph[] = [{ runs: [{ text: 'Target', italic: true }] }]
    const other = editor(target)
    other.insertAdjacentHTML('beforeend', copied.html)
    const out = commit(target, other)
    expect(out.map((p) => p.runs.map((r) => r.text).join(''))).toEqual([
      'Target',
      tail!.textContent,
      'Date: 11/29/2026',
    ])
    expect(out[0]!.runs[0]!.italic).toBe(true)
    const pasted = out[2]!.runs
    expect(pasted.map((r) => r.field)).toEqual([undefined, 'datetime1'])
    expect(pasted[1]).toMatchObject({ bold: true })
    // in other text the copy is the field it was copied from, id and type, as PowerPoint pastes it
    expect(pasted[1]!.fieldId).toBe(ID)
    expect(pasted[1]!.fieldCopied).toBe(true)
    expect(pasted[0]!.bold).toBeFalsy()
  })

  it('pasted twice in other text keeps the id once, and no id that is not one', () => {
    const div = editor(model())
    window.getSelection()!.selectAllChildren(div)
    const copied = fieldSelectionMarkup(div)!
    window.getSelection()!.removeAllRanges()
    div.remove()
    expect(copied.html).toContain(`data-field-id="${ID}"`)

    const target: Paragraph[] = [{ runs: [{ text: 'Target' }] }]
    const twice = editor(target)
    twice.firstElementChild!.insertAdjacentHTML('beforeend', copied.html + copied.html)
    const fields = commit(target, twice)[0]!.runs.filter((r) => r.field)
    expect(fields.map((r) => r.fieldId)).toEqual([ID, undefined])

    const forged = editor(target)
    forged.firstElementChild!.insertAdjacentHTML(
      'beforeend',
      copied.html.replace(ID, '&quot;&gt;x'),
    )
    expect(commit(target, forged)[0]!.runs.find((r) => r.field)!.fieldId).toBeUndefined()
  })

  it('cut and pasted back into its own text is the same field', () => {
    const paragraphs = model()
    const div = editor(paragraphs)
    const field = div.querySelector<HTMLElement>('[data-field]')!
    const html = field.outerHTML.replace(/ data-src-run="\d+"/, '')
    field.remove()
    div.firstElementChild!.insertAdjacentHTML('beforeend', html)
    const runs = commit(paragraphs, div)[0]!.runs
    expect(runs.filter((r) => r.field).map((r) => r.fieldId)).toEqual([ID])
  })

  it('copied over several paragraphs keeps what a paste left beside them', () => {
    const div = editor([...model(), ...model()])
    div.append('stray')
    const selection = window.getSelection()!
    selection.selectAllChildren(div)
    const copied = fieldSelectionMarkup(div)!
    selection.removeAllRanges()
    div.remove()
    expect(copied.text).toBe('Date: 11/29/2026 end\nDate: 11/29/2026 end\nstray')
    expect(copied.html.match(/data-field="datetime1"/g)).toHaveLength(2)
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

  it('writes a field pasted from other text with an empty pPr, as PowerPoint does, once', async () => {
    const opened = await openPptx(await createBlankPptx())
    addElement(opened.deck.slides[0]!, {
      kind: 'textbox',
      offset: { x: 0, y: 0, cx: 3000000, cy: 1000000 },
      paragraphs: [{ runs: [{ text: 'Target' }] }],
    })
    materializeSlide(opened, 0)
    const box = () => opened.deck.slides[0]!.elements.at(-1) as TextElement
    const setText = (runs: Array<Record<string, unknown>>) =>
      runTxn(opened, {
        ops: [
          {
            op: 'setText',
            target: { slide: 0, el: box().id },
            paragraphs: [{ srcPara: 0, runs }],
          },
        ],
      } as never)
    expect(
      setText([
        { text: 'Target ', srcRun: 0 },
        { text: '1', field: 'slidenum', fieldId: ID },
      ]).applied,
    ).toBe(true)
    const pasted = `<a:fld id="${ID}" type="slidenum">`
    const shape =
      /<a:fld\b[^>]*>(?:<a:rPr[^>]*\/>|<a:rPr[^>]*>.*?<\/a:rPr>)<a:pPr\/><a:t>1<\/a:t><\/a:fld>/
    expect(patchSlideXml(opened.deck.slides[0]!)).toContain(pasted)
    expect(patchSlideXml(opened.deck.slides[0]!)).toMatch(shape)

    expect(
      setText([
        { text: 'Now ', srcRun: 0 },
        { text: '1', srcRun: 1, field: 'slidenum' },
      ]).applied,
    ).toBe(true)
    const xml = patchSlideXml(opened.deck.slides[0]!)
    expect(xml).toMatch(shape)
    expect(xml.match(/<a:pPr\/><a:t>/g)).toHaveLength(1)

    // typed over with another field of its own, or turned to text, the run is no paste
    expect(
      setText([
        { text: 'Now ', srcRun: 0 },
        { text: '1/3/2020', srcRun: 1, field: 'datetime1' },
      ]).applied,
    ).toBe(true)
    expect(patchSlideXml(opened.deck.slides[0]!)).not.toContain('<a:pPr/><a:t>')
  })
})
