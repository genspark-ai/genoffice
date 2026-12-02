/**
 * An equation in a text box being edited: one unit in the editor, drawn as it
 * is on the canvas, and the same OMML after the commit.
 */
import { describe, it, expect } from 'vitest'
import {
  layoutText,
  makeViewport,
  HeuristicMetrics,
  type FontMetricsProvider,
} from '@genoffice/pptx-render'
import type { Paragraph } from '@genoffice/pptx-engine'
import { applyEditParagraphs, equationLatex, equationRun } from '@genoffice/pptx-ops'
import {
  adoptTextBesideFields,
  extractParagraphs,
  placeEquationAtCaret,
  populateEditorDom,
  retypeEquation,
} from '../src/renderer/TextEditOverlay'
import { caretOffset, restoreCaret } from '../src/renderer/active-edit'
import { EQUATION_GALLERY } from '../src/renderer/insert-presets'
import { en } from '../src/renderer/i18n/ribbon/en'

const vp = makeViewport({ cx: 12192000, cy: 6858000 }, 1280)
const base = new HeuristicMetrics()
const metrics: FontMetricsProvider = {
  metrics: (s) => base.metrics(s),
  measure: (t, s) => base.measure(t, s),
  glyphOutline: () => ({ d: 'M0 0H500V-700H0Z', advance: 500, top: 700, bottom: 0 }),
}

const MATH =
  '<a14:m><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">' +
  '<m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f>' +
  '</m:oMath></a14:m>'

const model = (): Paragraph[] => [
  {
    runs: [
      { text: 'Ratio ', fontFamily: 'Arial' },
      { text: 'a/b', rawXml: MATH, fontFamily: 'Cambria Math', italic: true },
      { text: ' holds', fontFamily: 'Arial' },
    ],
  },
]

function editor(paragraphs: Paragraph[]): HTMLElement {
  const div = document.createElement('div')
  document.body.appendChild(div)
  const { lines } = layoutText({
    body: { paragraphs, insets: { l: 0, t: 0, r: 0, b: 0 } },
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

describe('an equation in the text editor', () => {
  it('is one non-editable unit showing the drawn equation', () => {
    const div = editor(model())
    const units = div.querySelectorAll<HTMLElement>('[data-equation]')
    expect(units).toHaveLength(1)
    expect(units[0]!.contentEditable).toBe('false')
    expect(units[0]!.dataset.equation).toBe('a/b')
    const img = units[0]!.querySelector('img')!
    expect(img.getAttribute('src')).toMatch(/^data:image\/svg\+xml/)
    expect(units[0]!.textContent).toBe('')
    div.remove()
  })

  it('keeps its OMML when the text around it is edited', () => {
    const paragraphs = model()
    const div = editor(paragraphs)
    div.querySelector<HTMLElement>('[data-src-run="0"] [data-layout-fragment]')!.textContent =
      'Quotient'
    const [para] = commit(paragraphs, div)
    expect(para!.runs.map((r) => r.text)).toEqual(['Quotient ', 'a/b', ' holds'])
    expect(para!.runs[1]!.rawXml).toBe(MATH)
    expect(para!.runs[0]!.rawXml).toBeUndefined()
  })

  it('goes whole when deleted', () => {
    const paragraphs = model()
    const div = editor(paragraphs)
    div.querySelector('[data-equation]')!.remove()
    const [para] = commit(paragraphs, div)
    expect(para!.runs.map((r) => r.text).join('')).toBe('Ratio  holds')
    expect(para!.runs.some((r) => r.rawXml)).toBe(false)
  })

  it('text typed beside it is text in the look of the text next to it, not math', () => {
    const paragraphs = model()
    const div = editor(paragraphs)
    div.querySelector<HTMLElement>('[data-equation]')!.after(document.createTextNode('!'))
    const [para] = commit(paragraphs, div)
    const typed = para!.runs.find((r) => r.text.includes('!'))!
    expect(typed.rawXml).toBeUndefined()
    expect(typed.fontFamily).toBe('Arial')
    expect(typed.italic).toBeFalsy()
    expect(para!.runs.filter((r) => r.rawXml)).toHaveLength(1)
  })

  it('pasted beside itself where the paste cuts the paragraph in two, is two equations on one line', () => {
    const paragraphs = model()
    const div = editor(paragraphs)
    // what Chromium on Linux leaves: the paragraph ends after the unit with a line break of
    // its own, the copy and an empty run sit outside every paragraph, the rest is a second half
    const para = div.querySelector<HTMLElement>('[data-src-para="0"]')!
    const unit = para.querySelector<HTMLElement>('[data-equation]')!
    const rest = unit.nextElementSibling as HTMLElement
    const second = para.cloneNode(false) as HTMLElement
    second.appendChild(rest)
    const broken = rest.cloneNode(false) as HTMLElement
    broken.innerHTML = '<span data-layout-fragment="true"><br></span>'
    para.appendChild(broken)
    const empty = rest.cloneNode(false) as HTMLElement
    para.after(unit.cloneNode(true), empty, second)
    expect(div.children).toHaveLength(4)

    const out = commit(paragraphs, div)
    expect(out).toHaveLength(1)
    expect(out[0]!.runs.map((r) => r.text)).toEqual(['Ratio ', 'a/b', 'a/b', ' holds'])
    expect(out[0]!.runs.filter((r) => r.rawXml === MATH)).toHaveLength(2)
  })

  it('pasted beside itself, with the cut leaving a bare line break, is still one line', () => {
    const paragraphs = model()
    const div = editor(paragraphs)
    const para = div.querySelector<HTMLElement>('[data-src-para="0"]')!
    const unit = para.querySelector<HTMLElement>('[data-equation]')!
    const second = para.cloneNode(false) as HTMLElement
    second.appendChild(unit.nextElementSibling!)
    para.appendChild(document.createElement('br'))
    para.after(unit.cloneNode(true), second)

    const out = commit(paragraphs, div)
    expect(out).toHaveLength(1)
    expect(out[0]!.runs.map((r) => r.text)).toEqual(['Ratio ', 'a/b', 'a/b', ' holds'])
  })

  it('alone in its paragraph, survives text typed after it', () => {
    const paragraphs: Paragraph[] = [{ runs: [model()[0]!.runs[1]!] }]
    const div = editor(paragraphs)
    div.querySelector<HTMLElement>('[data-equation]')!.after(document.createTextNode(' so'))
    const [para] = commit(paragraphs, div)
    expect(para!.runs[0]).toMatchObject({ text: 'a/b', rawXml: MATH })
    expect(para!.runs[1]!.text).toBe(' so')
    expect(para!.runs[1]!.rawXml).toBeUndefined()
  })
})

describe('a new equation typed as LaTeX', () => {
  const caretAfter = (node: Node) => {
    const range = document.createRange()
    range.setStartAfter(node)
    range.collapse(true)
    const sel = window.getSelection()!
    sel.removeAllRanges()
    sel.addRange(range)
  }

  it('goes in at the caret, inside the line, and leaves the text around it', () => {
    const paragraphs: Paragraph[] = [{ runs: [{ text: 'before after', fontFamily: 'Arial' }] }]
    const div = editor(paragraphs)
    const first = div.querySelector<HTMLElement>('[data-layout-fragment]')!
    caretAfter(first)
    expect(placeEquationAtCaret(div, 'a^2+b^2=c^2')).toBe(true)
    const [para] = commit(paragraphs, div)
    const at = para!.runs.findIndex((r) => r.rawXml)
    expect(at).toBeGreaterThan(0)
    expect(para!.runs[at]!.rawXml).toMatch(/^<a14:m><m:oMath /)
    expect(para!.runs[at]!.text).toBe('a^2+b^2=c^2')
    expect(
      para!.runs
        .filter((r) => !r.rawXml)
        .map((r) => r.text)
        .join(''),
    ).toBe('before after')
  })

  it('is a paragraph of its own (m:oMathPara) when it is all the paragraph holds', () => {
    const paragraphs: Paragraph[] = [{ runs: [{ text: '' }] }]
    const div = editor(paragraphs)
    const range = document.createRange()
    range.selectNodeContents(div.firstElementChild!)
    range.collapse(true)
    const sel = window.getSelection()!
    sel.removeAllRanges()
    sel.addRange(range)
    expect(placeEquationAtCaret(div, '\\frac{a}{b}')).toBe(true)
    const [para] = commit(paragraphs, div)
    expect(para!.runs).toHaveLength(1)
    expect(para!.runs[0]!.rawXml).toMatch(/^<a14:m><m:oMathPara /)
    expect(para!.runs[0]!.text).toBe('a/b')
  })

  it('replaces the formula of an equation already there', () => {
    const paragraphs = model()
    const div = editor(paragraphs)
    expect(retypeEquation(div, 0, 1, 'x^2')).toBe(true)
    expect(retypeEquation(div, 0, 0, 'x^2')).toBe(false)
    const [para] = commit(paragraphs, div)
    expect(para!.runs.map((r) => r.text)).toEqual(['Ratio ', 'x^2', ' holds'])
    expect(para!.runs[1]!.rawXml).toContain('<m:sSup>')
    expect(para!.runs[1]!.rawXml).not.toBe(MATH)
  })

  it('a caret after an equation is remembered as after it, not before', async () => {
    const div = editor(model())
    div.className = 'slide-text-editor'
    const unit = div.querySelector<HTMLElement>('[data-equation]')!
    const sel = window.getSelection()!
    const place = (after: boolean) => {
      const range = document.createRange()
      if (after) range.setStartAfter(unit)
      else range.setStartBefore(unit)
      range.collapse(true)
      sel.removeAllRanges()
      sel.addRange(range)
    }
    place(false)
    const before = caretOffset()!
    place(true)
    const after = caretOffset()!
    expect(after).toBe(before + 1)

    sel.removeAllRanges()
    await restoreCaret(after)
    const at = sel.getRangeAt(0)
    expect(at.startContainer.childNodes[at.startOffset - 1]).toBe(unit)
    div.remove()
  })

  it('refuses a caret outside the editor', () => {
    const div = editor(model())
    window.getSelection()!.removeAllRanges()
    expect(placeEquationAtCaret(div, 'x')).toBe(false)
    div.remove()
  })
})

describe("PowerPoint's built-in equations", () => {
  it('are its nine, in its order, each one a formula the converter writes', () => {
    expect(EQUATION_GALLERY.map((e) => en[e.key as keyof typeof en])).toEqual([
      'Area of Circle',
      'Binomial Theorem',
      'Expansion of a sum',
      'Fourier Series',
      'Pythagorean Theorem',
      'Quadratic Formula',
      'Taylor Expansion',
      'Trig Identity 1',
      'Trig Identity 2',
    ])
    for (const e of EQUATION_GALLERY) {
      const run = equationRun(e.latex)
      expect(run.rawXml, e.key).toContain('<m:oMathPara')
      expect(equationLatex(run), e.key).toBeTruthy()
    }
  })
})

describe('an equation copied in the editor', () => {
  it('pasted into other text is the same equation there', () => {
    const from = editor(model())
    const copy = from.querySelector<HTMLElement>('[data-equation]')!.cloneNode(true)
    from.remove()
    const paragraphs: Paragraph[] = [{ runs: [{ text: 'Elsewhere:', fontFamily: 'Arial' }] }]
    const into = editor(paragraphs)
    into.firstElementChild!.appendChild(copy)
    const [para] = commit(paragraphs, into)
    expect(para!.runs.map((r) => r.text)).toEqual(['Elsewhere:', 'a/b'])
    expect(para!.runs[1]!.rawXml).toBe(MATH)
    expect(para!.runs[0]!.rawXml).toBeUndefined()
  })

  it('pasted twice beside itself is two equations, the first one untouched', () => {
    const paragraphs = model()
    const div = editor(paragraphs)
    const unit = div.querySelector<HTMLElement>('[data-equation]')!
    unit.after(unit.cloneNode(true))
    const [para] = commit(paragraphs, div)
    expect(para!.runs.filter((r) => r.rawXml).map((r) => r.rawXml)).toEqual([MATH, MATH])
    expect(para!.runs.map((r) => r.text).join('')).toBe('Ratio a/ba/b holds')
  })

  it('pasted where Chromium puts it, at the head of the text that follows, is a second equation', () => {
    const paragraphs = model()
    const div = editor(paragraphs)
    const unit = div.querySelector<HTMLElement>('[data-equation]')!
    const after = div.querySelector<HTMLElement>('[data-src-run="2"] [data-layout-fragment]')!
    const copy = unit.cloneNode(true) as HTMLElement
    const br = document.createElement('br')
    br.className = 'Apple-interchange-newline'
    copy.insertBefore(br, copy.firstChild)
    const tail = document.createElement('span')
    tail.dataset.runContainer = 'true'
    tail.dataset.srcRun = '2'
    after.insertBefore(tail, after.firstChild)
    after.insertBefore(copy, tail)
    const [para] = commit(paragraphs, div)
    expect(para!.runs.filter((r) => r.rawXml).map((r) => r.rawXml)).toEqual([MATH, MATH])
    expect(para!.runs.map((r) => r.text).join('')).toBe('Ratio a/ba/b holds')
  })

  it('pasted inside the unit it was copied from is still a second equation', () => {
    const paragraphs = model()
    const div = editor(paragraphs)
    const unit = div.querySelector<HTMLElement>('[data-equation]')!
    unit.appendChild(unit.cloneNode(true))
    const [para] = commit(paragraphs, div)
    expect(para!.runs.filter((r) => r.rawXml).map((r) => r.rawXml)).toEqual([MATH, MATH])
  })

  it('keeps an untouched equation run as it was, whatever the editor reads off its span', () => {
    const paragraphs = model()
    const before = { ...paragraphs[0]!.runs[1]! }
    const div = editor(paragraphs)
    const unit = div.querySelector<HTMLElement>('[data-equation]')!
    // what a browser resolves and a layout rounds: none of it is an edit of the equation
    unit.style.color = 'rgb(1, 2, 3)'
    unit.style.fontSize = '31.7px'
    unit.style.fontWeight = 'bold'
    div.querySelector<HTMLElement>('[data-src-run="0"] [data-layout-fragment]')!.textContent =
      'Quotient'
    const [para] = commit(paragraphs, div)
    expect(para!.runs[1]).toEqual(before)
  })

  it('takes nothing that is not an equation from the clipboard', () => {
    const paragraphs: Paragraph[] = [{ runs: [{ text: 'Safe', fontFamily: 'Arial' }] }]
    const div = editor(paragraphs)
    const forged = document.createElement('span')
    forged.dataset.equation = 'x'
    forged.dataset.omml = '<a14:m><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></a14:m></a:p><a:p>'
    forged.contentEditable = 'false'
    div.firstElementChild!.appendChild(forged)
    // what trails the equation in the attribute never reaches the file
    const [para] = commit(paragraphs, div)
    expect(para!.runs.filter((r) => r.rawXml).map((r) => r.rawXml)).toEqual([
      '<a14:m><m:oMath><m:r><m:t>x</m:t></m:r></m:oMath></a14:m>',
    ])
    const other = editor(paragraphs)
    const foreign = forged.cloneNode(true) as HTMLElement
    foreign.dataset.omml = '<a14:m><p:pic r:embed="rId9"/></a14:m>'
    other.firstElementChild!.appendChild(foreign)
    expect(commit(paragraphs, other)[0]!.runs.some((r) => r.rawXml)).toBe(false)
  })
})
