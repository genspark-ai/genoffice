import { describe, expect, it } from 'vitest'
import { PAGE_MARK, type HfParagraph, type HfTextBox } from '@genoffice/docx-engine'
import {
  hfTextBoxClass,
  hfTextBoxStyle,
  makeGapHfEl,
  type HfStripGeom,
} from '../src/renderer/editor/hf-dom'

/**
 * Header/footer text boxes that share their paragraph with text hang off that
 * paragraph (paragraph-relative offsets measure from its top); boxes are kept
 * on the paper horizontally and honour wrap="none".
 */

const geom: HfStripGeom = {
  pageW: 816,
  pageH: 1056,
  marginLeft: 96,
  marginRight: 96,
  marginTop: 96,
  marginBottom: 96,
  headerStripTop: 48,
  footerDist: 48,
}

const strip = (paras: HfParagraph[]) =>
  makeGapHfEl({ kind: 'footer', value: { text: '', paras }, pageNo: 7, pageTotal: 9, geom })

const line = (text: string): HfParagraph => ({ runs: [{ text }] })
const boxed = (text: string, box: HfTextBox): HfParagraph => ({
  runs: [{ text }],
  boxAnchored: true,
  box,
})

describe('anchored footer boxes hosted by their paragraph', () => {
  it('hangs an offset box off its anchor paragraph, clamped to the paper edge', () => {
    const box: HfTextBox = {
      id: 1,
      widthPx: 248,
      posHRel: 'margin',
      posXPx: 542,
      posVRel: 'paragraph',
      posYPx: 32,
      anchorPara: 1,
    }
    const el = strip([line('first'), line('second'), boxed('Prepared by', box)])
    const paras = el.querySelectorAll<HTMLElement>(':scope > .page-hf-para')
    expect(paras).toHaveLength(2)
    expect(paras[0].classList.contains('page-hf-anchor')).toBe(false)
    expect(paras[1].classList.contains('page-hf-anchor')).toBe(true)
    const host = paras[1].querySelector<HTMLElement>(':scope > .page-hf-textbox')!
    expect(host.style.top).toBe('32px')
    // 96 + 542 + 248 runs 70px past the paper: pulled back to end on its edge
    expect(host.style.left).toBe(`${816 - 248 - 96}px`)
    expect(host.textContent).toBe('Prepared by')
    expect(el.querySelectorAll('.page-hf-textbox')).toHaveLength(1)
  })

  it('applies paragraph-relative bottom/center aligns against the host', () => {
    const bottom = hfTextBoxStyle(
      {
        id: 2,
        posVRel: 'paragraph',
        posV: 'bottom',
        posHRel: 'margin',
        posH: 'right',
        anchorPara: 0,
      },
      'footer',
      geom,
    )!
    expect(bottom.top).toBe('100%')
    expect(bottom.bottom).toBeUndefined()
    expect(bottom.transform).toBe('translate(-100%, -100%)')
    const center = hfTextBoxStyle({ id: 3, posVRel: 'paragraph', posV: 'center' }, 'header', geom)!
    expect(center.top).toBe('50%')
    expect(center.transform).toBe('translate(0%, -50%)')
  })

  it('clips a fixed-size box but lets an autofit box grow', () => {
    const fixed = { id: 8, widthPx: 215, heightPx: 16, posXPx: 512, posYPx: 33 }
    expect(hfTextBoxStyle(fixed, 'header', geom)!.overflow).toBe('hidden')
    expect(hfTextBoxStyle({ ...fixed, autofit: true }, 'header', geom)!.overflow).toBeUndefined()
    expect(
      hfTextBoxStyle({ ...fixed, heightPx: undefined }, 'header', geom)!.overflow,
    ).toBeUndefined()
  })

  it('sizes an unwrapped autofit box to its text and centers it in the margin band', () => {
    const box: HfTextBox = {
      id: 9,
      widthPx: 192,
      nowrap: true,
      autofit: true,
      posHRel: 'margin',
      posH: 'center',
      posVRel: 'paragraph',
      posYPx: 0,
      anchorPara: 0,
    }
    const el = strip([{ ...line('anchor'), indentLeft: -1260 }, boxed('Label', box)])
    const host = el.querySelector<HTMLElement>('.page-hf-anchor > .page-hf-textbox')!
    expect(host.style.width).toBe('max-content')
    // The host starts 84px before the margin. The shape centers on the 624px band.
    expect(host.style.left).toBe('396px')
    expect(host.style.transform).toContain('-50%')
    for (const fixed of [
      { ...box, nowrap: false },
      { ...box, autofit: false },
    ]) {
      expect(hfTextBoxStyle(fixed, 'header', geom)!.width).toBe('192px')
    }
  })

  it('keeps the authored tab band when a later box paragraph has a right-aligned page field', () => {
    const box: HfTextBox = {
      id: 11,
      widthPx: 240,
      nowrap: true,
      autofit: true,
      posHRel: 'margin',
      posH: 'center',
      posVRel: 'paragraph',
      posYPx: 0,
    }
    const el = strip([
      boxed('First line', box),
      { ...boxed(`Label\tPage ${PAGE_MARK}`, box), ptabAligns: ['right'] },
    ])
    const host = el.querySelector<HTMLElement>('.page-hf-textbox')!
    const field = host.querySelector<HTMLElement>('.page-hf-tabseg-right')!
    expect(field.textContent).toBe('Page 7')
    expect(field.style.left).toBe('100%')
    expect(host.style.width).toBe('240px')
    expect(host.style.left).toBe('192px')
  })

  it('uses the physical left indent of RTL hosts and the rendered origin of tabbed hosts', () => {
    const box: HfTextBox = {
      id: 10,
      posHRel: 'margin',
      posXPx: 20,
      posVRel: 'paragraph',
      posYPx: 0,
      anchorPara: 0,
    }
    const anchor = { ...line('anchor'), bidi: true, indentLeft: 450, indentRight: 150 }
    const left = (para: HfParagraph) =>
      strip([para, boxed('Label', box)]).querySelector<HTMLElement>('.page-hf-textbox')!.style.left
    expect(left(anchor)).toBe('10px')
    expect(left({ ...anchor, ...line('left\tright') })).toBe('20px')
  })

  it('keeps a wrap="none" label on one line and page-aligns against the paper', () => {
    const style = hfTextBoxStyle(
      {
        id: 4,
        widthPx: 287,
        posH: 'left',
        posHRel: 'page',
        posV: 'bottom',
        posVRel: 'page',
        nowrap: true,
      },
      'footer',
      geom,
    )!
    expect(hfTextBoxClass({ id: 4, nowrap: true })).toBe('page-hf-textbox page-hf-nowrap')
    expect(hfTextBoxClass({ id: 4 })).toBe('page-hf-textbox')
    const el = strip([
      boxed('One line label', {
        id: 6,
        posH: 'left',
        posHRel: 'page',
        posV: 'bottom',
        posVRel: 'page',
        nowrap: true,
      }),
    ])
    expect(el.querySelector('.page-hf-textbox')!.classList.contains('page-hf-nowrap')).toBe(true)
    // page-relative left: the paper edge, 96px left of the strip
    expect(style.left).toBe('-96px')
    // page-relative bottom: the box bottom on the paper edge (footerDist below the strip bottom)
    expect(style.bottom).toBe(`${-geom.footerDist}px`)
  })

  it('a box without a shared paragraph stays on the strip', () => {
    const el = strip([
      boxed('Classified', {
        id: 5,
        posH: 'left',
        posHRel: 'page',
        posV: 'bottom',
        posVRel: 'page',
      }),
    ])
    expect(el.querySelectorAll(':scope > .page-hf-textbox')).toHaveLength(1)
    expect(el.querySelectorAll('.page-hf-anchor')).toHaveLength(0)
  })

  it('a turned, stroked box renders its rotation and outline', () => {
    const style = hfTextBoxStyle(
      {
        id: 6,
        widthPx: 248,
        heightPx: 40,
        posH: 'left',
        posHRel: 'page',
        posV: 'bottom',
        posVRel: 'page',
        rotDeg: 45,
        borderWidthPx: 4,
        borderColor: 'C00000',
      },
      'footer',
      geom,
    )!
    // rotation rides the same transform as the anchor-point translate (which
    // composes first, so bottom-pinned placement stays axis-aligned)
    expect(style.transform).toMatch(/rotate\(45deg\)$/)
    expect(style.border).toBe('4px solid #C00000')
    expect(style.boxSizing).toBe('border-box')
    // a straight, unstroked box stays bare (the pre-existing rendering)
    const plain = hfTextBoxStyle(
      {
        id: 7,
        posH: 'left',
        posHRel: 'page',
        posV: 'bottom',
        posVRel: 'page',
      },
      'footer',
      geom,
    )!
    expect(plain.transform).toBeUndefined()
    expect(plain.border).toBeUndefined()
  })
})
