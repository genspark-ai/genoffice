/**
 * A picture alone in a paragraph of a header or footer is drawn on a line of
 * its own where that paragraph stands among the lines of text, half a pixel
 * taller than the picture, with the paragraph's own spacing.
 */
import { describe, expect, it } from 'vitest'
import type { HfImage, HfParagraph, SectionSettings } from '@genoffice/docx-engine'
import {
  HF_PICTURE_LINE_EXTRA_PX,
  hfFlowSpacingPx,
  hfPictureLineHeightPx,
  hfPictureLines,
  hfStripGeom,
  makeGapHfEl,
} from '../src/renderer/editor/hf-dom'
import { estimateHfHeight } from '../src/renderer/line-metrics'

const set = {
  pageWidth: 12240,
  pageHeight: 15840,
  marginLeft: 1440,
  marginRight: 1440,
  marginTop: 1440,
  marginBottom: 1440,
  headerDist: 720,
  footerDist: 720,
} as SectionSettings
const geom = hfStripGeom(set)
const para = (text: string): HfParagraph => ({ runs: [{ text }], spaceAfter: 120 })
const PARAS = [para('Line above'), para('Line under')]
const picture = (line?: HfImage['line'], more: Partial<HfImage> = {}): HfImage => ({
  dataUrl: 'data:image/png;base64,AA==',
  widthPx: 160,
  heightPx: 80,
  ...(line ? { line } : {}),
  ...more,
})
const strip = (images: HfImage[], paras = PARAS) =>
  makeGapHfEl({ kind: 'header', value: { text: '', paras }, images, pageNo: 1, pageTotal: 1, geom })
const kinds = (el: HTMLElement) =>
  Array.from(el.children).map((c) =>
    c.classList.contains('page-hf-picture-line')
      ? `pictures ${c.children.length}`
      : c.classList.contains('page-hf-images')
        ? `loose ${c.children.length}`
        : (c.textContent ?? ''),
  )

describe('pictures on lines of their own in a strip', () => {
  it('stand where their paragraphs stand among the lines of text', () => {
    const between = picture({ n: 0, before: 1, spaceAfter: 120 })
    expect(kinds(strip([between]))).toEqual(['Line above', 'pictures 1', 'Line under'])
    const first = picture({ n: 0, before: 0 })
    const pair = [picture({ n: 1, before: 2 }), picture({ n: 1, before: 2 })]
    expect(kinds(strip([first, ...pair]))).toEqual([
      'pictures 1',
      'Line above',
      'Line under',
      'pictures 2',
    ])
    // one that tells no line is drawn above the paragraphs, as before
    expect(kinds(strip([picture()]))).toEqual(['loose 1', 'Line above', 'Line under'])
  })

  it('take part in the spacing of the paragraphs like a paragraph of their own', () => {
    const { lines } = hfPictureLines([
      picture({ n: 0, before: 1, spaceBefore: 60, spaceAfter: 240 }),
    ])
    const flow = hfFlowSpacingPx(PARAS, lines)
    // the line takes the after of the paragraph above and its own before; the
    // paragraph under it takes the line's after; the last keeps its own
    expect(flow.lines).toEqual([{ top: (120 + 60) / 15 }])
    expect(flow.paras).toEqual([{}, { top: 240 / 15, bottom: 120 / 15 }])
    const el = strip([picture({ n: 0, before: 1, spaceBefore: 60, spaceAfter: 240 })])
    const line = el.querySelector<HTMLElement>('.page-hf-picture-line')!
    expect(line.style.marginTop).toBe('12px')
    // without picture lines the paragraphs stack as they did
    expect(hfFlowSpacingPx(PARAS, []).paras).toEqual([{}, { top: 8, bottom: 8 }])
  })

  it('are as tall as their tallest picture and half a pixel, turned ones by the box they cover', () => {
    expect(hfPictureLineHeightPx([picture(), picture(undefined, { heightPx: 40 })])).toBe(
      80 + HF_PICTURE_LINE_EXTRA_PX,
    )
    const turned = 160 * Math.sin((37 * Math.PI) / 180) + 80 * Math.cos((37 * Math.PI) / 180)
    expect(hfPictureLineHeightPx([picture(undefined, { rotationDeg: 37 })])).toBeCloseTo(
      turned + HF_PICTURE_LINE_EXTRA_PX,
      5,
    )
  })

  it('reserve their line and its spacing where no page is laid out', () => {
    const part = { text: '', paras: PARAS }
    const bare = estimateHfHeight(part, 624, [])
    const loose = estimateHfHeight(part, 624, [picture()])
    expect(loose - bare).toBeCloseTo(80, 5)
    const line = { n: 0, before: 1, spaceBefore: 60, spaceAfter: 120 }
    expect(estimateHfHeight(part, 624, [picture(line)]) - bare).toBeCloseTo(80 + 0.5 + 180 / 15, 5)
    // two lines of pictures are two lines of height; two pictures of one line are one
    const two = [picture({ n: 0, before: 0 }), picture({ n: 1, before: 1 })]
    expect(estimateHfHeight(part, 624, two) - bare).toBeCloseTo(2 * 80.5, 5)
    const pair = [picture({ n: 0, before: 0 }), picture({ n: 0, before: 0 })]
    expect(estimateHfHeight(part, 624, pair) - bare).toBeCloseTo(80.5, 5)
  })
})
