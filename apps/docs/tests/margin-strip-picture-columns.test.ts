import { describe, expect, it } from 'vitest'
import { marginStripPictureX, pinMarginStripPictures } from '../src/renderer/editor/pagination-gaps'
import { blockPictureOverlayHtml } from '../src/renderer/preview-canvas-snapshot'

const rect = (top: number, left: number, height: number, width: number): DOMRect =>
  ({ top, left, height, width, bottom: top + height, right: left + width }) as DOMRect

// Letter page: 816 px paper, 96 px side margins, two 288 px columns 48 px apart
const TEXT_W = 624
const COL2 = 336

function picture(data: Record<string, string>, leftPx: number): HTMLElement {
  const el = document.createElement('div')
  el.className = 'doc-protected doc-protected-image img-wrap-square-left'
  Object.assign(el.dataset, data)
  el.style.setProperty('--doc-margin-left', '96px')
  el.style.setProperty('--doc-margin-right', '96px')
  const wrap = document.createElement('span')
  wrap.className = 'doc-img-wrap'
  wrap.getBoundingClientRect = () =>
    rect(200, leftPx - (parseFloat(el.dataset.pagePinDx ?? '') || 0), 32, 37.3)
  el.appendChild(wrap)
  return el
}

function paperOf(width: number, ...kids: HTMLElement[]): HTMLElement {
  const pm = document.createElement('div')
  pm.style.paddingLeft = '96px'
  Object.defineProperty(pm, 'offsetWidth', { value: width })
  pm.getBoundingClientRect = () => rect(0, 0, 3000, width)
  pm.append(...kids)
  return pm
}
const paper = (...kids: HTMLElement[]): HTMLElement => paperOf(816, ...kids)

describe('marginStripPictureX (genoffice#2994)', () => {
  const at = (data: Record<string, string>) => marginStripPictureX(picture(data, 0), TEXT_W)

  it('reads a picture wholly in the left or the right margin', () => {
    expect(at({ pagePinX: '-69.3', pagePinW: '37.3' })).toBeCloseTo(-69.3)
    expect(at({ pagePinX: '637.3', pagePinW: '53.3' })).toBeCloseTo(637.3)
  })

  it('measures a page-relative offset from the paper edge', () => {
    expect(at({ pagePinX: '26.7', pagePinW: '37.3', pagePinFrom: 'page' })).toBeCloseTo(-69.3)
    expect(at({ pagePinX: '200', pagePinW: '37.3', pagePinFrom: 'page' })).toBeNull()
  })

  it('leaves a picture that meets the text area to its column', () => {
    expect(at({ pagePinX: '133.3', pagePinW: '45.3' })).toBeNull()
    expect(at({ pagePinX: '-20', pagePinW: '37.3' })).toBeNull()
    expect(at({ pagePinX: '600', pagePinW: '37.3' })).toBeNull()
    expect(at({})).toBeNull()
  })
})

describe('pinMarginStripPictures (genoffice#2994)', () => {
  it('moves a left-margin picture anchored in the second column back by the column offset', () => {
    const el = picture({ pagePinX: '-69.3', pagePinW: '37.3' }, 96 + COL2 - 69.3)
    const pm = paper(el)
    pinMarginStripPictures(pm, 1)
    expect(el.style.getPropertyValue('--page-pin-dx')).toBe('336.0px')
    // the translate is applied now: a second pass measures the same landing
    pinMarginStripPictures(pm, 1)
    expect(el.style.getPropertyValue('--page-pin-dx')).toBe('336.0px')
  })

  it('measures against a page centred on a wider shared paper', () => {
    const el = picture({ pagePinX: '-69.3', pagePinW: '37.3' }, 96 + 50 + COL2 - 69.3)
    el.style.setProperty('--page-cx', '50px')
    pinMarginStripPictures(paperOf(916, el), 1)
    expect(el.style.getPropertyValue('--page-pin-dx')).toBe('336.0px')
  })

  it('counts the centred page offset once on a later page', () => {
    const el = picture({ pagePinX: '-69.3', pagePinW: '37.3' }, 96 + 50 + COL2 - 69.3)
    el.style.setProperty('--page-cx', '50px')
    const gap = document.createElement('div')
    gap.className = 'page-gap'
    gap.style.setProperty('--gap-ml', '146px')
    gap.getBoundingClientRect = () => rect(100, 0, 50, 916)
    pinMarginStripPictures(paperOf(916, gap, el), 1)
    expect(el.style.getPropertyValue('--page-pin-dx')).toBe('336.0px')
  })

  it('moves a right-margin picture floated at its column edge out to the page margin', () => {
    // first column: the right float hangs one page margin past the column's right edge
    const el = picture({ pagePinX: '637.3', pagePinW: '37.3' }, 96 + 288 + 96 - 37.3)
    pinMarginStripPictures(paper(el), 1)
    expect(parseFloat(el.style.getPropertyValue('--page-pin-dx'))).toBeCloseTo(-290.6, 1)
  })

  it('leaves a picture already at its page position, or one over the text, alone', () => {
    const inPlace = picture({ pagePinX: '-69.3', pagePinW: '37.3' }, 96 - 69.3)
    const overText = picture({ pagePinX: '133.3', pagePinW: '37.3' }, 96 + COL2 + 133.3)
    pinMarginStripPictures(paper(inPlace, overText), 1)
    expect(inPlace.dataset.pagePinDx).toBeUndefined()
    expect(overText.dataset.pagePinDx).toBeUndefined()
  })

  it('drops the shift once the anchor is back in the first column', () => {
    let left = 96 + COL2 - 69.3
    const el = picture({ pagePinX: '-69.3', pagePinW: '37.3' }, 0)
    const wrap = el.firstElementChild as HTMLElement
    wrap.getBoundingClientRect = () =>
      rect(200, left - (parseFloat(el.dataset.pagePinDx ?? '') || 0), 32, 37.3)
    const pm = paper(el)
    pinMarginStripPictures(pm, 1)
    expect(el.dataset.pagePinDx).toBeDefined()
    left = 96 - 69.3
    pinMarginStripPictures(pm, 1)
    expect(el.dataset.pagePinDx).toBeUndefined()
    expect(el.style.getPropertyValue('--page-pin-dx')).toBe('')
  })

  it('skips pictures inside table cells', () => {
    const el = picture({ pagePinX: '-69.3', pagePinW: '37.3' }, 96 + COL2 - 69.3)
    const cell = document.createElement('div')
    cell.appendChild(el)
    pinMarginStripPictures(paper(cell), 1)
    expect(el.dataset.pagePinDx).toBeUndefined()
  })
})

describe('blockPictureOverlayHtml (genoffice#2994)', () => {
  it('keeps the drawing only, sized without its column', () => {
    const wrap = document.createElement('span')
    wrap.className = 'doc-img-wrap'
    wrap.setAttribute('style', 'display:inline-block;margin-top:-12px')
    wrap.innerHTML =
      '<img class="doc-protected-img" style="width:37px;height:auto"><span class="box-resize-handle"></span>'
    const host = document.createElement('div')
    host.innerHTML = blockPictureOverlayHtml(wrap)
    const copy = host.firstElementChild as HTMLElement
    expect(copy.children).toHaveLength(1)
    expect(copy.style.display).toBe('block')
    expect(copy.style.marginTop).toBe('0px')
    expect((copy.firstElementChild as HTMLElement).style.maxWidth).toBe('none')
    expect(wrap.children).toHaveLength(2)
  })
})
