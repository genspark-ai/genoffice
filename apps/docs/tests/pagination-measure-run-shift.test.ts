import { describe, expect, it } from 'vitest'
import { exactLinePictureRect, unshiftRunRect } from '../src/renderer/pagination-measure'

function textIn(html: string): Node {
  const p = document.createElement('p')
  p.innerHTML = html
  document.body.appendChild(p)
  return p.querySelector('span')!.firstChild!
}

describe('unshiftRunRect', () => {
  it('moves a raised run rect back onto its baseline, scaled by the zoom', () => {
    const t = textIn('<span style="--doc-pos:9.75pt;vertical-align:13px">up</span>')
    const r = new DOMRect(0, 100, 50, 20)
    expect(unshiftRunRect(r, t, 1).y).toBe(113)
    expect(unshiftRunRect(r, t, 2).y).toBe(126)
  })

  it('reads the offset of a run on an exact line', () => {
    const t = textIn('<span style="--doc-pos:9.75pt;position:relative;top:-13px">up</span>')
    expect(unshiftRunRect(new DOMRect(0, 100, 50, 20), t, 1).y).toBe(113)
  })

  it('leaves unshifted runs alone and ignores the paragraph lead shift', () => {
    const t = textIn('<span>plain</span>')
    ;(t.parentElement!.parentElement as HTMLElement).style.cssText = 'position:relative;top:-4px'
    const r = new DOMRect(0, 100, 50, 20)
    expect(unshiftRunRect(r, t, 1)).toBe(r)
  })
})

describe('exactLinePictureRect', () => {
  function pictureIn(wrapStyle: string, imgStyle: string): Element {
    const p = document.createElement('p')
    p.style.lineHeight = '20px'
    p.innerHTML = `<span class="doc-inline-pic" style="${wrapStyle}"><img style="${imgStyle}"></span>`
    document.body.appendChild(p)
    return p.querySelector('img')!
  }

  it('keeps only the part of a cut picture inside its exact line, scaled by the zoom', () => {
    const im = pictureIn('--doc-pic-h:40px', 'clip-path:inset(24px 0px 0px)')
    const r = new DOMRect(0, 100, 40, 40)
    const one = exactLinePictureRect(r, im, 1)
    expect([one.top, one.bottom, one.height]).toEqual([124, 140, 16])
    const two = exactLinePictureRect(new DOMRect(0, 100, 80, 80), im, 2)
    expect([two.top, two.bottom]).toEqual([148, 180])
  })

  it('leaves a picture on its own line box alone', () => {
    const r = new DOMRect(0, 100, 40, 40)
    expect(exactLinePictureRect(r, pictureIn('', ''), 1)).toBe(r)
    expect(exactLinePictureRect(r, pictureIn('--doc-pic-h:40px', ''), 1)).toBe(r)
  })
})
