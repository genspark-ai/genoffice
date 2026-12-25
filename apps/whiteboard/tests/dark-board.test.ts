// @vitest-environment jsdom
import { createElement } from 'react'
import { renderToStaticMarkup } from 'react-dom/server'
import { beforeEach, describe, expect, it } from 'vitest'
import { ShapeView } from '../src/renderer/ShapeView'
import {
  DARK_BOARD_KEY,
  resolveDarkBoard,
  writeDarkBoardPref,
} from '../src/renderer/dark-board-pref'
import { authoredCopy } from '../src/renderer/picture'
import type { Shape } from '../src/shared/board'

const box = { id: 'a', x: 0, y: 0, width: 100, height: 60 }
const draw = (shape: Shape) =>
  renderToStaticMarkup(createElement('svg', null, createElement(ShapeView, { shape })))

describe('Dark board', () => {
  it('keeps the authored colours as the attributes and carries their twins beside them', () => {
    const svg = draw({
      ...box,
      type: 'rectangle',
      color: '#ffffff',
      stroke: '#000000',
      text: 'a',
      textColor: '#253247',
    } as Shape)
    const rect = /<rect[^>]*>/.exec(svg)![0]
    expect(rect).toContain('fill="#ffffff"')
    expect(rect).toContain('stroke="#000000"')
    expect(rect).toContain('data-dk="fs"')
    expect(rect).toContain('--dk-f:#1e1e1e')
    expect(rect).toContain('--dk-s:#ffffff')
    const text = /<text[^>]*>/.exec(svg)![0]
    expect(text).toContain('fill="#253247"')
    expect(text).toContain('data-dk="f"')
  })

  it('gives a hollow object no fill twin, and a graded one its twins on the stops', () => {
    const hollow = draw({
      ...box,
      type: 'ellipse',
      color: '#ff0000',
      text: '',
      noFill: true,
    } as Shape)
    expect(/<ellipse[^>]*>/.exec(hollow)![0]).toContain('data-dk="s"')
    const graded = draw({
      ...box,
      type: 'ellipse',
      color: '#ff0000',
      text: '',
      gradient: {
        kind: 'linear',
        angle: 0,
        stops: [
          { offset: 0, color: '#ffffff' },
          { offset: 1, color: '#000000' },
        ],
      },
    } as Shape)
    expect(/<ellipse[^>]*>/.exec(graded)![0]).toContain('data-dk="s"')
    const stops = [...graded.matchAll(/<stop[^>]*>/g)].map(([stop]) => stop)
    expect(stops[0]).toContain('stop-color="#ffffff"')
    expect(stops[0]).toContain('--dk-f:#1e1e1e')
    expect(stops[1]).toContain('--dk-f:#ffffff')
  })

  it('leaves the twins out of a picture of the board', () => {
    const host = document.createElement('div')
    host.innerHTML = draw({ ...box, type: 'note', color: '#fef08a', text: 'a' } as Shape)
    const drawn = host.querySelector('[data-shape]')!
    expect(drawn.querySelector('[data-dk]')).not.toBeNull()
    const copy = authoredCopy(drawn)
    expect(copy.outerHTML).not.toMatch(/data-dk|--dk-|style=/)
    expect(copy.outerHTML).toContain('fill="#fef08a"')
    expect(drawn.querySelector('[data-dk]')).not.toBeNull()
  })
})

describe('Dark board preference', () => {
  beforeEach(() => localStorage.removeItem(DARK_BOARD_KEY))

  it('is on where the page theme is dark until it is switched off', () => {
    expect(resolveDarkBoard(true)).toBe(true)
    writeDarkBoardPref(false)
    expect(resolveDarkBoard(true)).toBe(false)
  })

  it('never darkens the board where the page theme is light, whatever was stored', () => {
    writeDarkBoardPref(true)
    expect(resolveDarkBoard(false)).toBe(false)
  })
})
