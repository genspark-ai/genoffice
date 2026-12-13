import { createElement } from 'react'
import { renderToStaticMarkup } from 'react-dom/server'
import { describe, expect, it } from 'vitest'
import { ShapeView } from '../src/renderer/ShapeView'
import type { Shape } from '../src/shared/board'

describe('Object drawing', () => {
  it('shows the own-colour parts of a hollow object at the opacity the object carries', () => {
    const shape = {
      id: 'a',
      type: 'rectangle',
      x: 0,
      y: 0,
      width: 100,
      height: 100,
      color: '#ffffff',
      text: '',
      noFill: true,
      fillOpacity: 0.4,
      outline: [
        { d: 'M0 0L1 0L1 1Z', fill: '#ff0000' },
        { d: 'M0 0L1 1L0 1Z', fill: '#00ff00', opacity: 0.7 },
        { d: 'M0 0L1 1Z', fill: 'none' },
      ],
    } as Shape
    const svg = renderToStaticMarkup(
      createElement('svg', null, createElement(ShapeView, { shape })),
    )
    const shares = [...svg.matchAll(/<path[^>]*>/g)].map(
      ([path]) => /fill-opacity="([^"]+)"/.exec(path)?.[1],
    )
    expect(shares).toEqual(['0.4', '0.7', undefined])
  })
})
