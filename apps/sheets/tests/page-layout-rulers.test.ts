// @vitest-environment jsdom
import { describe, expect, it } from 'vitest'

import { dressRulers } from '../src/renderer/PageLayoutView'

const BUILD = {
  paper: { widthIn: 8.5, heightIn: 11 },
  margins: { left: 0.75, right: 0.75, top: 1, bottom: 1 },
}

const labels = (page: HTMLElement): string[] =>
  [...page.querySelectorAll('.pl-ruler-h .pl-num')].map((label) => label.textContent ?? '')

describe('dressRulers', () => {
  it('redraws the rulers of a dressed page when the measurement unit changes', () => {
    const page = document.createElement('div')
    document.body.append(page)
    dressRulers(page, 'in', BUILD)
    const inches = labels(page)
    expect(inches.at(-1)).toBe('7')
    const drawn = page.querySelector('.pl-ruler-h')

    dressRulers(page, 'in', BUILD)
    expect(page.querySelector('.pl-ruler-h')).toBe(drawn)

    dressRulers(page, 'cm', BUILD)
    expect(page.querySelectorAll('.pl-ruler')).toHaveLength(2)
    expect(labels(page)).not.toEqual(inches)
    expect(labels(page).length).toBeGreaterThan(inches.length)
  })
})
