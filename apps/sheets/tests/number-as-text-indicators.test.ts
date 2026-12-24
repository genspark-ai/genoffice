import { describe, expect, it } from 'vitest'

import {
  NumberAsTextIgnores,
  numberTextCardPlace,
  numberTextConversion,
} from '../src/renderer/number-as-text-indicators'

describe('numberTextConversion', () => {
  it('leaves plain digits to the text-to-number command', () => {
    expect(numberTextConversion('123')).toEqual({ plain: true })
    expect(numberTextConversion(123)).toEqual({ plain: true })
    expect(numberTextConversion('-4.5')).toEqual({ plain: true })
  })

  it('reads formatted numeric text the way typing it would', () => {
    expect(numberTextConversion('20%')).toEqual({ plain: false, value: 0.2, pattern: '0%' })
    expect(numberTextConversion('1,234.56')).toEqual({
      plain: false,
      value: 1234.56,
      pattern: '#,##0.00',
    })
  })

  it('has nothing to offer for words, booleans and blanks', () => {
    expect(numberTextConversion('abc')).toBeNull()
    expect(numberTextConversion(true)).toBeNull()
    expect(numberTextConversion('')).toBeNull()
    expect(numberTextConversion(null)).toBeNull()
    expect(numberTextConversion(undefined)).toBeNull()
  })
})

describe('NumberAsTextIgnores', () => {
  it('ignores a cell for the value it held, per unit and sheet', () => {
    const ignores = new NumberAsTextIgnores()
    ignores.add('u', 's', 1, 2, '123')
    expect(ignores.has('u', 's', 1, 2, '123')).toBe(true)
    expect(ignores.has('u', 's', 1, 2, '456')).toBe(false)
    expect(ignores.has('u', 'other', 1, 2, '123')).toBe(false)
    expect(ignores.has('v', 's', 1, 2, '123')).toBe(false)
  })

  it('follows cells through a row insert without mixing neighbours up', () => {
    const ignores = new NumberAsTextIgnores()
    const upper = ignores.add('u', 's', 5, 0, '10')
    const lower = ignores.add('u', 's', 6, 0, '20')
    ignores.relocate(upper, { row: 6, col: 0 })
    ignores.relocate(lower, { row: 7, col: 0 })
    expect(ignores.has('u', 's', 5, 0, '10')).toBe(false)
    expect(ignores.has('u', 's', 6, 0, '10')).toBe(true)
    expect(ignores.has('u', 's', 7, 0, '20')).toBe(true)
  })

  it('drops a deleted cell and a closed workbook', () => {
    const ignores = new NumberAsTextIgnores()
    const gone = ignores.add('u', 's', 1, 1, '1')
    ignores.add('u', 's', 2, 2, '2')
    const kept = ignores.add('v', 's', 3, 3, '3')
    ignores.relocate(gone, null)
    expect(ignores.includes(gone)).toBe(false)
    expect(ignores.has('u', 's', 1, 1, '1')).toBe(false)
    ignores.removeUnit('u')
    expect(ignores.has('u', 's', 2, 2, '2')).toBe(false)
    expect(ignores.includes(kept)).toBe(true)
    expect(ignores.size).toBe(1)
  })

  it('re-ignoring a cell replaces its earlier entry', () => {
    const ignores = new NumberAsTextIgnores()
    const first = ignores.add('u', 's', 1, 1, '1')
    ignores.add('u', 's', 1, 1, '9')
    expect(ignores.includes(first)).toBe(false)
    expect(ignores.has('u', 's', 1, 1, '9')).toBe(true)
    expect(ignores.size).toBe(1)
  })
})

describe('numberTextCardPlace', () => {
  const [width, height] = [1200, 800]

  it('opens below the pointer when it is the only card', () => {
    expect(numberTextCardPlace(400, 300, false, width, height)).toEqual({ left: 414, top: 314 })
  })

  it('opens above the pointer when a comment card sits below it', () => {
    expect(numberTextCardPlace(400, 300, true, width, height)).toEqual({ left: 414, bottom: 514 })
  })

  it('stays above a comment card the window bottom has pushed up', () => {
    const place = numberTextCardPlace(400, 780, true, width, height)
    expect(place).toEqual({ left: 414, bottom: 208 })
  })

  it('goes to the left of the pointer when there is no room above it', () => {
    const place = numberTextCardPlace(400, 100, true, width, height)
    expect(place).toEqual({ left: 122, top: 114 })
    expect(place.left + 264).toBeLessThanOrEqual(400 - 14)
  })

  it('goes past the comment card when the left has no room either', () => {
    expect(numberTextCardPlace(80, 100, true, width, height)).toEqual({ left: 382, top: 114 })
  })

  it('hides as little of the comment card as it can in a window too narrow for both', () => {
    expect(numberTextCardPlace(160, 100, true, 720, 600)).toEqual({ left: 456, top: 114 })
    expect(numberTextCardPlace(250, 100, true, 720, 600)).toEqual({ left: 0, top: 114 })
  })
})
