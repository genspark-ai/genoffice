/**
 * Double-click selects Word's unit: the word plus its trailing spaces, so a
 * double-click inside a fill-in blank of spaces never selects the spaces alone.
 */
import { describe, expect, it } from 'vitest'
import {
  pressOfClick,
  releaseAnsweredByEditor,
  wordUnitAt,
} from '../src/renderer/editor/dblclick-word'

const unit = (text: string, index: number) => {
  const r = wordUnitAt(text, index)
  return r && text.slice(r[0], r[1])
}

describe('wordUnitAt', () => {
  const blank =
    '\u7532\u65b9\uff1a                           \u4ee5\u4e0b\u7b80\u79f0\uff08\u201c\u7532\u65b9\u201d\uff09'

  it('takes the preceding punctuation with the whole space run', () => {
    expect(unit(blank, 3)).toBe('\uff1a' + ' '.repeat(27))
    expect(unit(blank, 20)).toBe('\uff1a' + ' '.repeat(27))
    expect(unit(blank, 29)).toBe('\uff1a' + ' '.repeat(27))
  })

  it('attaches trailing spaces to a Latin word and stops before the next word', () => {
    expect(unit('name: dddd            \u4ee5\u4e0b', 8)).toBe('dddd            ')
    expect(unit('name: dddd            \u4ee5\u4e0b', 15)).toBe('dddd            ')
    expect(unit('name: dddd            \u4ee5\u4e0b', 0)).toBe('name')
  })

  it('leaves leading spaces as their own unit and skips inline leaves', () => {
    expect(unit('   abc', 1)).toBe('   ')
    expect(unit('a\ufffc  b', 1)).toBeNull()
    expect(unit('a\ufffc  b', 2)).toBe('  ')
  })
})

describe('releaseAnsweredByEditor', () => {
  const press = (detail: number, defaultPrevented: boolean, button = 0) => ({
    detail,
    button,
    defaultPrevented,
  })
  const release = { button: 0 }

  it('takes the release of a double or triple click whose press the editor answered', () => {
    expect(releaseAnsweredByEditor(press(2, true), release)).toBe(true)
    expect(releaseAnsweredByEditor(press(3, true), release)).toBe(true)
  })

  it('leaves the release to the browser when the browser handled the press', () => {
    expect(releaseAnsweredByEditor(press(2, false), release)).toBe(false)
    expect(releaseAnsweredByEditor(press(3, false), release)).toBe(false)
  })

  it('leaves a single click alone, answered or not: its release is where a click is handled', () => {
    expect(releaseAnsweredByEditor(press(1, true), release)).toBe(false)
    expect(releaseAnsweredByEditor(press(1, false), release)).toBe(false)
  })

  it('only pairs a main-button press with a main-button release', () => {
    expect(releaseAnsweredByEditor(press(2, true, 2), release)).toBe(false)
    expect(releaseAnsweredByEditor(press(2, true), { button: 1 })).toBe(false)
    expect(releaseAnsweredByEditor(null, release)).toBe(false)
  })
})

describe('pressOfClick', () => {
  const editor = {}
  const elsewhere = {}
  const click = () => pressOfClick((target) => target === editor)
  const press = (target: object, detail: number, defaultPrevented: boolean, button = 0) =>
    ({ target, detail, button, defaultPrevented }) as never
  const release = (button = 0) => ({ button })

  it('answers the release of a double click whose press the editor answered', () => {
    const c = click()
    c.pressed(press(editor, 2, true))
    expect(c.answered(release())).toBe(true)
  })

  it('forgets a press let go outside the editor: a later release on the editor is not its own', () => {
    const c = click()
    c.pressed(press(editor, 2, true))
    c.released(release())
    expect(c.answered(release())).toBe(false)
  })

  it('forgets it when the next press is somewhere else, even if no release was seen', () => {
    const c = click()
    c.pressed(press(editor, 3, true))
    c.pressed(press(elsewhere, 1, false))
    expect(c.answered(release())).toBe(false)
  })

  it('follows the main button only: another button pressed and let go meanwhile changes nothing', () => {
    const c = click()
    c.pressed(press(editor, 2, true))
    c.pressed(press(editor, 1, false, 2))
    c.released(release(2))
    expect(c.answered(release())).toBe(true)
    expect(c.answered(release(2))).toBe(false)
  })
})
