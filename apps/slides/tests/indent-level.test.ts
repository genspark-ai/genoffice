import { describe, expect, it } from 'vitest'
import { shiftIndentLevel, tabTypesCharacter } from '../src/renderer/indent-level'

function editor(): { root: HTMLElement; paras: HTMLElement[] } {
  const root = document.createElement('div')
  root.innerHTML = '<div>one</div><div>two</div><div>three</div>'
  document.body.appendChild(root)
  return { root, paras: Array.from(root.querySelectorAll('div')) }
}

function rangeOver(from: Node, to: Node): Range {
  const r = document.createRange()
  r.setStart(from.firstChild!, 1)
  r.setEnd(to.firstChild!, 1)
  return r
}

describe('Tab / Shift+Tab list level in the text edit', () => {
  it('Tab demotes the caret paragraph only', () => {
    const { root, paras } = editor()
    shiftIndentLevel(root, rangeOver(paras[1]!, paras[1]!), 1)
    expect(paras.map((p) => p.dataset.level)).toEqual([undefined, '1', undefined])
    expect(paras[1]!.style.marginInlineStart).toBe('24px')
  })

  it('Tab demotes every paragraph the selection touches', () => {
    const { root, paras } = editor()
    shiftIndentLevel(root, rangeOver(paras[0]!, paras[1]!), 1)
    expect(paras.map((p) => p.dataset.level)).toEqual(['1', '1', undefined])
  })

  it('a selection that ends at the start of the next paragraph leaves that paragraph alone', () => {
    const { root, paras } = editor()
    for (const end of [paras[1]!, paras[1]!.firstChild!]) {
      const r = document.createRange()
      r.setStart(paras[0]!.firstChild!, 0)
      r.setEnd(end, 0)
      shiftIndentLevel(root, r, 1)
    }
    expect(paras.map((p) => p.dataset.level)).toEqual(['2', undefined, undefined])
  })

  it('a selection that runs into an empty last paragraph changes it too', () => {
    const root = document.createElement('div')
    root.innerHTML = '<div>one</div><div><br></div>'
    document.body.appendChild(root)
    const paras = Array.from(root.querySelectorAll('div'))
    const r = document.createRange()
    r.setStart(paras[0]!.firstChild!, 0)
    r.setEnd(paras[1]!, 0)
    shiftIndentLevel(root, r, 1)
    expect(paras.map((p) => p.dataset.level)).toEqual(['1', '1'])
  })

  it('Shift+Tab promotes and stops at the top level; Tab stops at level 8', () => {
    const { root, paras } = editor()
    const r = rangeOver(paras[0]!, paras[0]!)
    shiftIndentLevel(root, r, 1)
    shiftIndentLevel(root, r, -1)
    shiftIndentLevel(root, r, -1)
    expect(paras[0]!.dataset.level).toBeUndefined()
    expect(paras[0]!.style.marginInlineStart).toBe('')
    for (let i = 0; i < 12; i++) shiftIndentLevel(root, r, 1)
    expect(paras[0]!.dataset.level).toBe('8')
  })
})

describe('Tab inside a paragraph types a tab', () => {
  const caret = (node: Node, offset: number): Range => {
    const r = document.createRange()
    r.setStart(node, offset)
    r.collapse(true)
    return r
  }

  it('the caret inside a paragraph types a tab, in a list too', () => {
    const { root, paras } = editor()
    expect(tabTypesCharacter(root, caret(paras[1]!.firstChild!, 2), false)).toBe(true)
    expect(tabTypesCharacter(root, caret(paras[1]!.firstChild!, 2), true)).toBe(true)
    paras[2]!.dataset.hadBullet = 'char'
    expect(tabTypesCharacter(root, caret(paras[2]!.firstChild!, 5), false)).toBe(true)
  })

  it('the caret at the start types a tab in plain text and moves the level of a list item', () => {
    const { root, paras } = editor()
    expect(tabTypesCharacter(root, caret(paras[0]!.firstChild!, 0), false)).toBe(true)
    expect(tabTypesCharacter(root, caret(paras[0]!, 0), false)).toBe(true)
    expect(tabTypesCharacter(root, caret(paras[0]!.firstChild!, 0), true)).toBe(false)
    paras[1]!.dataset.hadBullet = 'char'
    expect(tabTypesCharacter(root, caret(paras[1]!.firstChild!, 0), false)).toBe(false)
    paras[1]!.dataset.bullet = 'none'
    expect(tabTypesCharacter(root, caret(paras[1]!.firstChild!, 0), false)).toBe(true)
    paras[2]!.dataset.level = '1'
    expect(tabTypesCharacter(root, caret(paras[2]!.firstChild!, 0), false)).toBe(false)
  })

  it('a selection moves the level', () => {
    const { root, paras } = editor()
    expect(tabTypesCharacter(root, rangeOver(paras[0]!, paras[1]!), false)).toBe(false)
    expect(tabTypesCharacter(root, null, false)).toBe(false)
  })
})
