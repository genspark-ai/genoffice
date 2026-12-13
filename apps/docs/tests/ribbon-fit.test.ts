import { describe, expect, it } from 'vitest'
import { fitSteps } from '../src/renderer/components/ribbon-fit'

describe('fitSteps', () => {
  const stack = (name: string, data: Record<string, string> = {}) => {
    const el = document.createElement('div')
    el.id = name
    Object.assign(el.dataset, data)
    return el
  }
  const names = (stacks: HTMLElement[]) => fitSteps(stacks).map((s) => `${s.el.id}>${s.to}`)

  it('takes the ranked stacks first, then the rest from the right', () => {
    const stacks = [
      stack('pages'),
      stack('links'),
      stack('text', { collapse: '1' }),
      stack('symbols'),
    ]
    expect(names(stacks)).toEqual(['text>icons', 'symbols>icons', 'links>icons', 'pages>icons'])
  })

  it('folds buttons into a stack before any stack of that rank loses its captions', () => {
    const stacks = [
      stack('pages', { wide: '2' }),
      stack('links', { wide: '1' }),
      stack('text', { collapse: '2' }),
    ]
    expect(names(stacks)).toEqual([
      'links>stack',
      'pages>stack',
      'text>icons',
      'links>icons',
      'pages>icons',
    ])
  })

  it('a stack is a stack before it is icons, whatever its ranks say', () => {
    expect(names([stack('proofing', { wide: '3', collapse: '1' })])).toEqual([
      'proofing>stack',
      'proofing>icons',
    ])
  })

  it('buttons with one rank for both steps go straight to icons, after the stacks of that rank', () => {
    const els = [
      stack('proofing', { wide: '1', collapse: '2' }),
      stack('changes', { wide: '1', collapse: '1' }),
    ]
    expect(names(els)).toEqual(['proofing>stack', 'changes>icons', 'proofing>icons'])
  })

  it('every small caption goes before the first big one, whatever the ranks say', () => {
    const els = [
      stack('rotate', { icon: '1' }),
      stack('hyphenation', { collapse: '2' }),
      stack('tracking'),
      stack('arrange', { tight: '1' }),
    ]
    expect(names(els)).toEqual([
      'hyphenation>icons',
      'tracking>icons',
      'arrange>tight',
      'rotate>icon',
    ])
  })

  it('big buttons and groups give up their captions in rank order', () => {
    const els = [
      stack('pane', { icon: '1002' }),
      stack('paragraph', { tight: '1001' }),
      stack('rotate', { icon: '1' }),
    ]
    expect(names(els)).toEqual(['rotate>icon', 'paragraph>tight', 'pane>icon'])
  })
})
