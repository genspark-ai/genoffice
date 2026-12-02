import { describe, expect, it } from 'vitest'
import type { SlideObjectRow } from '../src/shared/ipc'
import { ARRANGE_SECTIONS } from '../src/renderer/commands/arrange-menu'
import {
  committedName,
  hideAllTargets,
  selectionAfterRowClick,
} from '../src/renderer/selection-pane'
import { MENU_LAYOUT } from '../src/shared/menu-layout'

const row = (sourceId: string, hidden = false): SlideObjectRow => ({
  sourceId,
  name: `Object ${sourceId}`,
  hidden,
  kind: 'shape',
  locked: false,
})

describe('selection pane', () => {
  it('Hide All hides what still shows; once nothing shows it becomes Show All', () => {
    expect(hideAllTargets([row('a'), row('b', true), row('c')])).toEqual({
      hidden: true,
      sourceIds: ['a', 'c'],
    })
    expect(hideAllTargets([row('a', true), row('b', true)])).toEqual({
      hidden: false,
      sourceIds: ['a', 'b'],
    })
  })

  it('a click picks the row; Shift or the command key adds it or takes it out', () => {
    expect(selectionAfterRowClick(row('b'), ['a'], false)).toEqual(['b'])
    expect(selectionAfterRowClick(row('b'), ['a'], true)).toEqual(['a', 'b'])
    expect(selectionAfterRowClick(row('a'), ['a', 'b'], true)).toEqual(['b'])
  })

  it('a hidden row has nothing on the slide to select', () => {
    expect(selectionAfterRowClick(row('b', true), ['a'], false)).toEqual(['a'])
  })

  it('a rename commits a trimmed, changed, non-empty name only', () => {
    expect(committedName(row('a'), '  Logo ')).toBe('Logo')
    expect(committedName(row('a'), 'Object a')).toBeNull()
    expect(committedName(row('a'), '   ')).toBeNull()
  })

  it('sits last in the Arrange menu and in Home ▸ Arrange', () => {
    const arrange = MENU_LAYOUT.find((top) => top.label === 'menuArrange')!
    expect(arrange.items.slice(-2)).toEqual(['---', 'selection-pane'])
    expect(ARRANGE_SECTIONS.at(-1)!.rows.at(-1)).toMatchObject({ cmd: 'selection-pane' })
  })
})
