import { describe, expect, it } from 'vitest'
import type { RenderSlide } from '@genoffice/pptx-render'
import { restoreHistorySelection } from '../src/renderer/history-selection'

const slide = {
  nodes: [
    { id: 'a', sourceId: 'new-a', durableId: 'e_1', type: 'shape' },
    { id: 'b', sourceId: 'new-b', durableId: 'e_2', type: 'shape' },
  ],
} as unknown as RenderSlide

describe('restoreHistorySelection (#3520 item 3)', () => {
  it('keeps a selected object by durableId when sourceId changed on reparse', () => {
    expect(restoreHistorySelection(slide, ['old-a', 'e_1'])).toEqual(['new-a'])
  })

  it('keeps an exact sourceId match', () => {
    expect(restoreHistorySelection(slide, ['new-b'])).toEqual(['new-b'])
  })

  it('drops objects that no longer exist after undo', () => {
    expect(restoreHistorySelection(slide, ['old-a', 'deleted'])).toEqual([])
  })

  it('returns nothing when there was no selection', () => {
    expect(restoreHistorySelection(slide, [])).toEqual([])
    expect(restoreHistorySelection(undefined, ['e_1'])).toEqual([])
  })
})
