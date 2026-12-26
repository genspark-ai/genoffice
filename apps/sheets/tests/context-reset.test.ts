import {
  ContextService,
  FOCUSING_COMMON_DRAWINGS,
  FOCUSING_EDITOR_BUT_HIDDEN,
  FOCUSING_FX_BAR_EDITOR,
  FOCUSING_SHEET,
  FOCUSING_UNIVER_EDITOR,
  IContextService,
} from '@univerjs/core'
import { whenSheetEditorFocused } from '@univerjs/sheets-ui'
import { describe, expect, it } from 'vitest'

import { resetStaleEditorContext } from '../src/renderer/context-reset'
import type { UniverRuntime } from '../src/renderer/univer-state'

const focusOn = (uComp?: string): Pick<Document, 'activeElement'> => ({
  activeElement: (uComp === undefined ? null : { dataset: { uComp } }) as unknown as Element,
})

function rebuilt(focus: Pick<Document, 'activeElement'>, before: Record<string, boolean>) {
  const context = new ContextService()
  for (const [key, value] of Object.entries(before)) context.setContextValue(key, value)
  const runtime = {
    univer: {
      __getInjector: () => ({
        get: (token: unknown) => (token === IContextService ? context : undefined),
      }),
    },
  } as unknown as UniverRuntime
  resetStaleEditorContext(runtime, focus)
  return context
}

describe('the context a rebuilt workbook starts with', () => {
  it('keeps the arrow keys on a grid that had the focus all along', () => {
    const context = rebuilt(focusOn('editor'), {
      [FOCUSING_SHEET]: true,
      [FOCUSING_UNIVER_EDITOR]: true,
    })
    expect(context.getContextValue(FOCUSING_UNIVER_EDITOR)).toBe(true)
    expect(whenSheetEditorFocused(context)).toBe(true)
  })

  it('says the grid has the focus when it took it without a focusin to say so', () => {
    const context = rebuilt(focusOn('editor'), { [FOCUSING_UNIVER_EDITOR]: false })
    expect(context.getContextValue(FOCUSING_UNIVER_EDITOR)).toBe(true)
  })

  it('takes the keys from a grid the focus has left', () => {
    for (const focus of [focusOn(), focusOn('input')]) {
      const context = rebuilt(focus, { [FOCUSING_SHEET]: true, [FOCUSING_UNIVER_EDITOR]: true })
      expect(context.getContextValue(FOCUSING_UNIVER_EDITOR)).toBe(false)
      expect(whenSheetEditorFocused(context)).toBeFalsy()
    }
  })

  it('ends what belonged to the edit session of the workbook before', () => {
    const context = rebuilt(focusOn('editor'), {
      [FOCUSING_FX_BAR_EDITOR]: true,
      [FOCUSING_COMMON_DRAWINGS]: true,
      [FOCUSING_EDITOR_BUT_HIDDEN]: true,
    })
    for (const key of [
      FOCUSING_FX_BAR_EDITOR,
      FOCUSING_COMMON_DRAWINGS,
      FOCUSING_EDITOR_BUT_HIDDEN,
    ]) {
      expect(context.getContextValue(key)).toBe(false)
    }
  })
})
