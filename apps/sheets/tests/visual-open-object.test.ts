import { afterEach, describe, expect, it, vi } from 'vitest'

import type { WorkbookVisualObject } from '../src/shared/desktop-api'
import { createEditJournal } from '../src/renderer/edit-journal'
import { t } from '../src/renderer/i18n/locale'
import { setToastEmitter } from '../src/renderer/toast-bus'
import {
  handleVisualCommand,
  type VisualArrangeContext,
} from '../src/renderer/visual-arrange-actions'

const SESSION = '0f1e2d3c-4b5a-4978-8695-a4b3c2d1e0f9'

const visual = (id: string, kind: string): WorkbookVisualObject =>
  ({
    id,
    sheetId: 'sheet-1',
    kind,
    anchor: { fromRow: 1, fromColumn: 1, toRow: 5, toColumn: 4 },
  }) as unknown as WorkbookVisualObject

function setup(results: unknown[]) {
  const toasts: string[] = []
  setToastEmitter((toast) => toasts.push(toast.text))
  const openEmbeddedObject = vi.fn(async () => {
    const next = results.shift()
    if (next instanceof Error) throw next
    return next
  })
  vi.stubGlobal('window', { desktopApi: { openEmbeddedObject } })
  const ctx = {
    univerRef: { current: {} },
    lazyWorkbookRef: {
      current: {
        editJournal: createEditJournal(),
        file: {
          sessionId: SESSION,
          visuals: [visual('ole-1', 'ole'), visual('visual-1', 'image')],
        },
      },
    },
    setMessage: () => undefined,
  } as unknown as VisualArrangeContext
  return { ctx, toasts, openEmbeddedObject }
}

const settle = () => new Promise((resolve) => setTimeout(resolve, 0))

afterEach(() => {
  setToastEmitter(null)
  vi.unstubAllGlobals()
})

describe('open embedded object', () => {
  it('asks the main process for the object with the words of its questions', async () => {
    const { ctx, toasts, openEmbeddedObject } = setup(['opened'])
    expect(handleVisualCommand(ctx, 'visual:open-object', 'ole-1')).toBe(true)
    await settle()
    expect(openEmbeddedObject).toHaveBeenCalledTimes(1)
    const [request] = openEmbeddedObject.mock.calls[0] as unknown as [
      { sessionId: string; visualId: string; labels: Record<string, string> },
    ]
    expect(request.sessionId).toBe(SESSION)
    expect(request.visualId).toBe('ole-1')
    expect(request.labels.ask).toContain('{name}')
    expect(Object.keys(request.labels).sort()).toEqual(['ask', 'blocked', 'cancel', 'open', 'warn'])
    expect(toasts).toEqual([])
  })

  it('says why nothing opened', async () => {
    const { ctx, toasts } = setup(['linked', 'unreadable', 'failed', new Error('gone'), 'asked'])
    for (let i = 0; i < 5; i++) {
      handleVisualCommand(ctx, 'visual:open-object', 'ole-1')
      await settle()
    }
    const none = t('appObjectNotOpened')
    expect(toasts).toEqual([t('appObjectLinked'), none, none, none])
  })

  it('is for objects only, one at a time', async () => {
    const { ctx, openEmbeddedObject } = setup(['opened', 'opened'])
    handleVisualCommand(ctx, 'visual:open-object', 'visual-1')
    handleVisualCommand(ctx, 'visual:open-object', 'ole-1')
    handleVisualCommand(ctx, 'visual:open-object', 'ole-1')
    await settle()
    expect(openEmbeddedObject).toHaveBeenCalledTimes(1)
    handleVisualCommand(ctx, 'visual:open-object', 'ole-1')
    await settle()
    expect(openEmbeddedObject).toHaveBeenCalledTimes(2)
  })
})
