import { describe, expect, it, vi } from 'vitest'

import type { WorkbookVisualObject } from '../src/shared/desktop-api'
import { createEditJournal, recordVisualAdd } from '../src/renderer/edit-journal'
import {
  cropRect,
  handleVisualCommand,
  type VisualArrangeContext,
} from '../src/renderer/visual-arrange-actions'

const PNG = 'data:image/png;base64,iVBORw0KGgo='

function makeContext(visuals: WorkbookVisualObject[]) {
  const viewed: string[] = []
  const formatted: string[] = []
  const messages: string[] = []
  const editJournal = createEditJournal()
  for (const visual of visuals) recordVisualAdd(editJournal, visual)
  const ctx = {
    univerRef: { current: {} },
    lazyWorkbookRef: { current: { editJournal, file: { sessionId: 's', visuals: [] } } },
    setMessage: (message: string) => messages.push(message),
    viewImage: (dataUrl: string) => viewed.push(dataUrl),
    openPicturePane: (id: string) => formatted.push(id),
  } as unknown as VisualArrangeContext
  return { ctx, viewed, formatted, messages }
}

const visual = (id: string, kind: string): WorkbookVisualObject =>
  ({
    id,
    sheetId: 'sheet-1',
    kind,
    anchor: { fromRow: 1, fromColumn: 1, toRow: 5, toColumn: 4 },
    mediaDataUrl: PNG,
  }) as unknown as WorkbookVisualObject

describe('view floating picture', () => {
  it('opens the viewer with the picture and leaves the journal alone', async () => {
    const { ctx, viewed } = makeContext([visual('pic-1', 'image')])
    expect(handleVisualCommand(ctx, 'visual:view', 'pic-1')).toBe(true)
    await new Promise((resolve) => setTimeout(resolve, 0))
    expect(viewed).toEqual([PNG])
    expect(ctx.lazyWorkbookRef.current?.editJournal.visualAdds).toHaveLength(1)
  })

  it('a slower earlier request does not replace the newer picture', async () => {
    const slow = { ...visual('pic-slow', 'image'), mediaDataUrl: undefined } as WorkbookVisualObject
    const { ctx, viewed } = makeContext([slow, visual('pic-fast', 'image')])
    let release: (media: { mediaType: string; base64: string }) => void = () => {}
    vi.stubGlobal('window', {
      desktopApi: { readWorkbookMedia: () => new Promise((resolve) => (release = resolve)) },
    })
    handleVisualCommand(ctx, 'visual:view', 'pic-slow')
    handleVisualCommand(ctx, 'visual:view', 'pic-fast')
    await new Promise((resolve) => setTimeout(resolve, 0))
    release({ mediaType: 'image/png', base64: 'AAAA' })
    await new Promise((resolve) => setTimeout(resolve, 0))
    vi.unstubAllGlobals()
    expect(viewed).toEqual([PNG])
  })

  it('ignores objects that are not pictures', async () => {
    const { ctx, viewed, messages } = makeContext([visual('shape-1', 'shape')])
    handleVisualCommand(ctx, 'visual:view', 'shape-1')
    await new Promise((resolve) => setTimeout(resolve, 0))
    expect(viewed).toEqual([])
    expect(messages).toEqual([])
  })

  it('a double-click opens the format pane of a picture, not the viewer', async () => {
    const { ctx, viewed, formatted } = makeContext([
      visual('pic-1', 'image'),
      visual('shape-1', 'shape'),
    ])
    handleVisualCommand(ctx, 'visual:format-picture', 'pic-1')
    handleVisualCommand(ctx, 'visual:format-picture', 'shape-1')
    await new Promise((resolve) => setTimeout(resolve, 0))
    expect(formatted).toEqual(['pic-1'])
    expect(viewed).toEqual([])
  })

  it('maps a crop to the visible pixel window', () => {
    expect(cropRect(200, 100, { left: 0.25, top: 0.1, right: 0.25, bottom: 0.4 })).toEqual({
      left: 50,
      top: 10,
      width: 100,
      height: 50,
    })
    expect(cropRect(200, 100, { left: 0.6, top: 0, right: 0.6, bottom: 0 }).width).toBe(0)
  })
})
