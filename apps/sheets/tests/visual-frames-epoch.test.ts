import { describe, expect, it, vi } from 'vitest'

import {
  installWorkbookVisuals,
  subscribeVisualFrames,
  visualFramesEpoch,
} from '../src/renderer/WorkbookVisuals'

describe('visual frames', () => {
  it('says so when the visuals are installed again, so a shown size is read again', () => {
    const notify = vi.fn()
    const unsubscribe = subscribeVisualFrames(notify)
    const before = visualFramesEpoch()
    const runtime = { univerAPI: { getActiveWorkbook: () => ({ getId: () => 'book' }) } }
    const install = () =>
      installWorkbookVisuals(runtime as never, { sessionId: 's', visuals: [] } as never, 'sheet-1')
    install()
    expect(notify).toHaveBeenCalledTimes(1)
    expect(visualFramesEpoch()).toBe(before + 1)
    unsubscribe()
    install()
    expect(notify).toHaveBeenCalledTimes(1)
  })
})
