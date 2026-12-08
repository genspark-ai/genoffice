// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'

import { PageLayoutView, type PageLayoutResult } from '../src/renderer/PageLayoutView'
import {
  PAGE_LAYOUT_BUILD_DELAY_MS,
  PAGE_LAYOUT_SETTLE_MS,
  usePageLayout,
  type PageLayoutRuntime,
} from '../src/renderer/use-page-layout'

let root: Root | null = null
let container: HTMLDivElement | null = null

beforeAll(() => {
  ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
})

afterEach(async () => {
  if (root) await act(async () => root?.unmount())
  container?.remove()
  root = null
  container = null
  vi.useRealTimers()
  vi.unstubAllGlobals()
})

async function render(element: React.ReactElement): Promise<HTMLDivElement> {
  if (!container) {
    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
  }
  await act(async () => {
    root!.render(element)
    await Promise.resolve()
  })
  return container
}

const LAID_OUT: PageLayoutResult = {
  ok: true,
  build: {
    html: '<!doctype html><html><body><div class="page"></div></body></html>',
    pages: [{ area: 0, rowStart: 0, rowEnd: 9, colStart: 0, colEnd: 4 } as never],
    paper: { widthIn: 8.5, heightIn: 11 },
    margins: { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75 },
  },
}

describe('Page Layout follows the sheet', () => {
  let listeners: ((command: { id?: string }) => void)[]
  const runtime: PageLayoutRuntime = {
    univerAPI: {
      onCommandExecuted: (listener) => {
        listeners.push(listener)
        return { dispose: () => (listeners = listeners.filter((l) => l !== listener)) }
      },
      getActiveWorkbook: () => null,
    },
  }
  const build = vi.fn(async () => LAID_OUT)

  function Harness({ journalSize }: { journalSize: number }) {
    usePageLayout({
      active: true,
      getRuntime: () => runtime,
      sheetId: 'sheet-1',
      journalSize,
      build,
    })
    return null
  }

  /** a cell edit, as the app sees it: a mutation, then a new journal size */
  async function edit(journalSize: number) {
    await act(async () => {
      for (const listener of listeners) listener({ id: 'sheet.mutation.set-range-values' })
    })
    await render(createElement(Harness, { journalSize }))
  }

  async function settle() {
    await act(async () => {
      vi.advanceTimersByTime(PAGE_LAYOUT_SETTLE_MS + PAGE_LAYOUT_BUILD_DELAY_MS + 50)
      await Promise.resolve()
    })
    await act(async () => {
      vi.advanceTimersByTime(PAGE_LAYOUT_BUILD_DELAY_MS + 50)
      await Promise.resolve()
    })
  }

  beforeEach(() => {
    vi.useFakeTimers()
    listeners = []
    build.mockClear()
  })

  it('lays the pages out once when the view opens', async () => {
    await render(createElement(Harness, { journalSize: 0 }))
    await settle()
    expect(build).toHaveBeenCalledTimes(1)
  })

  it('lays the pages out once per edit, though the edit arrives twice', async () => {
    await render(createElement(Harness, { journalSize: 0 }))
    await settle()
    build.mockClear()

    await edit(1)
    await settle()
    expect(build).toHaveBeenCalledTimes(1)

    // the same cell edited again: the journal size stays, the mutation still counts
    await edit(1)
    await settle()
    expect(build).toHaveBeenCalledTimes(2)
  })

  it('lays the pages out after a page setup change, which only the journal sees', async () => {
    await render(createElement(Harness, { journalSize: 0 }))
    await settle()
    build.mockClear()

    await render(createElement(Harness, { journalSize: 1 }))
    await settle()
    expect(build).toHaveBeenCalledTimes(1)
  })

  it('does not lay the pages out again for a freeze or split', async () => {
    await render(createElement(Harness, { journalSize: 0 }))
    await settle()
    build.mockClear()

    await act(async () => {
      for (const listener of listeners) listener({ id: 'sheet.mutation.set-frozen' })
    })
    await settle()
    expect(build).not.toHaveBeenCalled()
  })
})

describe('the Page Layout frame', () => {
  it('is sandboxed as the print preview is: the pages never run script', async () => {
    vi.stubGlobal(
      'ResizeObserver',
      class {
        observe() {}
        disconnect() {}
      },
    )
    const view = await render(
      createElement(PageLayoutView, {
        result: LAID_OUT,
        zoomPercent: 100,
        showRuler: true,
        showGridlines: true,
        activeCell: null,
        getCanvas: () => null,
        onSelectCell: () => {},
        onOpenCell: () => {},
        onEditHeaderFooter: () => {},
      }),
    )
    const frame = view.querySelector('iframe')
    expect(frame).not.toBeNull()
    expect(frame!.getAttribute('sandbox')).toBe('allow-same-origin')
  })
})
