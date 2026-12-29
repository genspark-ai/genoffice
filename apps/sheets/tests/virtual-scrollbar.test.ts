import { Scene, SceneViewer, ScrollBar, Viewport } from '@univerjs/engine-render'
import { describe, expect, it } from 'vitest'

import type { UniverRuntime } from '../src/renderer/univer-state'
import { installVirtualScrollbar, virtualExtent } from '../src/renderer/virtual-scrollbar'

describe('virtual scrollbar extent', () => {
  it('gives an empty sheet an almost full-length thumb', () => {
    // 1000 rows of 15px behind an 800px view: Univer's thumb would be 800/15000
    const extent = virtualExtent(15_000, 0, 800, 800)
    expect(800 / extent).toBeGreaterThan(0.8)
  })

  it('sizes by the used range when it reaches past the view', () => {
    expect(virtualExtent(15_000, 3_000, 800, 800)).toBe(3_000 + 120)
  })

  it('follows the view on into empty rows, a slice of a screen ahead', () => {
    expect(virtualExtent(15_000, 0, 5_000, 800)).toBe(5_120)
  })

  it('never reaches past the real sheet', () => {
    expect(virtualExtent(15_000, 20_000, 800, 800)).toBe(15_000)
  })
})

it('reaches unloaded rows and local edits beyond the file in a single drag', () => {
  // Only the first ten rows are resident, with a new value out in column Z.
  let sheet = {
    getSheetId: () => 'orders',
    getLastRowWithContent: () => 9,
    getLastColumnWithContent: () => 25,
  }
  const skeleton = {
    rowHeightAccumulation: Array.from({ length: 500 }, (_, i) => (i + 1) * 20),
    columnWidthAccumulation: Array.from({ length: 50 }, (_, i) => (i + 1) * 80),
  }
  const worksheet = { getSheet: () => sheet, getSkeleton: () => skeleton }
  const runtime = {
    univerAPI: { getActiveWorkbook: () => ({ getActiveSheet: () => worksheet }) },
  } as unknown as UniverRuntime
  const dispose = installVirtualScrollbar(runtime, (id) =>
    id === 'orders' ? { row: 399, column: 7 } : null,
  )
  const viewer = new SceneViewer('grid', { width: 600, height: 400 })
  try {
    const scene = new Scene('grid', viewer, { width: 4000, height: 10000 })
    const viewport = new Viewport('viewMain', scene)
    const bar = new ScrollBar(viewport)
    const dragToEnd = () => {
      bar.resize(600, 400, scene.width, scene.height)
      return viewport.transScroll2ViewportScrollValue(bar.limitX, bar.limitY)
    }
    const end = dragToEnd()
    // Row 400 and column Z must be on screen, not just reachable by scrolling on.
    expect(end.y).toBeLessThan(399 * 20)
    expect(end.y + 400).toBeGreaterThanOrEqual(400 * 20)
    expect(end.x).toBeLessThan(25 * 80)
    expect(end.x + 600).toBeGreaterThanOrEqual(26 * 80)

    // Switching sheets must not reuse the streamed sheet's cached extent.
    sheet = { ...sheet, getSheetId: () => 'short' }
    expect(dragToEnd().y).toBeLessThan(400)
  } finally {
    dispose()
    viewer.dispose()
  }
})
