import { describe, expect, it } from 'vitest'
import { barPlace, panelPlace } from '../src/renderer/bar-place'

const board = { width: 1000, height: 700 }
const bar = { width: 300, height: 32 }
const place = (
  selection: { left: number; top: number; right: number; bottom: number },
  panel: { width: number; height: number },
) => {
  const at = barPlace(selection, bar, board)
  return { bar: at, panel: panelPlace(selection, { ...at, ...bar }, panel, board) }
}

describe('a panel opened from the selection bar', () => {
  it('opens under the bar', () => {
    const at = place({ left: 200, top: 100, right: 350, bottom: 200 }, { width: 250, height: 300 })
    expect(at.bar).toEqual({ left: 200, top: 214 })
    expect(at.panel).toEqual({ left: 200, top: 252 })
  })

  it('opens over a bar that stands above a low selection', () => {
    const at = place({ left: 200, top: 560, right: 350, bottom: 680 }, { width: 250, height: 300 })
    expect(at.bar.top).toBeLessThan(560)
    expect(at.panel.top + 300).toBeLessThanOrEqual(at.bar.top)
  })

  it('stands beside the selection where it is too tall to go under', () => {
    const selection = { left: 200, top: 100, right: 350, bottom: 300 }
    const at = place(selection, { width: 250, height: 600 })
    expect(at.panel.left).toBeGreaterThanOrEqual(at.bar.left + bar.width)
    expect(at.panel.top + 600).toBeLessThanOrEqual(board.height - 8)
  })

  it('stays on the board and clear of the tool rail', () => {
    const at = place(
      { left: -400, top: -400, right: 1400, bottom: 1400 },
      { width: 250, height: 500 },
    )
    expect(at.panel.left).toBeGreaterThanOrEqual(60)
    expect(at.panel.top).toBeGreaterThanOrEqual(8)
    expect(at.panel.top + 500).toBeLessThanOrEqual(board.height)
  })
})
