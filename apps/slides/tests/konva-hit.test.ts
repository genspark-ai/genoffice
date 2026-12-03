import { describe, expect, it, vi } from 'vitest'
import { drawPendingLayers } from '../src/renderer/konva-hit'

describe('drawing the layers a press must see', () => {
  it('draws the layers waiting for their frame, and only those', () => {
    const waiting = { _waitingForDraw: true, draw: vi.fn() }
    const drawn = { _waitingForDraw: false, draw: vi.fn() }
    drawPendingLayers([waiting, drawn])
    expect(waiting.draw).toHaveBeenCalledTimes(1)
    expect(drawn.draw).not.toHaveBeenCalled()
  })
})
