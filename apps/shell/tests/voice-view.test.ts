import { describe, expect, it, vi } from 'vitest'
import type { ControlReply } from '@genoffice/cli/control-protocol'
import { viewTools, type ViewAsk, type ViewFront } from '../src/main/voice/voice-view'

const ok = (result: Record<string, unknown>): ControlReply => ({ ok: true, result })

function front(kind: string, reply: ControlReply) {
  const ask = vi.fn(async (_request: ViewAsk) => reply)
  const tab: ViewFront = { kind, ask }
  const [move, zoom] = viewTools(() => tab)
  return { ask, move: move!, zoom: zoom! }
}

describe('voice view tools', () => {
  it('turns a step into one view request and says where the document is now', async () => {
    const { ask, move } = front('pdf', ok({ moved: true, at: 'page 3 of 12' }))
    expect(await move.run({ to: 'next', times: 2 })).toBe('Showing page 3 of 12')
    expect(ask).toHaveBeenCalledWith({ cmd: 'view', view: { step: 'next', times: 2 } })
    // the command may end on the call: nothing has to be looked at afterwards
    expect(move.mutates && !move.look).toBe(true)
  })

  it('fails a step that had nowhere to go, so the sentence sent with it is not spoken', async () => {
    const { move } = front('docs', ok({ moved: false, at: 'page 12 of 12' }))
    await expect(move.run({ to: 'down' })).rejects.toThrow(/already the end \(page 12 of 12\)/)
    await expect(move.run({ to: 'previous' })).rejects.toThrow(/already the start/)
  })

  it('goes to a page, a worksheet or a cell, whichever was named', async () => {
    const slides = front('slides', ok({ moved: false, at: 'slide 4 of 9' }))
    expect(await slides.move.run({ page: 4 })).toBe('Showing slide 4 of 9')
    expect(slides.ask).toHaveBeenCalledWith({ cmd: 'view', view: { page: 4 } })

    const sheet = front('sheets', ok({ moved: true, at: 'sheet Sales' }))
    expect(await sheet.move.run({ sheet: 'Sales' })).toBe('Showing sheet Sales')
    expect(sheet.ask).toHaveBeenCalledWith({ cmd: 'view', view: { sheet: 'Sales' } })

    const cell = front('sheets', ok({ sheet: 'Sales', range: 'B40' }))
    expect(await cell.move.run({ cell: 'b40', sheet: 'Sales' })).toBe('Showing sheet Sales, B40')
    expect(cell.ask).toHaveBeenCalledWith({
      cmd: 'goto',
      target: { kind: 'range', range: 'b40', sheet: 'Sales' },
    })
    await expect(front('docs', ok({})).move.run({ cell: 'B2' })).rejects.toThrow(/workbook/)
  })

  it("passes on the page's own refusal and asks for a target when none was given", async () => {
    const refused: ControlReply = {
      ok: false,
      error: { reason: 'out_of_range', message: 'there is no page 40: page 2 of 12' },
    }
    await expect(front('pdf', refused).move.run({ page: 40 })).rejects.toThrow(
      'there is no page 40',
    )
    await expect(front('pdf', ok({})).move.run({})).rejects.toThrow(/to, page, sheet or cell/)
    const [move] = viewTools(() => ({ kind: 'whiteboard', ask: vi.fn() }))
    await expect(move!.run({ to: 'down' })).rejects.toThrow(/No document/)
  })

  it('zooms by a step, to fit or to a percent', async () => {
    const { ask, zoom } = front('docs', ok({ moved: true, at: 'zoom 150%' }))
    expect(await zoom.run({ to: '150%' })).toBe('Now at zoom 150%')
    expect(ask).toHaveBeenLastCalledWith({ cmd: 'view', view: { zoom: 150 } })
    await zoom.run({ to: 'In' })
    expect(ask).toHaveBeenLastCalledWith({ cmd: 'view', view: { zoom: 'in' } })
    await expect(zoom.run({ to: 'bigger' })).rejects.toThrow(/percent/)
    const top = front('pdf', ok({ moved: false, at: 'zoom 800%' }))
    await expect(top.zoom.run({ to: 'in' })).rejects.toThrow(/as far in as it goes \(zoom 800%\)/)
    expect(await top.zoom.run({ to: '800' })).toBe('Now at zoom 800%')
  })
})
