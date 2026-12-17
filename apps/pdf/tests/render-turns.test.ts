import { beforeEach, describe, expect, it, vi } from 'vitest'
import {
  BACKGROUND_TURN,
  PAGE_TURN,
  TurnAbandoned,
  drawPageOnce,
  releaseDrawnPage,
  renderTurn,
} from '../src/renderer/render-turns'

const settle = () => new Promise((resolve) => setTimeout(resolve, 0))

describe('renderTurn', () => {
  it('lets one caller draw at a time, pages before thumbnails', async () => {
    const order: string[] = []
    const take = (name: string, priority: number) => {
      const turn = renderTurn(priority)
      void turn.ready.then(
        () => order.push(name),
        () => order.push(`${name} abandoned`),
      )
      return turn
    }
    const first = take('thumb 1', BACKGROUND_TURN)
    const thumb = take('thumb 2', BACKGROUND_TURN)
    const page = take('page', PAGE_TURN)
    await settle()
    expect(order).toEqual(['thumb 1'])
    first.done()
    await settle()
    expect(order).toEqual(['thumb 1', 'page'])
    page.done()
    await settle()
    expect(order).toEqual(['thumb 1', 'page', 'thumb 2'])
    thumb.done()
  })

  it('a caller that gives up while waiting is passed over and told so', async () => {
    const holder = renderTurn(PAGE_TURN)
    const waiting = renderTurn(PAGE_TURN)
    const last = renderTurn(PAGE_TURN)
    waiting.done()
    await expect(waiting.ready).rejects.toBeInstanceOf(TurnAbandoned)
    holder.done()
    await expect(last.ready).resolves.toBeUndefined()
    // handing a turn on twice does not let two callers in
    holder.done()
    const next = renderTurn(PAGE_TURN)
    let entered = false
    void next.ready.then(() => (entered = true))
    await settle()
    expect(entered).toBe(false)
    last.done()
    await settle()
    expect(entered).toBe(true)
    next.done()
  })

  it('a draw that was cancelled keeps its turn until it has stopped', async () => {
    const drawing = renderTurn(PAGE_TURN)
    await drawing.ready
    const next = renderTurn(PAGE_TURN)
    let entered = false
    void next.ready.then(() => (entered = true))
    drawing.leave()
    await settle()
    expect(entered).toBe(false)
    drawing.done()
    await settle()
    expect(entered).toBe(true)
    next.done()
  })

  it('leaving while waiting gives the place up', async () => {
    const holder = renderTurn(PAGE_TURN)
    const waiting = renderTurn(PAGE_TURN)
    waiting.leave()
    await expect(waiting.ready).rejects.toBeInstanceOf(TurnAbandoned)
    holder.done()
  })
})

describe('drawPageOnce', () => {
  const fakePage = (draw: Promise<void>) => ({
    cleanup: vi.fn(),
    render: vi.fn(() => ({ promise: draw })),
  })
  type Page = Parameters<typeof drawPageOnce>[0]
  type Request = Parameters<typeof drawPageOnce>[1]

  it('waits for the page being drawn, then draws and lets the data go', async () => {
    const viewer = renderTurn(PAGE_TURN)
    await viewer.ready
    const page = fakePage(Promise.resolve())
    const drawn = drawPageOnce(page as unknown as Page, {} as Request)
    await settle()
    expect(page.render).not.toHaveBeenCalled()
    viewer.done()
    await drawn
    expect(page.render).toHaveBeenCalledTimes(1)
    expect(page.cleanup).toHaveBeenCalledTimes(1)
  })

  it('a draw that fails still hands the turn on', async () => {
    const page = fakePage(Promise.reject(new Error('bad page')))
    await expect(drawPageOnce(page as unknown as Page, {} as Request)).rejects.toThrow('bad page')
    expect(page.cleanup).toHaveBeenCalledTimes(1)
    const next = renderTurn(PAGE_TURN)
    await expect(next.ready).resolves.toBeUndefined()
    next.done()
  })

  it('a heavy page whose draw failed is still collected before the turn is handed on', async () => {
    const collectGarbage = vi.fn(async () => undefined)
    vi.stubGlobal('window', { pdfApi: { collectGarbage } })
    const operatorList = { fnArray: new Array(300_000), argsArray: new Array(300_000) }
    const page = {
      cleanup: vi.fn(),
      render: () => ({
        promise: Promise.reject(new Error('cancelled')),
        _internalRenderTask: { operatorList },
      }),
    }
    await expect(drawPageOnce(page as unknown as Page, {} as Request)).rejects.toThrow('cancelled')
    expect(collectGarbage).toHaveBeenCalledTimes(1)
  })

  it('a page that cannot even start drawing hands the turn on', async () => {
    const page = {
      cleanup: vi.fn(),
      render: () => {
        throw new Error('no canvas')
      },
    }
    await expect(drawPageOnce(page as unknown as Page, {} as Request)).rejects.toThrow('no canvas')
    const next = renderTurn(PAGE_TURN)
    await expect(next.ready).resolves.toBeUndefined()
    next.done()
  })
})

describe('releaseDrawnPage', () => {
  const collectGarbage = vi.fn(async () => undefined)
  beforeEach(() => {
    collectGarbage.mockClear()
    vi.stubGlobal('window', { pdfApi: { collectGarbage } })
  })

  it('lets the page data go and collects only after a heavy page', async () => {
    const page = { cleanup: vi.fn() }
    await releaseDrawnPage(page, 5_000)
    expect(page.cleanup).toHaveBeenCalledTimes(1)
    expect(collectGarbage).not.toHaveBeenCalled()
    await releaseDrawnPage(page, 1_100_000)
    expect(page.cleanup).toHaveBeenCalledTimes(2)
    expect(collectGarbage).toHaveBeenCalledTimes(1)
  })

  it('a collection that cannot be asked for does not fail the draw', async () => {
    collectGarbage.mockRejectedValueOnce(new Error('no handler'))
    await expect(releaseDrawnPage({ cleanup: () => undefined }, 1_100_000)).resolves.toBeUndefined()
  })
})
