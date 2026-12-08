import { describe, expect, it } from 'vitest'
import { fullscreenIsLeaving, leaveShowFullscreen } from '../src/renderer/show-fullscreen'

/** a document whose full screen ends only when the window has answered, as Chromium's does */
function fakeDocument(fullscreen: boolean) {
  const target = new EventTarget()
  let settle: (left: boolean) => void = () => {}
  const doc = Object.assign(target, {
    fullscreenElement: fullscreen ? ({} as Element) : null,
    exitFullscreen: () =>
      new Promise<void>((resolve, reject) => {
        settle = (left) => {
          if (!left) return reject(new Error('refused'))
          doc.fullscreenElement = null
          target.dispatchEvent(new Event('fullscreenchange'))
          resolve()
        }
      }),
  })
  return { doc: doc as unknown as Document, land: () => settle(true), refuse: () => settle(false) }
}

describe('full screen handed from one show to the next', () => {
  it('is on its way out from the moment a show ends until the window has left it', () => {
    const { doc, land } = fakeDocument(true)
    expect(fullscreenIsLeaving(doc)).toBe(false)
    leaveShowFullscreen(doc)
    expect(doc.fullscreenElement).not.toBeNull()
    expect(fullscreenIsLeaving(doc)).toBe(true)
    land()
    expect(fullscreenIsLeaving(doc)).toBe(false)
  })

  it('belongs to the next show once it is entered again', () => {
    const { doc, land } = fakeDocument(true)
    leaveShowFullscreen(doc)
    land()
    ;(doc as { fullscreenElement: Element | null }).fullscreenElement = {} as Element
    doc.dispatchEvent(new Event('fullscreenchange'))
    expect(fullscreenIsLeaving(doc)).toBe(false)
  })

  it('is not leaving when the show never had it, or when leaving was refused', async () => {
    const windowed = fakeDocument(false)
    leaveShowFullscreen(windowed.doc)
    expect(fullscreenIsLeaving(windowed.doc)).toBe(false)

    const { doc, refuse } = fakeDocument(true)
    leaveShowFullscreen(doc)
    refuse()
    await Promise.resolve()
    await Promise.resolve()
    expect(fullscreenIsLeaving(doc)).toBe(false)
  })
})
