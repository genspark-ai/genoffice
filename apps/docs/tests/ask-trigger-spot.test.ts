import { describe, expect, it } from 'vitest'
import { pictureTriggerSpot } from '../src/renderer/components/ask-trigger-spot'

const SIZE = { width: 90, height: 30 }
const PORT = { left: 0, top: 100, right: 1000, bottom: 800 }
const box = (left: number, top: number, width: number, height: number) => ({
  left,
  top,
  right: left + width,
  bottom: top + height,
})

describe('the Ask AI button of a selected picture', () => {
  it('sits in the bottom right corner, clear of the handles', () => {
    expect(pictureTriggerSpot(box(200, 200, 400, 300), SIZE, PORT)).toEqual({ left: 500, top: 460 })
  })

  it('stands to the right of a picture it would cover the middle of', () => {
    expect(pictureTriggerSpot(box(200, 200, 100, 300), SIZE, PORT)).toEqual({ left: 310, top: 470 })
    // it would fit, over the middle of the picture
    expect(pictureTriggerSpot(box(200, 200, 120, 70), SIZE, PORT)).toEqual({ left: 330, top: 240 })
  })

  it('goes centered below where the right side has text or no room', () => {
    const small = box(200, 200, 120, 70)
    expect(pictureTriggerSpot(small, SIZE, PORT, false, () => true)).toEqual({
      left: 215,
      top: 280,
    })
    expect(pictureTriggerSpot(box(880, 200, 60, 60), SIZE, PORT)).toEqual({ left: 865, top: 270 })
  })

  it('stands beside a turned picture, whose corner is elsewhere', () => {
    expect(pictureTriggerSpot(box(200, 200, 400, 300), SIZE, PORT, true)).toEqual({
      left: 610,
      top: 470,
    })
  })

  it('stays on the part of the picture that shows', () => {
    // the page is scrolled: the picture runs under the status bar and the pane
    expect(pictureTriggerSpot(box(700, 600, 400, 400), SIZE, PORT)).toEqual({ left: 900, top: 760 })
  })

  it('is away while its place is out of view', () => {
    expect(pictureTriggerSpot(box(200, 770, 400, 300), SIZE, PORT)).toBeNull()
    expect(pictureTriggerSpot(box(200, 780, 60, 60), SIZE, PORT)).toBeNull()
    expect(pictureTriggerSpot(box(200, 0, 60, 60), SIZE, PORT)).toBeNull()
  })
})
