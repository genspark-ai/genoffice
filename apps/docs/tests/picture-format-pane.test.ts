import { describe, expect, it } from 'vitest'
import {
  ALL_ROOM,
  MIN_BODY_PX,
  PICTURE_PANE_PX,
  settlePanelRoom,
} from '../src/renderer/components/panel-room'
import type { PanelRoom, SidePanel } from '../src/renderer/components/panel-room'
import { scaleOf, sizeAtScale, sizeWithSide } from '../src/renderer/editor/picture-size'

const users = (...panels: SidePanel[]) => new Set(panels)

describe('room for the Format Picture pane', () => {
  it('leaves the other panels alone while the document has its 400px', () => {
    expect(settlePanelRoom(ALL_ROOM, MIN_BODY_PX, ['ai', 'nav'], users())).toBe(ALL_ROOM)
  })

  it('hides every other open panel when the document gets narrower', () => {
    const room = settlePanelRoom(ALL_ROOM, MIN_BODY_PX - 1, ['ai', 'comments'], users())
    expect([...room.hidden]).toEqual(['ai', 'comments'])
    expect(room.floating).toBe(false)
  })

  it('never hides a panel the user opened meanwhile: the pane floats instead', () => {
    const room = settlePanelRoom(ALL_ROOM, 200, ['ai'], users('ai'))
    expect(room.hidden.size).toBe(0)
    expect(room.floating).toBe(true)
  })

  it('floats when nothing is left to hide, and settles there', () => {
    const hidden: PanelRoom = { hidden: new Set(['ai']), floating: false }
    const room = settlePanelRoom(hidden, 300, ['ai'], users())
    expect(room.floating).toBe(true)
    // floating gives the document the pane's width back; that is not room enough to dock again
    expect(settlePanelRoom(room, 300 + PICTURE_PANE_PX, ['ai'], users())).toBe(room)
  })

  it('docks again once the document keeps 400px beside it', () => {
    const floating: PanelRoom = { hidden: new Set(), floating: true }
    const room = settlePanelRoom(floating, MIN_BODY_PX + PICTURE_PANE_PX, [], users())
    expect(room.floating).toBe(false)
  })
})

describe('picture size and scale', () => {
  const original = { w: 400, h: 300 }

  it('keeps the aspect ratio only when it is locked', () => {
    // 3000 twips = 200px
    expect(sizeWithSide(original, 'w', 3000, true)).toEqual({ w: 200, h: 150 })
    expect(sizeWithSide(original, 'w', 3000, false)).toEqual({ w: 200, h: 300 })
    expect(sizeWithSide(original, 'h', 3000, true)).toEqual({ w: 267, h: 200 })
  })

  it('counts 100% as the original size and scales both sides', () => {
    expect(scaleOf(original, original)).toBe(100)
    expect(sizeAtScale(original, 50)).toEqual({ w: 200, h: 150 })
  })

  it('shows the scale that was typed, whole pixels or not', () => {
    for (const percent of [33, 50, 75, 125, 200]) {
      const size = sizeAtScale(original, percent)!
      expect(Math.abs(scaleOf(original, size)! - percent)).toBeLessThan(0.3)
    }
  })

  it('has no scale to show when the sides are scaled differently', () => {
    expect(scaleOf(original, { w: 400, h: 150 })).toBeNull()
  })

  it('refuses a scale past the size bounds', () => {
    expect(sizeAtScale(original, 0)).toBeNull()
    expect(sizeAtScale(original, 100000)).toBeNull()
  })
})
