import { describe, expect, it } from 'vitest'
import { DeviceInputEventType } from '@univerjs/engine-render'
import { cellModeOf } from '../src/renderer/cell-mode'

describe('status-bar cell mode (Excel Ready / Enter / Edit)', () => {
  it('is Ready while no cell editor is open', () => {
    expect(cellModeOf({ visible: false, eventType: DeviceInputEventType.Keyboard })).toBe('ready')
  })

  it('is Enter when typing opened the editor', () => {
    expect(
      cellModeOf({ visible: true, eventType: DeviceInputEventType.Keyboard, keycode: 65 }),
    ).toBe('enter')
  })

  it('is Edit when F2, a double-click or a pointer opened it', () => {
    expect(
      cellModeOf({ visible: true, eventType: DeviceInputEventType.Keyboard, keycode: 113 }),
    ).toBe('edit')
    expect(cellModeOf({ visible: true, eventType: DeviceInputEventType.Dblclick })).toBe('edit')
    expect(cellModeOf({ visible: true, eventType: DeviceInputEventType.PointerDown })).toBe('edit')
  })
})
