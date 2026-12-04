import { DeviceInputEventType } from '@univerjs/engine-render'
import { IEditorBridgeService } from '@univerjs/sheets-ui'
import type { UniverRuntime } from './univer-state'

/// Excel's status-bar mode indicator: Ready while no cell editor is open,
/// Enter when typing opened it (keys replace the cell), Edit when F2, a
/// double-click or a click in the formula bar opened it (keys edit in place).
export type CellMode = 'ready' | 'enter' | 'edit'

const F2_KEYCODE = 113

export function cellModeOf(param: {
  readonly visible: boolean
  readonly eventType?: DeviceInputEventType
  readonly keycode?: number
}): CellMode {
  if (!param.visible) return 'ready'
  if (param.eventType === DeviceInputEventType.Keyboard && param.keycode !== F2_KEYCODE) {
    return 'enter'
  }
  return 'edit'
}

/// Follow the cell editor's open state; calls `onMode` on every change.
export function installCellModeWatch(
  runtime: UniverRuntime,
  onMode: (mode: CellMode) => void,
): () => void {
  const bridge = runtime.univer.__getInjector().get(IEditorBridgeService)
  if (!bridge) return () => {}
  let last: CellMode = 'ready'
  const subscription = bridge.visible$.subscribe((param) => {
    const mode = cellModeOf(param)
    if (mode === last) return
    last = mode
    onMode(mode)
  })
  return () => subscription.unsubscribe()
}
