import { ICommandService } from '@univerjs/core'
import { DeviceInputEventType } from '@univerjs/engine-render'
import { IEditorBridgeService, SetCellEditVisibleOperation } from '@univerjs/sheets-ui'

import type { ActiveCellEditor, UniverRuntime } from './univer-state'

/**
 * The cell editor as a save, a close or a tool run ends it: the entry is
 * committed and the active cell stays where it is, as in Excel. The facade's
 * endEditingAsync commits as the Enter key does and moves one cell down
 * (genoffice#3345).
 */
export function cellEditorInPlace(runtime: UniverRuntime | null): ActiveCellEditor | null {
  const workbook = runtime?.univerAPI.getActiveWorkbook()
  if (!runtime || !workbook) return null
  const injector = runtime.univer.__getInjector()
  return {
    isCellEditing: () => injector.get(IEditorBridgeService).isVisible().visible,
    endEditingAsync: async (save = true) => {
      if (!save) return workbook.endEditingAsync(false)
      // no keycode: the editor closes over its entry and nothing moves the selection
      injector.get(ICommandService).syncExecuteCommand(SetCellEditVisibleOperation.id, {
        visible: false,
        eventType: DeviceInputEventType.Keyboard,
        unitId: workbook.getId(),
      })
      await new Promise((resolve) => setTimeout(resolve, 0))
      return !injector.get(IEditorBridgeService).isVisible().visible
    },
  }
}
