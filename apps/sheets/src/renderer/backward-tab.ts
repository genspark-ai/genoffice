/**
 * Shift+Tab and Shift+Enter. Univer's move-selection-enter-tab takes "the
 * selection before the current one" to step backward and finds none from the
 * first: a lone cell is left without an active cell (the computed step lands
 * at index -1), a range throws before moving. The cell editor binds Tab and
 * Enter only, and its commit knows no backward direction.
 */
import {
  CommandType,
  Direction,
  FOCUSING_EDITOR_STANDALONE,
  ICommandService,
  IUniverInstanceService,
} from '@univerjs/core'
import type { ICommand, IContextService, IRange, ISelectionCell } from '@univerjs/core'
import { DeviceInputEventType } from '@univerjs/engine-render'
import {
  SelectionMoveType,
  SetSelectionsOperation,
  SheetsSelectionsService,
  getCellAtRowCol,
  getSheetCommandTarget,
} from '@univerjs/sheets'
import type { ISelectionWithStyle } from '@univerjs/sheets'
import {
  IEditorBridgeService,
  SetCellEditVisibleOperation,
  whenSheetEditorActivated,
} from '@univerjs/sheets-ui'
import { IShortcutService, KeyCode, MetaKeys } from '@univerjs/ui'

import { moveWouldWrap } from './selection-wrap-fix'
import type { UniverRuntime } from './univer-state'

export const MOVE_ENTER_TAB_COMMAND = 'sheet.command.move-selection-enter-tab'
const COMMIT_EDIT_BACKWARD_ID = 'genoffice.command.commit-edit-backward'

type Selections = readonly ISelectionWithStyle[]

function sameBlock(range: IRange, primary: ISelectionCell): boolean {
  return (
    range.startRow === primary.startRow &&
    range.endRow === primary.endRow &&
    range.startColumn === primary.startColumn &&
    range.endColumn === primary.endColumn
  )
}

/** 'cell': upstream's step, repaired afterwards (keeps its Tab-run origin); null: upstream's as is. */
export function backwardStepKind(selections: Selections): 'cell' | 'wrap' | null {
  const first = selections[0]
  if (!first?.primary) return null
  const { range, primary } = first
  if (primary.startRow !== range.startRow || primary.startColumn !== range.startColumn) return null
  return selections.length === 1 && sameBlock(range, primary) ? 'cell' : 'wrap'
}

export function wrapToLastCell(
  selections: Selections,
  cellAt: (row: number, column: number) => ISelectionCell,
): ISelectionWithStyle[] {
  const last = selections.length - 1
  return selections.map((selection, index) => {
    if (index !== last) return { ...selection, primary: null }
    const cell = cellAt(selection.range.endRow, selection.range.endColumn)
    return {
      ...selection,
      primary: { ...cell, actualRow: cell.startRow, actualColumn: cell.startColumn },
    }
  })
}

/** The step upstream left at index -1 of a payload that lost its active cell. */
export function strandedBackwardStep(selections: Selections): ISelectionWithStyle | null {
  if (selections.length !== 1 || selections[0]?.primary) return null
  const stranded = (selections as unknown as Record<number, ISelectionWithStyle | undefined>)[-1]
  return stranded?.primary ? stranded : null
}

/** The cell or formula-bar editor, not an editor embedded in a dialog. */
function whenCellEditing(contextService: IContextService): boolean {
  return (
    whenSheetEditorActivated(contextService) &&
    !contextService.getContextValue(FOCUSING_EDITOR_STANDALONE)
  )
}

export function installBackwardTab(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const commandService = injector.get(ICommandService)
  /// the key whose commit is in flight, and whose move is to be turned around
  let backwardCommit: KeyCode | null = null
  let committing = false

  const commitEditBackward: ICommand<{ keycode: KeyCode }> = {
    id: COMMIT_EDIT_BACKWARD_ID,
    type: CommandType.COMMAND,
    handler: (_accessor, params) => {
      if (!params) return false
      backwardCommit = params.keycode
      committing = true
      try {
        // a formula being typed holds the editor open
        injector.get(IEditorBridgeService).disableForceKeepVisible()
        return commandService.syncExecuteCommand(SetCellEditVisibleOperation.id, {
          visible: false,
          eventType: DeviceInputEventType.Keyboard,
          keycode: params.keycode,
        })
      } finally {
        committing = false
      }
    },
  }
  const disposables = [commandService.registerCommand(commitEditBackward)]
  const shortcutService = injector.get(IShortcutService)
  for (const keycode of [KeyCode.TAB, KeyCode.ENTER]) {
    disposables.push(
      shortcutService.registerShortcut({
        id: COMMIT_EDIT_BACKWARD_ID,
        binding: keycode | MetaKeys.SHIFT,
        preconditions: whenCellEditing,
        staticParameters: { keycode },
      }),
    )
  }

  const listener = runtime.univerAPI.addEvent(
    runtime.univerAPI.Event.BeforeCommandExecute,
    (event) => {
      if (event.id === SetCellEditVisibleOperation.id) {
        // a refused commit never sends its move; the next one must not inherit it
        if (!committing) backwardCommit = null
        return
      }
      if (event.id === SetSelectionsOperation.id) {
        const params = event.params as { selections?: ISelectionWithStyle[] } | undefined
        const stranded = params?.selections ? strandedBackwardStep(params.selections) : null
        if (params && stranded) params.selections = [stranded]
        return
      }
      if (event.id !== MOVE_ENTER_TAB_COMMAND) return
      const params = event.params as { direction?: Direction; keycode?: KeyCode } | undefined
      if (!params) return
      if (backwardCommit !== null) {
        if (params.keycode === backwardCommit) {
          if (params.direction === Direction.RIGHT) params.direction = Direction.LEFT
          else if (params.direction === Direction.DOWN) params.direction = Direction.UP
        }
        backwardCommit = null
      }
      if (params.direction !== Direction.LEFT && params.direction !== Direction.UP) return
      const target = getSheetCommandTarget(injector.get(IUniverInstanceService))
      if (!target) return
      const selections = injector.get(SheetsSelectionsService).getCurrentSelections()
      const kind = backwardStepKind(selections)
      if (kind === 'cell') {
        if (moveWouldWrap(params.direction, selections[0]!.range, target.worksheet)) {
          event.cancel = true
        }
        return
      }
      if (kind !== 'wrap') return
      event.cancel = true
      queueMicrotask(() => {
        commandService.syncExecuteCommand(SetSelectionsOperation.id, {
          unitId: target.unitId,
          subUnitId: target.subUnitId,
          type: SelectionMoveType.MOVE_END,
          selections: wrapToLastCell(selections, (row, column) =>
            getCellAtRowCol(row, column, target.worksheet),
          ),
          reveal: true,
        })
      })
    },
  )
  return {
    dispose() {
      listener.dispose()
      for (const disposable of disposables) disposable.dispose()
    },
  }
}
