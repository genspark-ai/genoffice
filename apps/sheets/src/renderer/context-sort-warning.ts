import { ICommandService } from '@univerjs/core'
import { SetSelectionsOperation, SheetsSelectionsService } from '@univerjs/sheets'

import { t } from './i18n/locale'
import { sortExpansionOffer } from './ribbon-actions'
import type { LazyWorkbookState, UniverRuntime } from './univer-state'

/// The engine's right-click "Sort ascending" and "Sort descending": the two that sort the
/// selection as it is. Its "Expand ascending / descending" take the data around it by themselves,
/// and its Custom Sort asks its own question (engine-dialogs.ts).
const CONTEXT_SORT = /^sheet\.command\.sort-range-(asc|desc)-ctx$/

/**
 * The Sort Warning in front of the engine's right-click Sort ascending and
 * Sort descending. They sort the selection alone, by the column of its current
 * cell: on part of a block of data that takes the column away from its rows,
 * as the ribbon's Sort A to Z did. Where the ribbon would ask (see
 * sortExpansionOffer), the command is held back and the same question asked.
 * With the answer the engine's own command runs after all, over the selection
 * as it was or grown sideways; the current cell stays where it is, so the
 * column sorted by is the one the engine would have taken. Cancel leaves the
 * command held back. One row, a selection with nothing next to it and a sort
 * that is going to be refused are not asked about and go on as before.
 */
export function installContextSortWarning(
  runtime: UniverRuntime,
  deps: {
    /// What the gates on sorting read; null for a workbook without a file.
    readonly state: () => LazyWorkbookState | null
    /// Opens the Sort Warning: `answer` gets true for "expand the selection", false for
    /// "continue with the current selection", and is not called on Cancel.
    readonly askSortExpansion: (answer: (expand: boolean) => void) => void
    readonly setMessage: (message: string) => void
  },
): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  let replaying = false
  return runtime.univerAPI.addEvent(runtime.univerAPI.Event.BeforeCommandExecute, (event) => {
    if (replaying || !CONTEXT_SORT.test(event.id)) return
    const workbook = runtime.univerAPI.getActiveWorkbook()
    const worksheet = workbook?.getActiveSheet()
    // the selection the engine is about to sort
    const selection = injector.get(SheetsSelectionsService).getCurrentLastSelection()
    if (!workbook || !worksheet || !selection) return
    // one row is refused by the engine, as before
    if (selection.range.endRow <= selection.range.startRow) return
    const expansion = sortExpansionOffer(
      deps.state(),
      worksheet,
      worksheet.getRange(selection.range),
    )
    if (!expansion) return
    event.cancel = true
    const { id, params } = event
    deps.askSortExpansion((expand) => {
      try {
        const commandService = injector.get(ICommandService)
        if (expand) {
          const { startColumn, endColumn } = expansion.range
          commandService.syncExecuteCommand(SetSelectionsOperation.id, {
            unitId: workbook.getId(),
            subUnitId: worksheet.getSheetId(),
            selections: [
              {
                range: { ...selection.range, startColumn, endColumn },
                primary: selection.primary,
                style: null,
              },
            ],
          })
        }
        // before-execute listeners run inside the call, so the guard only needs to span it
        replaying = true
        try {
          void commandService.executeCommand(id, params)
        } finally {
          replaying = false
        }
      } catch (error: unknown) {
        deps.setMessage(error instanceof Error ? error.message : t('appCommandFailed'))
      }
    })
  })
}
