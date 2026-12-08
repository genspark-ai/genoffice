/**
 * Routes an entry typed with a leading `+` or `-` through the path Univer keeps for `=`
 * (genoffice#3065): the commit hands the editor's text over with `=` in front,
 * and picking a cell puts the `=` into the editor first, since Univer's
 * reference picking only works on text that starts with it.
 */
import {
  DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY,
  DOCS_NORMAL_EDITOR_UNIT_ID_KEY,
  Direction,
  FOCUSING_FX_BAR_EDITOR,
  ICommandService,
  IContextService,
  IUniverInstanceService,
  UniverInstanceType,
  isTextFormat,
  type IDocumentData,
} from '@univerjs/core'
import { CoverContentCommand, IEditorService } from '@univerjs/docs-ui'
import { IDefinedNamesService, IFunctionService, LexerTreeBuilder } from '@univerjs/engine-formula'
import { IRenderManagerService } from '@univerjs/engine-render'
import { KeyCode } from '@univerjs/ui'
import {
  EditingRenderController,
  ExpandSelectionCommand,
  IEditorBridgeService,
  MoveSelectionCommand,
  SetCellEditVisibleArrowOperation,
} from '@univerjs/sheets-ui'
import { RefSelectionsRenderService } from '@univerjs/sheets-formula-ui'
import { flushSync } from 'react-dom'

import {
  signedEntryTakesReference,
  signedSnapshotAsFormula,
  type SignedEntryDeps,
} from './leading-sign-formula'
import { getNumberSeparators } from './number-separators'
import type { UniverRuntime } from './univer-state'

const END = /\r\n$/
const ARROWS = new Map([
  [KeyCode.ARROW_LEFT, Direction.LEFT],
  [KeyCode.ARROW_RIGHT, Direction.RIGHT],
  [KeyCode.ARROW_UP, Direction.UP],
  [KeyCode.ARROW_DOWN, Direction.DOWN],
])

type SubmitEdit = (this: unknown, snapshot: IDocumentData, wholeSelection?: boolean) => unknown

export function installLeadingSignFormula(runtime: UniverRuntime): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const instances = injector.get(IUniverInstanceService)
  const editorBridge = injector.get(IEditorBridgeService)
  const editorService = injector.get(IEditorService)
  const functions = injector.get(IFunctionService)
  const definedNames = injector.get(IDefinedNamesService)

  const entryDeps = (unitId: string): SignedEntryDeps => ({
    lexer: injector.get(LexerTreeBuilder) as unknown as SignedEntryDeps['lexer'],
    isFunction: (name) => {
      const token = name.toUpperCase()
      return functions.hasExecutor(token) || functions.getDescriptions().has(token)
    },
    isDefinedName: (name) => definedNames.getValueByName(unitId, name) != null,
    separators: getNumberSeparators(),
  })

  // null while no cell is being edited or the cell is formatted as Text
  const editedUnit = (): string | null => {
    const state = editorBridge.getEditCellState()
    if (!state) return null
    const sheet = runtime.univerAPI.getActiveWorkbook()?.getSheetBySheetId(state.sheetId)
    const style = sheet?.getSheet().getComposedCellStyle(state.row, state.column)
    return isTextFormat(style?.n?.pattern) ? null : state.unitId
  }

  const prototype = EditingRenderController.prototype as unknown as { _submitEdit: SubmitEdit }
  const submitEdit = prototype._submitEdit
  const wrapped: SubmitEdit = function (snapshot, wholeSelection) {
    const unitId = editedUnit()
    const entry = unitId === null ? snapshot : signedSnapshotAsFormula(snapshot, entryDeps(unitId))
    return submitEdit.call(this, entry, wholeSelection)
  }
  if (typeof submitEdit === 'function') prototype._submitEdit = wrapped

  const focusedEntry = () => {
    if (!editorBridge.isVisible().visible) return null
    const id = instances.getCurrentUnitOfType(UniverInstanceType.UNIVER_DOC)?.getUnitId()
    if (id !== DOCS_NORMAL_EDITOR_UNIT_ID_KEY && id !== DOCS_FORMULA_BAR_EDITOR_UNIT_ID_KEY)
      return null
    const editor = editorService.getEditor(id)
    const ranges = editor?.getSelectionRanges() ?? []
    const caret = ranges[0]?.startOffset
    if (!editor || ranges.length !== 1 || caret == null || ranges[0]!.endOffset !== caret)
      return null
    const text = (editor.getDocumentData().body?.dataStream ?? '').replace(END, '')
    return { id, editor, text, caret }
  }

  const setEntry = (id: string, text: string, caret: number): void => {
    // synchronously, so the picking that the `=` switches on is in place before the grid sees the click
    flushSync(() => {
      injector.get(ICommandService).syncExecuteCommand(CoverContentCommand.id, {
        unitId: id,
        body: { dataStream: text },
        segmentId: '',
        textRanges: [],
      })
      editorService.getEditor(id)?.setSelectionRanges([{ startOffset: caret, endOffset: caret }])
    })
  }

  const startPicking = (): { id: string; text: string; caret: number } | null => {
    const entry = focusedEntry()
    const unitId = entry && editedUnit()
    if (!entry || !unitId) return null
    if (!signedEntryTakesReference(entry.text, entry.caret, entryDeps(unitId))) return null
    setEntry(entry.id, `=${entry.text}`, entry.caret + 1)
    return entry
  }

  const gridRender = () => {
    const unitId = runtime.univerAPI.getActiveWorkbook()?.getId()
    return unitId ? injector.get(IRenderManagerService).getRenderById(unitId) : undefined
  }
  // Univer redraws the picked ranges from the editor's text 30 ms after picking
  // switches on, which would drop the range this press is making; it skips the
  // redraw while its own flag says a range is being dragged.
  const holdPickedRange = (held: boolean): void => {
    const picks = gridRender()?.with(RefSelectionsRenderService)
    if (picks) (picks as unknown as { _selectionMoving: boolean })._selectionMoving = held
  }

  const listeners = new AbortController()
  const onPointerDown = (event: PointerEvent): void => {
    if (event.button !== 0 || !(event.target instanceof Element)) return
    const onGrid = event.target === gridRender()?.engine.getCanvasElement()
    if (!onGrid && !event.target.closest('[data-u-comp=slide-tab-item]')) return
    const entry = startPicking()
    if (!entry || !onGrid) return
    holdPickedRange(true)
    window.addEventListener(
      'pointerup',
      () => {
        holdPickedRange(false)
        // a press that picked nothing (a scrollbar drag) leaves the entry as typed
        const now = focusedEntry()
        if (now?.id === entry.id && now.text === `=${entry.text}`)
          setEntry(entry.id, entry.text, entry.caret)
      },
      { once: true, signal: listeners.signal },
    )
  }
  window.addEventListener('pointerdown', onPointerDown, { capture: true, signal: listeners.signal })

  // Univer's own test for an arrow that leaves the cell instead of moving the caret
  const arrowLeavesCell = (): boolean => {
    const editing = gridRender()?.with(EditingRenderController)
    return (
      (editing as unknown as { _cursorChange?: number } | undefined)?._cursorChange === 1 &&
      !injector.get(IContextService).getContextValue(FOCUSING_FX_BAR_EDITOR)
    )
  }
  // The shortcut that ends the edit has already been chosen when this runs, so
  // the arrow is replayed as the reference move Univer makes after `=`.
  const arrows = runtime.univerAPI.addEvent(
    runtime.univerAPI.Event.BeforeCommandExecute,
    (event) => {
      if (event.id !== SetCellEditVisibleArrowOperation.id) return
      const { keycode, isShift } = (event.params ?? {}) as { keycode?: KeyCode; isShift?: boolean }
      const direction = keycode === undefined ? undefined : ARROWS.get(keycode)
      const entry = direction === undefined || !arrowLeavesCell() ? null : focusedEntry()
      const unitId = entry && editedUnit()
      if (!entry || !unitId) return
      if (!signedEntryTakesReference(entry.text, entry.caret, entryDeps(unitId))) return
      event.cancel = true
      queueMicrotask(() => {
        if (!startPicking()) return
        const commandService = injector.get(ICommandService)
        if (isShift)
          void commandService.executeCommand(ExpandSelectionCommand.id, {
            direction,
            extra: 'formula-editor',
          })
        else
          void commandService.executeCommand(MoveSelectionCommand.id, {
            direction,
            extra: 'formula-editor',
            fromCurrentSelection: true,
          })
      })
    },
  )

  return {
    dispose() {
      listeners.abort()
      arrows.dispose()
      if (prototype._submitEdit === wrapped) prototype._submitEdit = submitEdit
    },
  }
}
