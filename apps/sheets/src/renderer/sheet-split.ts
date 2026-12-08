import { CommandType, IUndoRedoService, type IUndoRedoItem } from '@univerjs/core'
import { IRenderManagerService, SHEET_VIEWPORT_KEY } from '@univerjs/engine-render'

import { SET_FROZEN_MUTATION } from './app-constants'
import type { UniverRuntime } from './univer-state'

/// View ▸ Split, as in Excel: the window is cut above and left of the active
/// cell into panes, and the top and left panes scroll on their own.
///
/// Univer has no split panes, only freeze, so a split is drawn as a freeze
/// whose frozen block is the rows (columns) the top (left) pane shows. Univer
/// lets that block start anywhere, not only at row 1, and the main pane still
/// scrolls above it, so moving the block under the wheel is the top pane
/// scrolling. The split itself is kept here, outside the sheet's freeze, and
/// every set-frozen mutation that carries split values is marked VIEW_SPLIT,
/// so the edit journal never records one as the sheet's freeze:
///   - the split's own changes are bare mutations: they push no undo step;
///   - a row or column inserted, removed or moved before the split line makes
///     Univer move the frozen block with its own set-frozen mutation; that one
///     is marked before it runs, and so is the undo step it lands in, so undo
///     and redo replay the split's values marked too;
///   - such a replay after the split ended puts the sheet's freeze back;
///   - Freeze Panes (any freeze command) ends the split first, so the freeze
///     it sets, and the one its undo puts back, are the sheet's own;
///   - turning the split off puts back the freeze the sheet had before.
/// Excel stores a split in the file; GenOffice does not yet, so a saved
/// workbook reopens unsplit.

/** marks a set-frozen mutation as a view split, not the sheet's freeze */
export const VIEW_SPLIT = '__viewSplit'

export interface FreezeSpec {
  readonly startRow: number
  readonly startColumn: number
  readonly ySplit: number
  readonly xSplit: number
}

/** Univer's "nothing frozen" */
export const NO_FREEZE: FreezeSpec = { startRow: -1, startColumn: -1, ySplit: 0, xSplit: 0 }

/// Univer's commands that set the sheet's own freeze: Freeze Panes and its
/// variants, Unfreeze, the dragged freeze bar
const FREEZE_COMMANDS = new Set([
  'sheet.command.set-frozen',
  'sheet.command.cancel-frozen',
  'sheet.command.set-selection-frozen',
])
const UNDO_REDO = new Set(['univer.command.undo', 'univer.command.redo'])

/** a set-frozen mutation's params; Univer adds the command that ran it as `trigger` */
interface FrozenParams {
  unitId?: string
  subUnitId?: string
  startRow?: number
  startColumn?: number
  ySplit?: number
  xSplit?: number
  trigger?: string
  [VIEW_SPLIT]?: boolean
}

function freezeOf(params: FrozenParams): FreezeSpec {
  return {
    startRow: params.startRow ?? -1,
    startColumn: params.startColumn ?? -1,
    ySplit: params.ySplit ?? 0,
    xSplit: params.xSplit ?? 0,
  }
}

/** whether a set-frozen mutation's params are a view split */
export function isViewSplit(params: unknown): boolean {
  return Boolean(params && (params as Record<string, unknown>)[VIEW_SPLIT] === true)
}

export interface SplitInput {
  /// the active cell
  readonly row: number
  readonly column: number
  /// the first and last rows and columns the window shows
  readonly firstRow: number
  readonly firstColumn: number
  readonly lastRow: number
  readonly lastColumn: number
}

/**
 * Where Excel splits: above and left of the active cell. A cell on the
 * window's top row splits only left of it, one in its first column only above
 * it, and the top-left cell splits the window into four equal panes.
 */
export function splitAtCell(input: SplitInput): FreezeSpec {
  let rows = input.row - input.firstRow
  let columns = input.column - input.firstColumn
  if (rows <= 0 && columns <= 0) {
    rows = Math.max(1, Math.floor((input.lastRow - input.firstRow + 1) / 2))
    columns = Math.max(1, Math.floor((input.lastColumn - input.firstColumn + 1) / 2))
  }
  rows = Math.max(0, rows)
  columns = Math.max(0, columns)
  return {
    startRow: rows > 0 ? input.firstRow + rows : -1,
    startColumn: columns > 0 ? input.firstColumn + columns : -1,
    ySplit: rows,
    xSplit: columns,
  }
}

/**
 * The split after the top pane (rows) or left pane (columns) scrolled by
 * `delta` lines: the pane keeps its size and shows the next lines, never
 * before the first one or past `limit`.
 */
export function scrollSplitPane(
  split: FreezeSpec,
  axis: 'rows' | 'columns',
  delta: number,
  limit: number,
): FreezeSpec {
  if (axis === 'rows') {
    if (split.ySplit <= 0) return split
    const startRow = Math.min(
      Math.max(split.ySplit, split.startRow + delta),
      Math.max(split.ySplit, limit),
    )
    return startRow === split.startRow ? split : { ...split, startRow }
  }
  if (split.xSplit <= 0) return split
  const startColumn = Math.min(
    Math.max(split.xSplit, split.startColumn + delta),
    Math.max(split.xSplit, limit),
  )
  return startColumn === split.startColumn ? split : { ...split, startColumn }
}

/**
 * The main pane's scroll after the split moved: where it was, unless that is
 * now inside the top (left) pane, whose last line the main pane cannot show
 * above. Scroll positions count from the split, as Univer's do.
 */
export function mainPaneScroll(
  scroll: { row: number; column: number },
  split: FreezeSpec,
): { row: number; column: number } {
  return {
    row: split.ySplit > 0 ? Math.max(scroll.row, split.startRow - split.ySplit) : scroll.row,
    column:
      split.xSplit > 0 ? Math.max(scroll.column, split.startColumn - split.xSplit) : scroll.column,
  }
}

/// lines a wheel notch moves a pane, as the main grid moves three rows
const WHEEL_ROWS = 3
const WHEEL_COLUMNS = 1
/// pixels of wheel travel that make one notch (trackpads send small deltas)
const WHEEL_NOTCH = 40

interface ViewportLike {
  readonly left: number
  readonly top: number
  readonly width: number
  readonly height: number
}

interface SplitWorksheet {
  getSheetId(): string
  getMaxRows(): number
  getMaxColumns(): number
  getSheet(): {
    getUnitId(): string
    getFreeze(): { startRow: number; startColumn: number; ySplit: number; xSplit: number }
  }
}

export interface SplitController {
  /** turns the split on at the active cell, or off; returns whether it is now on */
  toggle(): boolean
  /** turns it off, putting back the sheet's own freeze */
  end(): void
  /** the sheet the split is on, or null */
  sheetId(): string | null
  /** the split's freeze, or null */
  split(): FreezeSpec | null
  dispose(): void
}

/**
 * The split for the active sheet of `runtime`. `onChange` hears every on/off,
 * so the ribbon's Split button follows.
 */
export function installSplit(
  runtime: UniverRuntime,
  onChange: (active: boolean) => void,
): SplitController {
  let state: { sheetId: string; unitId: string; split: FreezeSpec; before: FreezeSpec } | null =
    null
  let wheelRows = 0
  let wheelColumns = 0
  /// set while the split sets the freeze itself
  let applying = false
  /// split values Univer set while moving the split line, whose undo step is still to be marked
  const unmarkedSteps = new Set<object>()
  /// sheets an undo or redo gave split values after their split ended, with the freeze to put back
  const restores = new Map<string, { unitId: string; before: FreezeSpec }>()

  const activeSheet = (): SplitWorksheet | null =>
    (runtime.univerAPI.getActiveWorkbook()?.getActiveSheet() as unknown as SplitWorksheet) ?? null

  const apply = (unitId: string, subUnitId: string, freeze: FreezeSpec): void => {
    applying = true
    try {
      runtime.univerAPI.syncExecuteCommand(SET_FROZEN_MUTATION, {
        unitId,
        subUnitId,
        ...freeze,
        [VIEW_SPLIT]: true,
      })
    } finally {
      applying = false
    }
  }

  /** a sheet's freeze as Univer holds it now */
  const currentFreeze = (unitId: string, sheetId: string): FreezeSpec | null => {
    const workbook = runtime.univerAPI.getActiveWorkbook()
    if (!workbook || workbook.getId() !== unitId) return null
    const sheet = workbook.getSheetBySheetId(sheetId) as unknown as SplitWorksheet | null
    const freeze = sheet?.getSheet().getFreeze()
    return freeze
      ? {
          startRow: freeze.startRow,
          startColumn: freeze.startColumn,
          ySplit: freeze.ySplit,
          xSplit: freeze.xSplit,
        }
      : null
  }

  /**
   * Marks the undo step a split-line move landed in: its set-frozen undo
   * holds the split's values from before the edit.
   */
  const markUndoStep = (): void => {
    let step: IUndoRedoItem | null
    try {
      step = runtime.univer.__getInjector().get(IUndoRedoService).pitchTopUndoElement() ?? null
    } catch {
      return
    }
    if (!step?.redoMutations.some((mutation) => unmarkedSteps.has(mutation.params as object))) {
      return
    }
    unmarkedSteps.clear()
    for (const mutation of [...step.undoMutations, ...step.redoMutations]) {
      if (mutation.id === SET_FROZEN_MUTATION && mutation.params) {
        ;(mutation.params as FrozenParams)[VIEW_SPLIT] = true
      }
    }
  }

  /**
   * Sorts every set-frozen mutation before it runs: the split's own, Univer
   * moving the split line, an undo or redo of either, or the sheet's freeze.
   */
  const onFrozen = (params: FrozenParams): void => {
    const sheetId = params.subUnitId
    if (!sheetId) return
    const follows = state?.sheetId === sheetId
    if (isViewSplit(params)) {
      // an undo or redo replays the split's values
      if (state && follows) {
        state = { ...state, split: freezeOf(params) }
      } else if (params.unitId && !restores.has(sheetId)) {
        const before = currentFreeze(params.unitId, sheetId)
        if (before) restores.set(sheetId, { unitId: params.unitId, before })
      }
      return
    }
    if (!state || !follows) return
    if (params.trigger && !UNDO_REDO.has(params.trigger) && !FREEZE_COMMANDS.has(params.trigger)) {
      // a row or column edit moved the split line: still the split
      params[VIEW_SPLIT] = true
      state = { ...state, split: freezeOf(params) }
      unmarkedSteps.add(params)
      return
    }
    // the sheet's own freeze (an undo or redo of one) takes the split's place
    state = null
    onChange(false)
  }

  /**
   * Moves the top/left pane and leaves the main pane on the rows it showed.
   * Univer resets the main pane's scroll whenever the freeze changes, so the
   * scroll is put back afterwards. The main pane's first row is its scroll
   * plus the split, and it cannot show rows above the top pane's last one:
   * a main pane sitting right under the top pane is pushed along with it.
   */
  const moveSplit = (unitId: string, sheetId: string, next: FreezeSpec): void => {
    const workbook = runtime.univerAPI.getActiveWorkbook() as unknown as {
      getScrollStateBySheetId(id: string):
        | {
            sheetViewStartRow?: number
            sheetViewStartColumn?: number
            offsetX?: number
            offsetY?: number
          }
        | null
        | undefined
    } | null
    let scroll: ReturnType<NonNullable<typeof workbook>['getScrollStateBySheetId']>
    try {
      scroll = workbook?.getScrollStateBySheetId(sheetId)
    } catch {
      // no scroll controller yet: the freeze still changes, nothing to put back
      scroll = null
    }
    apply(unitId, sheetId, next)
    if (!scroll) return
    const target = mainPaneScroll(
      { row: scroll.sheetViewStartRow ?? 0, column: scroll.sheetViewStartColumn ?? 0 },
      next,
    )
    runtime.univerAPI.syncExecuteCommand('sheet.operation.set-scroll', {
      unitId,
      sheetId,
      sheetViewStartRow: target.row,
      sheetViewStartColumn: target.column,
      offsetX: target.column === scroll.sheetViewStartColumn ? (scroll.offsetX ?? 0) : 0,
      offsetY: target.row === scroll.sheetViewStartRow ? (scroll.offsetY ?? 0) : 0,
    })
  }

  const end = (): void => {
    if (!state) return
    const { unitId, sheetId, before } = state
    state = null
    // the sheet's own freeze goes back as a view change too: it is what the
    // journal already holds, so recording it again would only dirty the file
    apply(unitId, sheetId, before)
    onChange(false)
  }

  const start = (): boolean => {
    const workbook = runtime.univerAPI.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    const active = workbook?.getActiveRange()
    if (!workbook || !sheet || !active) return false
    const visible = (
      sheet as unknown as {
        getVisibleRange(): {
          startRow: number
          endRow: number
          startColumn: number
          endColumn: number
        }
      }
    ).getVisibleRange()
    const model = (sheet as unknown as SplitWorksheet).getSheet()
    const freeze = model.getFreeze()
    const split = splitAtCell({
      row: active.getRow(),
      column: active.getColumn(),
      firstRow: visible.startRow,
      firstColumn: visible.startColumn,
      lastRow: visible.endRow,
      lastColumn: visible.endColumn,
    })
    state = {
      sheetId: sheet.getSheetId(),
      unitId: model.getUnitId(),
      split,
      before: {
        startRow: freeze.startRow,
        startColumn: freeze.startColumn,
        ySplit: freeze.ySplit,
        xSplit: freeze.xSplit,
      },
    }
    apply(state.unitId, state.sheetId, split)
    onChange(true)
    return true
  }

  /** the top and left panes' bounds on the canvas, and the canvas itself */
  const paneGeometry = (): {
    canvas: HTMLCanvasElement
    top: ViewportLike | null
    left: ViewportLike | null
    corner: ViewportLike | null
  } | null => {
    const workbook = runtime.univerAPI.getActiveWorkbook()
    if (!workbook) return null
    try {
      const render = runtime.univer
        .__getInjector()
        .get(IRenderManagerService)
        .getRenderById(workbook.getId())
      if (!render) return null
      const viewport = (key: string): ViewportLike | null => {
        const found = render.scene.getViewport(key) as unknown as
          (ViewportLike & { isActive?: boolean }) | undefined
        return found && found.isActive !== false && found.width > 0 && found.height > 0
          ? found
          : null
      }
      return {
        canvas: render.engine.getCanvasElement(),
        top: viewport(SHEET_VIEWPORT_KEY.VIEW_MAIN_TOP),
        left: viewport(SHEET_VIEWPORT_KEY.VIEW_MAIN_LEFT),
        corner: viewport(SHEET_VIEWPORT_KEY.VIEW_MAIN_LEFT_TOP),
      }
    } catch {
      return null
    }
  }

  const inside = (box: ViewportLike | null, x: number, y: number): boolean =>
    Boolean(
      box && x >= box.left && x < box.left + box.width && y >= box.top && y < box.top + box.height,
    )

  // The wheel over the top or left pane scrolls that pane: captured before
  // Univer's own handler, which would scroll the main pane instead.
  const onWheel = (event: WheelEvent): void => {
    if (!state) return
    const sheet = activeSheet()
    if (!sheet || sheet.getSheetId() !== state.sheetId) return
    const geometry = paneGeometry()
    if (!geometry || event.target !== geometry.canvas) return
    const bounds = geometry.canvas.getBoundingClientRect()
    const x = event.clientX - bounds.left
    const y = event.clientY - bounds.top
    const overTop = inside(geometry.top, x, y) || inside(geometry.corner, x, y)
    const overLeft = inside(geometry.left, x, y) || inside(geometry.corner, x, y)
    if (!overTop && !overLeft) return
    // vertical travel scrolls the top pane, horizontal (or Shift+wheel) the left one
    const horizontal = event.shiftKey ? event.deltaY : event.deltaX
    const vertical = event.shiftKey ? 0 : event.deltaY
    let split = state.split
    if (overTop && vertical !== 0) {
      wheelRows += vertical
      const notches = Math.trunc(wheelRows / WHEEL_NOTCH)
      if (notches !== 0) {
        wheelRows -= notches * WHEEL_NOTCH
        split = scrollSplitPane(split, 'rows', notches * WHEEL_ROWS, sheet.getMaxRows() - 1)
      }
    }
    if (overLeft && horizontal !== 0) {
      wheelColumns += horizontal
      const notches = Math.trunc(wheelColumns / WHEEL_NOTCH)
      if (notches !== 0) {
        wheelColumns -= notches * WHEEL_NOTCH
        split = scrollSplitPane(
          split,
          'columns',
          notches * WHEEL_COLUMNS,
          sheet.getMaxColumns() - 1,
        )
      }
    }
    event.preventDefault()
    event.stopPropagation()
    if (split !== state.split) {
      state = { ...state, split }
      moveSplit(state.unitId, state.sheetId, split)
    }
  }
  window.addEventListener('wheel', onWheel, { capture: true, passive: false })

  const onBefore = runtime.univerAPI.onBeforeCommandExecute(
    (command: { id?: string; params?: unknown }) => {
      const id = command?.id ?? ''
      if (FREEZE_COMMANDS.has(id)) {
        // Freeze Panes while split: the split goes first, so the command
        // records the sheet's own freeze as the one its undo puts back
        const target = (command.params as FrozenParams | undefined)?.subUnitId
        if (state && (target ?? activeSheet()?.getSheetId()) === state.sheetId) end()
        return
      }
      if (id === SET_FROZEN_MUTATION && !applying && command.params) {
        onFrozen(command.params as FrozenParams)
      }
    },
  )

  const onCommand = runtime.univerAPI.onCommandExecuted(
    (command: { id?: string; type?: CommandType }) => {
      const id = command?.id ?? ''
      // a split belongs to the sheet it was made on, as Excel keeps it per window
      if (id === 'sheet.operation.set-worksheet-active' && state) {
        const sheet = activeSheet()
        if (sheet && sheet.getSheetId() !== state.sheetId) end()
      }
      if (unmarkedSteps.size && command?.type === CommandType.COMMAND) markUndoStep()
      if (restores.size && UNDO_REDO.has(id)) {
        // the split these values were for has ended: the sheet's freeze returns
        for (const [sheetId, { unitId, before }] of [...restores]) {
          restores.delete(sheetId)
          if (state?.sheetId !== sheetId) apply(unitId, sheetId, before)
        }
      }
    },
  )

  return {
    toggle: () => {
      if (state) {
        end()
        return false
      }
      return start()
    },
    end,
    sheetId: () => state?.sheetId ?? null,
    split: () => state?.split ?? null,
    dispose: () => {
      window.removeEventListener('wheel', onWheel, { capture: true })
      onBefore?.dispose?.()
      onCommand?.dispose?.()
    },
  }
}
