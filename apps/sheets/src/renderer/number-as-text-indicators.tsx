/**
 * Excel's "Number Stored as Text" error checking on top of Univer's built-in
 * green corner triangles (its numfmt and force-string interceptors already
 * mark flagged cells; markers are screen chrome and never reach save, print
 * or export). This module adds what the triangles lack: hovering a marked
 * cell shows a localized card with Convert / Ignore actions. The card reads
 * the marker the grid actually paints, so the two cannot disagree. Ignoring
 * is a per-session view aid; it writes nothing into the workbook.
 */
import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import {
  CellValueType,
  getNumfmtParseValueFilter,
  InterceptorEffectEnum,
  isRealNum,
  IUniverInstanceService,
  UniverInstanceType,
  type IDisposable,
  type Workbook,
} from '@univerjs/core'
import { IRenderManagerService } from '@univerjs/engine-render'
import { SheetSkeletonManagerService } from '@univerjs/preset-sheets-core'
import { INTERCEPTOR_POINT, RefRangeService, SheetInterceptorService } from '@univerjs/sheets'
import { HoverManagerService } from '@univerjs/sheets-ui'

import { useI18n } from './i18n/locale'
import type { UniverRuntime } from './univer-state'

/** The card survives the gap between the cell and itself for this long. */
const CARD_GRACE_MS = 350
const TEXT_TO_NUMBER_COMMAND = 'sheet.command.text-to-number'
const SET_RANGE_VALUES_COMMAND = 'sheet.command.set-range-values'

export interface NumberTextConversion {
  /** Univer's own command converts it; otherwise the parsed value is written. */
  readonly plain: boolean
  readonly value?: number
  readonly pattern?: string
}

/**
 * How a marked cell becomes a number. Univer's command only takes plain
 * digits, yet its marker also flags text such as 20% or 1,234.56: those are
 * written the way typing them would, value plus the format they imply.
 */
export function numberTextConversion(value: unknown): NumberTextConversion | null {
  if (value == null || value === '') return null
  if (isRealNum(value as string | number)) return { plain: true }
  if (typeof value !== 'string') return null
  const parsed = getNumfmtParseValueFilter(value)
  if (typeof parsed?.v !== 'number') return null
  return { plain: false, value: parsed.v, ...(parsed.z ? { pattern: parsed.z } : {}) }
}

export interface IgnoredCell {
  readonly unitId: string
  readonly sheetId: string
  row: number
  col: number
  /** An ignore covers the value it was given for, not whatever lands there later. */
  readonly value: string
}

const cellKey = (unitId: string, sheetId: string, row: number, col: number): string =>
  `${unitId}\n${sheetId}\n${row}:${col}`

export class NumberAsTextIgnores {
  private readonly cells = new Set<IgnoredCell>()
  private index: Map<string, IgnoredCell> | null = null

  get size(): number {
    return this.cells.size
  }

  private at(unitId: string, sheetId: string, row: number, col: number): IgnoredCell | undefined {
    if (!this.index) {
      this.index = new Map()
      for (const cell of this.cells) {
        this.index.set(cellKey(cell.unitId, cell.sheetId, cell.row, cell.col), cell)
      }
    }
    return this.index.get(cellKey(unitId, sheetId, row, col))
  }

  has(unitId: string, sheetId: string, row: number, col: number, value: unknown): boolean {
    return this.at(unitId, sheetId, row, col)?.value === String(value)
  }

  add(unitId: string, sheetId: string, row: number, col: number, value: unknown): IgnoredCell {
    const previous = this.at(unitId, sheetId, row, col)
    if (previous) this.cells.delete(previous)
    const cell: IgnoredCell = { unitId, sheetId, row, col, value: String(value) }
    this.cells.add(cell)
    this.index = null
    return cell
  }

  /** Follows the cell through a structural edit; `null` when it was deleted. */
  relocate(cell: IgnoredCell, to: { row: number; col: number } | null): void {
    if (to) {
      cell.row = to.row
      cell.col = to.col
    } else {
      this.cells.delete(cell)
    }
    this.index = null
  }

  removeUnit(unitId: string): void {
    for (const cell of this.cells) if (cell.unitId === unitId) this.cells.delete(cell)
    this.index = null
  }

  includes(cell: IgnoredCell): boolean {
    return this.cells.has(cell)
  }
}

export interface NumberAsTextHover {
  readonly sheetId: string
  readonly row: number
  readonly col: number
  readonly clientX: number
  readonly clientY: number
  convert(): void
  ignore(): void
}

interface Options {
  readonly onHover: (hover: NumberAsTextHover | null) => void
}

export function installNumberAsTextIndicators(
  runtime: UniverRuntime,
  options: Options,
): { dispose(): void } {
  const injector = runtime.univer.__getInjector()
  const instances = injector.get(IUniverInstanceService)
  const refRanges = injector.get(RefRangeService)
  const ignores = new NumberAsTextIgnores()
  const watchers = new Map<IgnoredCell, IDisposable>()

  const interceptor = injector
    .get(SheetInterceptorService)
    .intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
      // Univer adds the green tl marker at priority 10; interceptors compose
      // highest-first and the last writer owns the field, so the strip sits below.
      priority: 0,
      effect: InterceptorEffectEnum.Style,
      handler: (cell, position, next) => {
        if (ignores.size === 0 || !cell?.markers?.tl) return next(cell)
        const { unitId, subUnitId, row, col, rawData } = position
        if (!ignores.has(unitId, subUnitId, row, col, rawData?.v)) return next(cell)
        const { tl: _tl, ...markers } = cell.markers
        return next({ ...cell, markers })
      },
    })

  const refresh = (): void => {
    const workbook = runtime.univerAPI.getActiveWorkbook()
    const workbookId = workbook?.getId()
    const sheetId = workbook?.getActiveSheet()?.getSheetId()
    if (!workbookId || !sheetId) return
    try {
      const render = injector.get(IRenderManagerService).getRenderById(workbookId)
      const skeletons = render?.with(SheetSkeletonManagerService)
      // Marker state is not a document mutation, so nothing invalidates the
      // cached buffers for it: the skeleton param must be marked dirty before
      // reCalculate, and every component's cache canvas force-flushed (the
      // same full invalidation the dark-mode switch performs) — a plain
      // makeDirty repaints by blitting the stale buffer back.
      skeletons?.makeDirty({ sheetId, commandId: '' }, true)
      skeletons?.reCalculate()
      render?.components?.forEach((component) => {
        component.makeForceDirty?.(true)
        component.makeDirty(true)
      })
      render?.scene?.makeDirty(true)
    } catch {
      // Render modules may not exist yet during workbook replacement.
    }
  }

  /** The cell as the grid paints it: marked, and not ignored. */
  const marked = (workbook: Workbook, sheetId: string, row: number, col: number): boolean =>
    instances.getUnit(workbook.getUnitId()) === workbook &&
    Boolean(workbook.getSheetBySheetId(sheetId)?.getCell(row, col)?.markers?.tl)

  let lastKey = ''
  const dismiss = (): void => {
    lastKey = ''
    options.onHover(null)
  }

  const pruneWatchers = (): void => {
    for (const [watched, watcher] of watchers) {
      if (ignores.includes(watched)) continue
      watcher.dispose()
      watchers.delete(watched)
    }
  }

  const convert = (workbook: Workbook, sheetId: string, row: number, col: number): void => {
    if (!marked(workbook, sheetId, row, col)) return
    const conversion = numberTextConversion(
      workbook.getSheetBySheetId(sheetId)?.getCellRaw(row, col)?.v,
    )
    if (!conversion) return
    const target = { unitId: workbook.getUnitId(), subUnitId: sheetId }
    const range = { startRow: row, endRow: row, startColumn: col, endColumn: col }
    dismiss()
    if (conversion.plain) {
      void runtime.univerAPI.executeCommand(TEXT_TO_NUMBER_COMMAND, { ...target, ranges: [range] })
      return
    }
    void runtime.univerAPI.executeCommand(SET_RANGE_VALUES_COMMAND, {
      ...target,
      range,
      value: {
        v: conversion.value,
        t: CellValueType.NUMBER,
        ...(conversion.pattern ? { s: { n: { pattern: conversion.pattern } } } : {}),
      },
    })
  }

  const ignore = (workbook: Workbook, sheetId: string, row: number, col: number): void => {
    if (!marked(workbook, sheetId, row, col)) return
    const unitId = workbook.getUnitId()
    const value = workbook.getSheetBySheetId(sheetId)?.getCellRaw(row, col)?.v
    const cell = ignores.add(unitId, sheetId, row, col, value)
    pruneWatchers()
    watchers.set(
      cell,
      refRanges.watchRange(
        unitId,
        sheetId,
        { startRow: row, endRow: row, startColumn: col, endColumn: col },
        (_before, after) => {
          ignores.relocate(cell, after ? { row: after.startRow, col: after.startColumn } : null)
        },
      ),
    )
    dismiss()
    refresh()
  }

  const unitDisposed = instances
    .getTypeOfUnitDisposed$(UniverInstanceType.UNIVER_SHEET)
    .subscribe((workbook) => {
      // Loads reuse deterministic unit ids, so a reopened file must not inherit these.
      ignores.removeUnit(workbook.getUnitId())
      pruneWatchers()
      dismiss()
    })

  const hover = injector.get(HoverManagerService).currentCellPosWithEvent$.subscribe((cell) => {
    if (!cell) {
      if (lastKey) dismiss()
      return
    }
    const workbook = instances.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET)
    const { subUnitId: sheetId, row, col } = cell
    const isMarked = Boolean(workbook) && marked(workbook!, sheetId, row, col)
    const key = isMarked ? `${sheetId}:${row}:${col}` : ''
    if (key === lastKey) return
    lastKey = key
    const event = cell.event as { clientX?: number; clientY?: number }
    options.onHover(
      isMarked
        ? {
            sheetId,
            row,
            col,
            clientX: event.clientX ?? 0,
            clientY: event.clientY ?? 0,
            convert: () => convert(workbook!, sheetId, row, col),
            ignore: () => ignore(workbook!, sheetId, row, col),
          }
        : null,
    )
  })

  return {
    dispose() {
      interceptor.dispose()
      unitDisposed.unsubscribe()
      hover.unsubscribe()
      for (const watcher of watchers.values()) watcher.dispose()
      watchers.clear()
    },
  }
}

const CARD_WIDTH = 264
const CARD_ROOM = 160
const COMMENT_CARD_WIDTH = 280

/**
 * With a comment card below the pointer the card goes above both, else to
 * the left of them, else past the comment card: never over the pointer.
 */
export function numberTextCardPlace(
  x: number,
  y: number,
  raised: boolean,
  viewWidth: number,
  viewHeight: number,
): { left: number; top?: number; bottom?: number } {
  const left = Math.min(x + 14, Math.max(0, viewWidth - 300))
  const top = Math.min(y + 14, Math.max(0, viewHeight - CARD_ROOM))
  if (!raised) return { left, top }
  const commentTop = Math.min(y + 14, Math.max(0, viewHeight - 200))
  const above = Math.min(y - 14, commentTop - 8)
  if (above >= CARD_ROOM) return { left, bottom: viewHeight - above }
  const before = Math.min(x - 14, left - 8) - CARD_WIDTH
  if (before >= 0) return { left: before, top }
  const after = left + COMMENT_CARD_WIDTH + 8
  if (after + CARD_WIDTH <= viewWidth) return { left: after, top }
  // Too narrow for both cards side by side: hide as little of the comment as possible.
  return -before <= after + CARD_WIDTH - viewWidth
    ? { left: 0, top }
    : { left: Math.max(0, viewWidth - CARD_WIDTH), top }
}

export function NumberAsTextCard({
  hover,
  raised,
}: {
  readonly hover: NumberAsTextHover | null
  /** Another hover card already sits below the pointer: open above it. */
  readonly raised: boolean
}): React.JSX.Element | null {
  const { t } = useI18n()
  const [shown, setShown] = useState<NumberAsTextHover | null>(hover)
  const timer = useRef<number | null>(null)
  const cancel = (): void => {
    if (timer.current !== null) window.clearTimeout(timer.current)
    timer.current = null
  }
  useEffect(() => {
    // An open card keeps its cell until the pointer rests elsewhere: the way
    // to its buttons crosses neighbouring cells, which may be marked too.
    setShown((current) => current ?? hover)
    if (timer.current !== null) window.clearTimeout(timer.current)
    const pending = window.setTimeout(() => setShown(hover), CARD_GRACE_MS)
    timer.current = pending
    return () => window.clearTimeout(pending)
  }, [hover])
  // Placement follows `raised` only while the pointer is on the card's cell:
  // leaving it drops the comment card, and the card must not move on the way.
  const [lifted, setLifted] = useState(raised)
  useLayoutEffect(() => {
    const onCell =
      hover !== null &&
      shown !== null &&
      hover.sheetId === shown.sheetId &&
      hover.row === shown.row &&
      hover.col === shown.col
    if (onCell) setLifted(raised)
  }, [hover, shown, raised])
  if (!shown) return null

  const run = (action: () => void) => (): void => {
    cancel()
    setShown(null)
    action()
  }
  const place = numberTextCardPlace(
    shown.clientX,
    shown.clientY,
    lifted,
    window.innerWidth,
    window.innerHeight,
  )
  return (
    <div
      className="num-text-card"
      style={place}
      role="dialog"
      aria-label={t('appNumTextTitle')}
      onPointerEnter={cancel}
      onPointerLeave={() => {
        cancel()
        timer.current = window.setTimeout(() => setShown(null), CARD_GRACE_MS)
      }}
    >
      <div className="num-text-card-title">{t('appNumTextTitle')}</div>
      <div className="num-text-card-body">{t('appNumTextBody')}</div>
      <div className="num-text-card-actions">
        <button type="button" className="num-text-card-convert" onClick={run(shown.convert)}>
          {t('appNumTextConvert')}
        </button>
        <button type="button" onClick={run(shown.ignore)}>
          {t('appNumTextIgnore')}
        </button>
      </div>
    </div>
  )
}
