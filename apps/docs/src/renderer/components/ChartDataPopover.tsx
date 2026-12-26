/**
 * The data of the selected chart, in a small grid under it: rows are series,
 * columns are categories. It opens by itself after Insert > Chart, and from
 * "Edit data" on a selected chart. The grid shows what the chart's node holds,
 * so undo and other edits show up in it; only the text of the cell being typed
 * in is held here.
 *
 * Mounted at the app root with fixed positioning, like AiAskPopover.
 */
import React, {
  memo,
  useCallback,
  useEffect,
  useLayoutEffect,
  useReducer,
  useRef,
  useState,
} from 'react'
import { useImeEnterGuard } from '@genoffice/ui'
import type { Editor } from '@tiptap/core'
import { NodeSelection, type Transaction } from '@tiptap/pm/state'
import type { ChartDisplay, ChartSeries } from '@genoffice/docx-engine'
import { useI18n } from '../i18n/locale'
import { ANCHOR_REBASE_META } from '../editor/anchor-rebase'
import {
  CHART_DATA_POP,
  HEAD,
  MAX_CATEGORIES,
  MAX_SERIES,
  OPEN_CHART_DATA,
  addCategory,
  addSeries,
  canAddCategory,
  canAddSeries,
  canEditCell,
  canRemoveCategory,
  canRemoveSeries,
  cellText,
  chartDataHistory,
  chartDisplayAt,
  columnCount,
  commitChartData,
  parseCells,
  pasteCells,
  removeCategory,
  removeSeries,
  selectedChartPos,
  setCell,
  type ChartCommit,
  type GridCell,
} from '../editor/chart-data'

const GAP = 10
const EDGE = 8
/** a pagination pass moves the chart after the edit that caused it */
const SETTLE_MS = 180

interface Raw extends GridCell {
  text: string
}

type Box = Pick<DOMRect, 'left' | 'top' | 'right' | 'bottom'>
type Side = 'below' | 'above' | null

const chartDom = (editor: Editor, pos: number): HTMLElement | null => {
  const dom = editor.view.nodeDOM(pos)
  return dom instanceof HTMLElement ? dom : null
}

/** the part of the window the document shows in */
function documentPort(): Box {
  const port = document.querySelector('.editor-scroll')?.getBoundingClientRect()
  const usable = port && port.width > 0 && port.height > 0
  return {
    left: EDGE,
    right: window.innerWidth - EDGE,
    top: Math.max(EDGE, usable ? port.top + EDGE : 0),
    bottom: Math.min(window.innerHeight, usable ? port.bottom : Infinity) - EDGE,
  }
}

/** Under the chart, else over it, else where it covers the least of it. */
export function placeChartData(
  chart: Box,
  size: { width: number; height: number },
  port: Box,
  rtl: boolean,
  last: Side,
): { left: number; top: number; side: Side } {
  const { width, height } = size
  const clampX = (x: number) => Math.max(port.left, Math.min(x, port.right - width))
  const clampY = (y: number) => Math.max(port.top, Math.min(y, port.bottom - height))
  const left = clampX(rtl ? chart.right - width : chart.left)
  const below = chart.bottom + GAP
  const above = chart.top - GAP - height
  const fits = {
    below: below >= port.top && below + height <= port.bottom,
    above: above >= port.top && above + height <= port.bottom,
  }
  // a grid that grows stays on its side for as long as that has room
  const side: Side = last && fits[last] ? last : fits.below ? 'below' : fits.above ? 'above' : null
  if (side) return { left, top: side === 'below' ? below : above, side }
  const overlap = (x: number, y: number) =>
    Math.max(0, Math.min(x + width, chart.right) - Math.max(x, chart.left)) *
    Math.max(0, Math.min(y + height, chart.bottom) - Math.max(y, chart.top))
  const spots = [
    [left, clampY(below)],
    [clampX(chart.right + GAP), clampY(chart.top)],
    [clampX(chart.left - GAP - width), clampY(chart.top)],
    [left, clampY(above)],
  ] as const
  const best = spots.reduce((a, b) => (overlap(...b) < overlap(...a) ? b : a))
  return { left: best[0], top: best[1], side: null }
}

/** where the chart went in a transaction; null when it is gone */
function followChart(pos: number, transactions: readonly Transaction[], editor: Editor) {
  let at = pos
  for (const tr of transactions) {
    // a save can reload the document it wrote: the chart is in the same place
    if (tr.getMeta(ANCHOR_REBASE_META)) continue
    const start = tr.mapping.mapResult(at, 1)
    // an edit of the chart puts a new node in its place, a deletion puts nothing
    if (start.deletedAfter && tr.mapping.map(at + 1, 1) <= start.pos) return null
    at = start.pos
  }
  return chartDisplayAt(editor, at) ? at : null
}

function Glyph({ d }: { d: string }) {
  return (
    <svg
      viewBox="0 0 16 16"
      width={16}
      height={16}
      fill="none"
      stroke="currentColor"
      strokeWidth="1.2"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      <path d={d} />
    </svg>
  )
}
const CROSS = 'M4.5 4.5l7 7M11.5 4.5l-7 7'
const PLUS = 'M8 3.5v9M3.5 8h9'
const TABLE = 'M2.5 3.5h11v9h-11zM2.5 6.5h11M2.5 9.5h11M6.5 3.5v9'

/** what the cells call; one object for the life of the popover */
interface GridActions {
  focus(cell: GridCell): void
  blur(): void
  type(cell: GridCell, text: string): void
  compose(on: boolean, cell: GridCell, text: string): void
  key(cell: GridCell, e: React.KeyboardEvent<HTMLInputElement>): void
  paste(cell: GridCell, e: React.ClipboardEvent<HTMLInputElement>): void
  removeSeries(row: number): void
  removeCategory(col: number): void
}

interface CellProps {
  row: number
  col: number
  value: string
  label: string
  locked: boolean
  actions: GridActions
}

function Cell({ row, col, value, label, locked, actions }: CellProps) {
  const cell = { row, col }
  const isValue = row !== HEAD && col !== HEAD
  return (
    <input
      className="chart-data-cell"
      data-cell={`${row}:${col}`}
      value={value}
      aria-label={label}
      readOnly={locked}
      dir={isValue ? 'ltr' : 'auto'}
      inputMode={isValue ? 'decimal' : 'text'}
      autoComplete="off"
      spellCheck={false}
      onFocus={() => actions.focus(cell)}
      onBlur={actions.blur}
      onChange={(e) => actions.type(cell, e.target.value)}
      onCompositionStart={(e) => actions.compose(true, cell, e.currentTarget.value)}
      onCompositionEnd={(e) => actions.compose(false, cell, e.currentTarget.value)}
      onKeyDown={(e) => actions.key(cell, e)}
      onPaste={(e) => actions.paste(cell, e)}
    />
  )
}

interface RowProps {
  row: number
  series: ChartSeries
  /** the chart the row is of; a row is drawn again only when its own data changed */
  display: ChartDisplay
  cols: number
  raw: Raw | null
  removeTip: string | null
  actions: GridActions
}

const SeriesRow = memo(
  function SeriesRow({ row, display, cols, raw, removeTip, actions }: RowProps) {
    const name = cellText(display, { row, col: HEAD })
    const cell = (col: number, label: string) => (
      <Cell
        row={row}
        col={col}
        value={raw?.col === col ? raw.text : cellText(display, { row, col })}
        label={label}
        locked={!canEditCell(display, { row, col })}
        actions={actions}
      />
    )
    return (
      <tr>
        <th scope="row">
          {cell(HEAD, name)}
          {removeTip && (
            <button
              type="button"
              className="chart-data-remove"
              tabIndex={-1}
              aria-label={removeTip}
              data-tip={removeTip}
              onClick={() => actions.removeSeries(row)}
            >
              <Glyph d={CROSS} />
            </button>
          )}
        </th>
        {Array.from({ length: cols }, (_, col) => (
          <td key={col}>{cell(col, `${name}, ${display.categories[col] ?? col + 1}`)}</td>
        ))}
      </tr>
    )
  },
  (a, b) =>
    a.series === b.series &&
    a.display.categories === b.display.categories &&
    a.row === b.row &&
    a.cols === b.cols &&
    a.raw === b.raw &&
    a.removeTip === b.removeTip &&
    a.actions === b.actions,
)

interface Props {
  editor: Editor
  /** runs the Select Data command, which opens this on the selected chart */
  onEditData: () => void
}

export function ChartDataPopover({ editor, onEditData }: Props): React.JSX.Element | null {
  const { t } = useI18n()
  const [openPos, setOpenPos] = useState<number | null>(null)
  const [raw, setRaw] = useState<Raw | null>(null)
  const [, redraw] = useReducer((n: number) => n + 1, 0)
  const boxRef = useRef<HTMLDivElement>(null)
  const buttonRef = useRef<HTMLButtonElement>(null)
  const ime = useImeEnterGuard()

  const posRef = useRef<number | null>(null)
  const sideRef = useRef<Side>(null)
  /** the cell to focus once it is drawn */
  const focusNext = useRef<GridCell | null>(null)
  /** the edits of one visit to a cell are one undo step */
  const visit = useRef(0)
  const visitEdited = useRef(false)
  /** text an input method is still putting together: not in the chart yet */
  const composing = useRef<Raw | null>(null)

  const show = useCallback((pos: number | null) => {
    posRef.current = pos
    setOpenPos(pos)
  }, [])

  const commit = useCallback(
    (change: (display: ChartDisplay) => ChartDisplay, how: ChartCommit): boolean => {
      const pos = posRef.current
      const display = pos === null ? null : chartDisplayAt(editor, pos)
      return !!display && commitChartData(editor, pos!, change(display), how)
    },
    [editor],
  )

  const commitText = useCallback(
    (cell: GridCell, text: string) => {
      const done = commit((d) => setCell(d, cell, text), {
        session: `chart-data-${visit.current}`,
        fresh: !visitEdited.current,
      })
      if (done) visitEdited.current = true
    },
    [commit],
  )

  const close = useCallback(
    (refocus: boolean) => {
      const pending = composing.current
      composing.current = null
      if (pending) commitText(pending, pending.text)
      const pos = posRef.current
      sideRef.current = null
      setRaw(null)
      show(null)
      if (!refocus || editor.isDestroyed) return
      if (pos !== null && chartDisplayAt(editor, pos) && selectedChartPos(editor) !== pos)
        editor.view.dispatch(
          editor.state.tr.setSelection(NodeSelection.create(editor.state.doc, pos)),
        )
      editor.view.focus()
    },
    [editor, commitText, show],
  )

  const place = useCallback(() => {
    if (editor.isDestroyed) return
    const pop = boxRef.current
    const pos = posRef.current
    if (pop && pos !== null) {
      const chart = chartDom(editor, pos)?.getBoundingClientRect()
      if (!chart) return
      const spot = placeChartData(
        chart,
        { width: pop.offsetWidth, height: pop.offsetHeight },
        documentPort(),
        getComputedStyle(pop).direction === 'rtl',
        sideRef.current,
      )
      sideRef.current = spot.side
      pop.style.left = `${spot.left}px`
      pop.style.top = `${spot.top}px`
      return
    }
    const button = buttonRef.current
    const selected = selectedChartPos(editor)
    if (!button || selected === null) return
    const chart = chartDom(editor, selected)?.getBoundingClientRect()
    if (!chart) return
    const port = documentPort()
    // over the top right corner: the move handle has the left one, Ask AI and the resize
    // handle the bottom right
    const top = Math.max(port.top, chart.top - 6 - button.offsetHeight)
    const left = Math.min(chart.right, port.right) - button.offsetWidth
    button.style.left = `${Math.max(port.left, left)}px`
    button.style.top = `${top}px`
    const shown = chart.bottom > port.top + button.offsetHeight && chart.top < port.bottom
    button.style.visibility = shown ? 'visible' : 'hidden'
  }, [editor])

  // the document moves on under the popover: follow the chart, close with it
  useEffect(() => {
    let settle = 0
    const onTransaction = ({
      transaction,
      appendedTransactions,
    }: {
      transaction: Transaction
      appendedTransactions?: readonly Transaction[]
    }) => {
      const pos = posRef.current
      if (pos !== null && transaction.docChanged) {
        const next = followChart(pos, [transaction, ...(appendedTransactions ?? [])], editor)
        const hadFocus = !!boxRef.current?.contains(document.activeElement)
        if (next === null) {
          composing.current = null
          close(false)
          // an undone insert took the grid the user was in
          if (hadFocus) editor.view.focus()
        } else show(next)
      }
      redraw()
      window.clearTimeout(settle)
      settle = window.setTimeout(place, SETTLE_MS)
    }
    const onOpen = (e: Event) => {
      const pos = (e as CustomEvent<number>).detail
      const display = editor.isEditable ? chartDisplayAt(editor, pos) : null
      if (!display) return
      sideRef.current = null
      setRaw(null)
      focusNext.current = { row: 0, col: columnCount(display) > 0 ? 0 : HEAD }
      show(pos)
      redraw()
    }
    editor.on('transaction', onTransaction)
    editor.on('focus', redraw)
    editor.on('blur', redraw)
    editor.on('update', redraw)
    window.addEventListener(OPEN_CHART_DATA, onOpen)
    window.addEventListener('resize', place)
    // capture: the document scrolls in a pane of its own
    window.addEventListener('scroll', place, { capture: true, passive: true })
    return () => {
      window.clearTimeout(settle)
      editor.off('transaction', onTransaction)
      editor.off('focus', redraw)
      editor.off('blur', redraw)
      editor.off('update', redraw)
      window.removeEventListener(OPEN_CHART_DATA, onOpen)
      window.removeEventListener('resize', place)
      window.removeEventListener('scroll', place, { capture: true })
    }
  }, [editor, close, place, show])

  const open = openPos !== null

  // a press elsewhere closes it and goes where it was aimed
  useEffect(() => {
    if (!open) return
    const dom = editor.view.dom
    dom.classList.add('chart-data-open')
    const onPointerDown = (e: PointerEvent) => {
      const target = e.target as Node
      const pos = posRef.current
      if (boxRef.current?.contains(target)) return
      if (pos !== null && chartDom(editor, pos)?.contains(target)) return
      close(false)
    }
    document.addEventListener('pointerdown', onPointerDown, true)
    return () => {
      dom.classList.remove('chart-data-open')
      document.removeEventListener('pointerdown', onPointerDown, true)
    }
  }, [editor, open, close])

  const focusCell = useCallback(({ row, col }: GridCell): boolean => {
    const input = boxRef.current?.querySelector<HTMLInputElement>(`[data-cell="${row}:${col}"]`)
    if (!input) return false
    input.focus({ preventScroll: true })
    input.select()
    // only the grid scrolls to it, never the page behind
    const grid = input.closest('.chart-data-scroll')
    const head = grid?.querySelector('th')
    if (grid && head) {
      const g = grid.getBoundingClientRect()
      const c = input.getBoundingClientRect()
      const h = head.getBoundingClientRect()
      const rtl = getComputedStyle(grid).direction === 'rtl'
      const from = g.left + (rtl || col === HEAD ? 0 : h.width)
      const to = g.right - (rtl && col !== HEAD ? h.width : 0)
      if (c.left < from) grid.scrollLeft -= from - c.left
      else if (c.right > to) grid.scrollLeft += c.right - to
      if (row !== HEAD && c.top < g.top + h.height) grid.scrollTop -= g.top + h.height - c.top
      else if (c.bottom > g.bottom) grid.scrollTop += c.bottom - g.bottom
    }
    return true
  }, [])

  useLayoutEffect(() => {
    place()
    const cell = focusNext.current
    if (cell && focusCell(cell)) focusNext.current = null
  })

  const actionsRef = useRef<GridActions | null>(null)
  actionsRef.current ??= {
    focus: () => {
      visit.current++
      visitEdited.current = false
      setRaw(null)
    },
    blur: () => {
      composing.current = null
      setRaw(null)
    },
    type: (cell, text) => {
      if (cell.row === HEAD && cell.col === HEAD) return
      setRaw({ ...cell, text })
      if (composing.current) composing.current = { ...cell, text }
      else commitText(cell, text)
    },
    compose: (on, cell, text) => {
      if (on) {
        ime.handleCompositionStart()
        composing.current = { ...cell, text }
        return
      }
      ime.handleCompositionEnd()
      // closing the popover has already taken the text
      if (!composing.current) return
      composing.current = null
      commitText(cell, text)
    },
    key: (cell, e) => {
      if (ime.isImeConfirm(e.nativeEvent)) return
      const down = e.key === 'Enter' || e.key === 'ArrowDown'
      if ((!down && e.key !== 'ArrowUp') || e.metaKey || e.ctrlKey || e.altKey) return
      e.preventDefault()
      const up = e.key === 'ArrowUp' || (e.key === 'Enter' && e.shiftKey)
      focusCell({ row: cell.row + (up ? -1 : 1), col: cell.col })
    },
    paste: (cell, e) => {
      const text = e.clipboardData.getData('text/plain')
      const cells = parseCells(text)
      const single = cells.length <= 1 && (cells[0]?.length ?? 0) <= 1
      // one value goes in as text does, unless a spreadsheet quoted it for a break or a quote inside
      if (single && !/^"[^]*(?:[\t\r\n]|"")[^]*"/.test(text)) return
      e.preventDefault()
      setRaw(null)
      visitEdited.current = false
      commit((d) => pasteCells(d, cell, cells), { fresh: true, name: 'paste' })
      visitEdited.current = false
    },
    removeSeries: (row) => {
      focusNext.current = { row: Math.max(0, row - 1), col: HEAD }
      commit((d) => removeSeries(d, row), { fresh: true })
    },
    removeCategory: (col) => {
      focusNext.current = { row: HEAD, col: Math.max(0, col - 1) }
      commit((d) => removeCategory(d, col), { fresh: true })
    },
  }
  const actions = actionsRef.current

  if (editor.isDestroyed || !editor.isEditable) return null

  const display = open ? chartDisplayAt(editor, openPos) : null
  if (!display) {
    if (!editor.isFocused || selectedChartPos(editor) === null) return null
    return (
      <button
        ref={buttonRef}
        type="button"
        className="ai-ask-trigger chart-data-trigger"
        // the document keeps the focus and the chart its selection
        onMouseDown={(e) => e.preventDefault()}
        onClick={onEditData}
      >
        <Glyph d={TABLE} />
        {t('ribbonChartEditData')}
      </button>
    )
  }

  const cols = Math.min(columnCount(display), MAX_CATEGORIES)
  const rows = display.series.slice(0, MAX_SERIES)
  const addCol = canAddCategory(display)
  const addRow = canAddSeries(display)
  const removeCol = canRemoveCategory(display) ? t('ribbonChartRemoveCategory') : null
  const removeRow = canRemoveSeries(display) ? t('ribbonChartRemoveSeries') : null
  const title = t('ribbonChartData')

  return (
    <div
      ref={boxRef}
      className={CHART_DATA_POP}
      role="dialog"
      aria-label={title}
      onKeyDown={(e) => {
        if (ime.isImeConfirm(e.nativeEvent)) return
        const key = e.key.toLowerCase()
        if (key === 'escape') {
          e.preventDefault()
          e.stopPropagation()
          close(true)
        } else if ((e.metaKey || e.ctrlKey) && !e.altKey && (key === 'z' || key === 'y')) {
          e.preventDefault()
          e.stopPropagation()
          setRaw(null)
          chartDataHistory(editor, key === 'y' || e.shiftKey ? 'redo' : 'undo')
        }
      }}
    >
      <div className="chart-data-head">
        <span>{title}</span>
        <button
          type="button"
          className="chart-data-btn"
          aria-label={t('ribbonClose')}
          data-tip={t('ribbonClose')}
          onClick={() => close(true)}
        >
          <Glyph d={CROSS} />
        </button>
      </div>
      <div className="chart-data-scroll">
        <table>
          <thead>
            <tr>
              <th>
                <Cell
                  row={HEAD}
                  col={HEAD}
                  value=""
                  label={title}
                  locked={false}
                  actions={actions}
                />
              </th>
              {Array.from({ length: cols }, (_, col) => {
                const cell = { row: HEAD, col }
                const text = cellText(display, cell)
                return (
                  <th key={col} scope="col">
                    <Cell
                      {...cell}
                      value={raw?.row === HEAD && raw.col === col ? raw.text : text}
                      label={text || String(col + 1)}
                      locked={!canEditCell(display, cell)}
                      actions={actions}
                    />
                    {removeCol && (
                      <button
                        type="button"
                        className="chart-data-remove"
                        tabIndex={-1}
                        aria-label={removeCol}
                        data-tip={removeCol}
                        onClick={() => actions.removeCategory(col)}
                      >
                        <Glyph d={CROSS} />
                      </button>
                    )}
                  </th>
                )
              })}
              {addCol && (
                <th className="chart-data-add">
                  <button
                    type="button"
                    className="chart-data-btn"
                    aria-label={t('ribbonChartAddCategory')}
                    data-tip={t('ribbonChartAddCategory')}
                    onClick={() => {
                      focusNext.current = { row: HEAD, col: columnCount(display) }
                      commit(addCategory, { fresh: true })
                    }}
                  >
                    <Glyph d={PLUS} />
                  </button>
                </th>
              )}
            </tr>
          </thead>
          <tbody>
            {rows.map((series, row) => (
              <SeriesRow
                key={row}
                row={row}
                series={series}
                display={display}
                cols={cols}
                raw={raw?.row === row ? raw : null}
                removeTip={removeRow}
                actions={actions}
              />
            ))}
            {addRow && (
              <tr>
                <th className="chart-data-add">
                  <button
                    type="button"
                    className="chart-data-btn"
                    aria-label={t('ribbonChartAddSeries')}
                    data-tip={t('ribbonChartAddSeries')}
                    onClick={() => {
                      // the open of a stock chart goes in first
                      const row = display.kind === 'stock' ? 0 : display.series.length
                      focusNext.current = { row, col: HEAD }
                      commit(addSeries, { fresh: true })
                    }}
                  >
                    <Glyph d={PLUS} />
                  </button>
                </th>
              </tr>
            )}
          </tbody>
        </table>
      </div>
    </div>
  )
}
