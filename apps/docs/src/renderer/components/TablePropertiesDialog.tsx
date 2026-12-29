import { fieldLabel, NumberSpin, SpinField } from '@genoffice/ui'
import { Fragment, useState, type ReactNode } from 'react'
import { withStepName } from '../commands/undo-names'
import type { Editor } from '@tiptap/core'
import type { Command, Transaction } from '@tiptap/pm/state'
import { closeHistory } from '@tiptap/pm/history'
import { isInTable, selectedRect } from '@tiptap/pm/tables'
import type { TableAutoFitMode, TablePreferredWidth } from '@genoffice/docx-engine'
import { useI18n, type StringKey } from '../i18n/locale'
import {
  fixedTableWidthPx,
  setTableAutoFit,
  updateSelectedTableAttrs,
} from '../editor/table-properties'
import {
  pinRenderedColumnWidths,
  selectedTableWidthPx,
  setSelectedColumnPreferredWidth,
  setTablePreferredWidth,
} from '../editor/table-sizing'
import { preferredWidthOf, tableAutoFitModeOf } from '../table-layout'
import {
  editableOrToast,
  moveCaretInTable,
  setCellProps,
  setRowProps,
  type CellVAlign,
} from '../editor/table-ops'
import { trapTab, useModalKeys } from './modal-keys'
import { usePanelHeight } from './panel-height'
import { LengthInput } from './LengthInput'
import { UNIT_NAME_KEYS, useMeasurement } from '../use-measurement'
import { Unavailable } from './Unavailable'

export const TABLE_AUTO_FIT_OPTIONS: Array<[TableAutoFitMode, StringKey]> = [
  ['contents', 'ribbonAutoFitContents'],
  ['window', 'ribbonAutoFitWindow'],
  ['fixed', 'ribbonFixedColumnWidth'],
]

export type TablePropertiesTab = 'table' | 'row' | 'column' | 'cell' | 'alt'

const TWIPS_PER_CM = 567
const PX_PER_CM = 96 / 2.54
const TABS: TablePropertiesTab[] = ['table', 'row', 'column', 'cell', 'alt']
const TAB_LABELS: Record<TablePropertiesTab, StringKey> = {
  table: 'ribbonTableData',
  row: 'ribbonTabRow',
  column: 'ribbonTabColumn',
  cell: 'ribbonTabCell',
  alt: 'ribbonTabAltText',
}

type TableWrapMode = 'none' | 'left' | 'right'
type TableAlign = 'left' | 'center' | 'right'

export interface TableValue {
  /** w:tblW; off = auto */
  width: PreferredWidth & { on: boolean }
  autoFit: TableAutoFitMode
  align: TableAlign
  /** w:bidiVisual: the columns run right to left */
  rtl: boolean
  wrap: TableWrapMode
  floatSuppressed: boolean
  positionXCm: number
  positionYCm: number
  distanceCm: number
  marginTopCm: number
  marginRightCm: number
  marginBottomCm: number
  marginLeftCm: number
}

const cmOf = (value: unknown, fallback = 0) =>
  +((Number.isFinite(Number(value)) ? Number(value) : fallback) / TWIPS_PER_CM).toFixed(2)

/** Word's widest table, 22 inches; a width needs to be more than nothing */
const MAX_TABLE_TWIPS = 31680
const MIN_TABLE_TWIPS = 15

/** the table's own width as the field shows it: a percent is a share of the text column */
function tableWidthOf(width: TablePreferredWidth, drawnPx: number, sectionPx: number) {
  const tableCm = (sectionPx * 15) / TWIPS_PER_CM
  const cm =
    width.type === 'dxa'
      ? width.twips / TWIPS_PER_CM
      : width.type === 'pct'
        ? (width.pct / 100) * tableCm
        : (drawnPx * 15) / TWIPS_PER_CM
  return {
    on: width.type !== 'auto',
    inPct: width.type === 'pct',
    cm,
    pct: width.type === 'pct' ? width.pct : +((cm / (tableCm || 1)) * 100).toFixed(1),
    tableCm,
  }
}

/**
 * A table may be wider than the text column: a percent ends where the length does,
 * to the 1/50 of a percent that w:tblW counts in.
 */
const maxTablePct = (tableCm: number) =>
  Math.max(100, Math.round((MAX_TABLE_TWIPS / TWIPS_PER_CM / (tableCm || Infinity)) * 5000) / 50)

export function tableWidthValid({ on, inPct, pct, cm, tableCm }: TableValue['width']): boolean {
  if (!on) return true
  const twips = Math.round(cm * TWIPS_PER_CM)
  return inPct
    ? pct >= 1 && pct <= maxTablePct(tableCm)
    : twips >= MIN_TABLE_TWIPS && twips <= MAX_TABLE_TWIPS
}

/** AutoFit and the width say one thing: each mode picked brings the width it stands for */
export function pickAutoFit(
  value: TableValue,
  mode: TableAutoFitMode,
  widthTouched: boolean,
  /** the width Fixed leaves the table at when no width goes with it */
  gridCm = value.width.cm,
) {
  const { width } = value
  const keepsWidth = widthTouched && width.on
  const full = width.inPct && width.pct === 100
  const next: TableValue['width'] =
    mode === 'window'
      ? { ...width, on: true, inPct: true, pct: 100 }
      : mode === 'fixed'
        ? // on its own it holds the grid as drawn, which is a length
          keepsWidth
          ? width
          : { ...width, on: true, inPct: false, cm: gridCm }
        : { ...width, on: keepsWidth && !full }
  // what the mode itself does not set has to be applied after it
  const applyWidth = mode === 'fixed' ? keepsWidth : mode === 'contents' && next.on
  return { value: { ...value, autoFit: mode, width: next }, applyWidth }
}

/** a width edited off a fixed layout: 100% is AutoFit Window, any other one is not */
export function pickTableWidth(value: TableValue, width: TableValue['width']): TableValue {
  const window = width.on && width.inPct && width.pct === 100
  const autoFit = value.autoFit === 'fixed' ? 'fixed' : window ? 'window' : 'contents'
  return { ...value, width, autoFit }
}

/** dispatches everything one OK changes as one undo step, however long the layout takes */
function oneStepDispatch(editor: Editor): (tr: Transaction) => void {
  let first: Transaction | null = null
  return (tr) => {
    if (first) tr.setMeta('appendedTransaction', first)
    else closeHistory(tr)
    const before = editor.state.doc
    editor.view.dispatch(tr)
    if (!first && editor.state.doc !== before) first = tr
  }
}

export function tableValueOf(
  attrs: Record<string, unknown>,
  sectionPx = 0,
  drawnPx = Number(attrs.widthPx) || 0,
): TableValue {
  const margins = (attrs.cellMar as Record<string, number> | null) ?? {}
  const distance = (attrs.tblFloatDistance as Record<string, number> | null) ?? {}
  const wrap: TableWrapMode =
    attrs.tblFloat === 'left' || attrs.tblFloat === 'right'
      ? attrs.tblFloat
      : attrs.tblFloatSource === 'left' || attrs.tblFloatSource === 'right'
        ? attrs.tblFloatSource
        : 'none'
  return {
    width: tableWidthOf(preferredWidthOf(attrs), drawnPx, sectionPx),
    autoFit: tableAutoFitModeOf(attrs),
    align: attrs.tblAlign === 'center' || attrs.tblAlign === 'right' ? attrs.tblAlign : 'left',
    rtl: attrs.bidiVisual === true,
    wrap,
    floatSuppressed: attrs.tblFloatSuppressed === true,
    positionXCm: cmOf(attrs.tblFloatXTwips),
    positionYCm: cmOf(attrs.tblFloatYTwips),
    distanceCm: cmOf(distance.right ?? distance.left ?? distance.top ?? distance.bottom, 180),
    marginTopCm: cmOf(margins.top),
    marginRightCm: cmOf(margins.right, 108),
    marginBottomCm: cmOf(margins.bottom),
    marginLeftCm: cmOf(margins.left, 108),
  }
}

type TableGroup = 'width' | 'autoFit' | 'align' | 'direction' | 'wrap' | 'margins'

/** writes only the touched groups; the width measurement mirrors the ribbon's AutoFit path */
export function applyTableValue(
  editor: Editor,
  value: TableValue,
  touched: ReadonlySet<TableGroup>,
  sectionContentWidthPx: number,
  dispatch: (tr: Transaction) => void = oneStepDispatch(editor),
): void {
  if (!isInTable(editor.state) || touched.size === 0) return
  const run = (command: Command) => {
    editor.view.focus()
    command(editor.state, dispatch)
  }
  if (touched.has('autoFit')) {
    run(setTableAutoFit(value.autoFit, sectionContentWidthPx))
    // the fitted columns are what the save and a preferred width go by
    if (value.autoFit === 'contents') pinRenderedColumnWidths(editor.view, dispatch)
  }
  if (touched.has('width') && tableWidthValid(value.width)) {
    const { on, inPct, pct, cm } = value.width
    const width: TablePreferredWidth = !on
      ? { type: 'auto' }
      : inPct
        ? { type: 'pct', pct }
        : { type: 'dxa', twips: Math.round(cm * TWIPS_PER_CM) }
    run(setTablePreferredWidth(width, sectionContentWidthPx, value.autoFit))
  }
  const tableAttrs = editor.getAttributes('docTable')
  const patch: Record<string, unknown> = {}
  if (touched.has('align')) patch.tblAlign = value.align
  if (touched.has('direction') && value.rtl !== (tableAttrs.bidiVisual === true)) {
    patch.bidiVisual = value.rtl
    patch.bidiVisualEdited = true
  }
  if (touched.has('margins')) {
    const twips = (cm: number) => Math.max(0, Math.round(cm * TWIPS_PER_CM))
    patch.cellMar = {
      top: twips(value.marginTopCm),
      right: twips(value.marginRightCm),
      bottom: twips(value.marginBottomCm),
      left: twips(value.marginLeftCm),
    }
    patch.cellMarEdited = true
  }
  if (touched.has('wrap')) {
    let measuredWidthPx = Number(tableAttrs.widthPx) || 0
    if (!(measuredWidthPx > 0)) {
      try {
        const rect = selectedRect(editor.state)
        const tableDom = editor.view.nodeDOM(rect.tableStart - 1)
        if (tableDom instanceof HTMLElement) {
          const zoomEl = document.querySelector('.doc-zoom') as HTMLElement | null
          const zoom = zoomEl ? parseFloat(getComputedStyle(zoomEl).zoom || '1') || 1 : 1
          measuredWidthPx = tableDom.getBoundingClientRect().width / zoom
        }
      } catch {
        // a malformed table falls back to the section width below
      }
    }
    measuredWidthPx = Math.max(1, Math.round(measuredWidthPx || sectionContentWidthPx))
    const positionedWidthPx =
      value.autoFit === 'window' ? Math.round(sectionContentWidthPx) : measuredWidthPx
    const twips = (cm: number) => Math.max(0, Math.round(cm * TWIPS_PER_CM))
    const signedTwips = (cm: number) => Math.round(cm * TWIPS_PER_CM)
    const floatX =
      value.wrap === 'right' && Math.abs(value.positionXCm) < 0.001
        ? value.autoFit === 'window'
          ? 0
          : Math.max(0, Math.round((sectionContentWidthPx - positionedWidthPx) * 15))
        : signedTwips(value.positionXCm)
    const keepFloatSuppressed = value.floatSuppressed && value.wrap !== 'none'
    Object.assign(patch, {
      tblFloatWidthPx: value.wrap === 'right' ? positionedWidthPx : null,
      tblFloat: keepFloatSuppressed ? null : value.wrap,
      tblFloatSource: value.wrap,
      tblFloatSuppressed: keepFloatSuppressed,
      tblFloatXTwips: value.wrap === 'none' ? null : floatX,
      tblFloatYTwips: value.wrap === 'none' ? null : signedTwips(value.positionYCm),
      tblFloatHorzAnchor:
        value.wrap === 'none' ? null : (tableAttrs.tblFloatHorzAnchor ?? 'margin'),
      tblFloatVertAnchor:
        value.wrap === 'none' ? null : (tableAttrs.tblFloatVertAnchor ?? 'margin'),
      tblFloatDistance:
        value.wrap === 'none'
          ? null
          : {
              top: twips(value.distanceCm),
              right: twips(value.distanceCm),
              bottom: twips(value.distanceCm),
              left: twips(value.distanceCm),
            },
      tblFloatEdited: true,
    })
  }
  if (Object.keys(patch).length) run(updateSelectedTableAttrs(patch))
}

export interface RowValue {
  specifyHeight: boolean
  heightCm: number
  rule: 'atLeast' | 'exact'
  allowBreak: boolean
  repeatHeader: boolean
}

/** only the touched row fields are written; the header flag needs the first row as well */
export function rowPatchFor(
  row: RowValue,
  touched: ReadonlySet<keyof RowValue>,
  firstRow: boolean,
): Record<string, unknown> {
  const patch: Record<string, unknown> = {}
  if (touched.has('specifyHeight') || touched.has('heightCm') || touched.has('rule')) {
    patch.heightTwips =
      row.specifyHeight && row.heightCm > 0 ? Math.round(row.heightCm * TWIPS_PER_CM) : null
    patch.heightRule = row.specifyHeight ? row.rule : null
  }
  if (touched.has('allowBreak')) {
    patch.cantSplit = !row.allowBreak
    patch.cantSplitEdited = true
  }
  if (touched.has('repeatHeader') && firstRow) {
    patch.repeatHeader = row.repeatHeader
    patch.repeatHeaderEdited = true
  }
  return patch
}

export interface PreferredWidth {
  cm: number
  /** share of the table, used when the width is measured in percent */
  pct: number
  inPct: boolean
  /** the whole grid, what a percent is a share of */
  tableCm: number
}

/** Measure in: the width on screen is restated in the unit switched to */
export function measureWidthIn(
  width: PreferredWidth,
  inPct: boolean,
  maxPct = 100,
): PreferredWidth {
  if (inPct === width.inPct || !(width.tableCm > 0)) return { ...width, inPct }
  const pct = (width.cm / width.tableCm) * 100
  // one decimal, except that a width at the limit stays at the limit
  if (inPct) return { ...width, inPct, pct: pct > maxPct - 0.05 ? maxPct : +pct.toFixed(1) }
  // a percent nobody changed goes back to the length it was rounded from
  if (Math.abs(pct - width.pct) <= 0.05) return { ...width, inPct }
  return { ...width, inPct, cm: +((width.pct / 100) * width.tableCm).toFixed(2) }
}

const ALIGN_TILES: Array<[TableAlign, StringKey]> = [
  ['left', 'ribbonMarginLeft'],
  ['center', 'appTabCenter'],
  ['right', 'ribbonMarginRight'],
]
const WRAP_TILES: Array<[TableWrapMode, StringKey]> = [
  ['none', 'ribbonNone'],
  ['left', 'ribbonMarginLeft'],
  ['right', 'ribbonMarginRight'],
]
const V_ALIGN_TILES: Array<[CellVAlign, StringKey]> = [
  ['top', 'ribbonMarginTop'],
  ['center', 'appTabCenter'],
  ['bottom', 'ribbonMarginBottom'],
]

/** a small table among lines of text; `beside` runs the middle lines next to it */
function TableArt({ at, beside }: { at: TableAlign; beside?: boolean }) {
  const x = { left: 4, center: 15, right: 26 }[at]
  const text = at === 'left' ? 'M30 15h22M30 20h22M30 25h22' : 'M4 15h22M4 20h22M4 25h22'
  return (
    <svg viewBox="0 0 56 40" aria-hidden="true">
      <path className="pg-tile-text" d="M4 4h48M4 9h48M4 31h48M4 36h48" />
      {beside && <path className="pg-tile-text" d={text} />}
      <path
        className="pg-tile-ink"
        d={`M${x + (at === 'right' && beside ? 4 : 0)} 14h${beside ? 22 : 26}v12h-${beside ? 22 : 26}zm0 6h${beside ? 22 : 26}m-${beside ? 11 : 13}-6v12`}
      />
    </svg>
  )
}

/** a cell with two lines of text at its top, middle or bottom */
function CellArt({ at }: { at: CellVAlign }) {
  const y = { top: 9, center: 18, bottom: 27 }[at]
  return (
    <svg viewBox="0 0 56 40" aria-hidden="true">
      <path className="pg-tile-ink" d="M8 4h40v32H8z" />
      <path className="pg-tile-text" d={`M13 ${y}h30M13 ${y + 4}h20`} />
    </svg>
  )
}

function Tiles<T extends string>({
  name,
  label,
  items,
  value,
  art,
  onPick,
}: {
  name: string
  label: string
  items: Array<[T, StringKey]>
  value: T
  art: (item: T) => ReactNode
  onPick: (item: T) => void
}) {
  const { t } = useI18n()
  return (
    <div className="pg-tiles" role="radiogroup" aria-label={label}>
      {items.map(([item, labelKey]) => (
        <label key={item} className="pg-tile">
          <input type="radio" name={name} checked={value === item} onChange={() => onPick(item)} />
          <span className="pg-tile-sample">{art(item)}</span>
          <span className="pg-tile-name">{t(labelKey)}</span>
        </label>
      ))}
    </div>
  )
}

interface CellValue {
  width: PreferredWidth
  vAlign: CellVAlign
  sameMargins: boolean
  marginTopCm: number
  marginRightCm: number
  marginBottomCm: number
  marginLeftCm: number
  wrap: boolean
  /** w:tcFitText */
  fitText: boolean
}

interface Selection {
  top: number
  bottom: number
  left: number
  right: number
  rows: number
  cols: number
  row: RowValue
  width: PreferredWidth
  cell: CellValue
}

function selectionOf(editor: Editor, sectionContentWidthPx: number): Selection | null {
  if (!isInTable(editor.state)) return null
  const rect = selectedRect(editor.state)
  const rowNode = rect.table.child(rect.top)
  const cellPos = rect.map.map[rect.top * rect.map.width + rect.left]
  const cellNode = editor.state.doc.nodeAt(rect.tableStart + cellPos)
  const cellRect = rect.map.findCell(cellPos)
  const colwidth = cellNode?.attrs.colwidth as number[] | null
  const pct = rect.table.attrs.colWidthsPct as number[] | null
  const widthPx =
    colwidth?.[rect.left - cellRect.left] ??
    (pct?.length === rect.map.width ? (pct[rect.left] / 100) * sectionContentWidthPx : 0)
  const sharePct =
    pct?.length === rect.map.width
      ? (pct[rect.left] / pct.reduce((sum, p) => sum + p, 0)) * 100
      : 100 / rect.map.width
  const width: PreferredWidth = {
    cm: +(widthPx / PX_PER_CM).toFixed(2),
    pct: +sharePct.toFixed(1),
    inPct: !!cellNode?.attrs.widthPct,
    tableCm: sharePct > 0 ? widthPx / PX_PER_CM / (sharePct / 100) : 0,
  }
  const heightTwips = Number(rowNode.attrs.heightTwips) || 0
  const margins = (cellNode?.attrs.cellMar as Record<string, number> | null) ?? null
  const tableMargins = (rect.table.attrs.cellMar as Record<string, number> | null) ?? {}
  const vAlign = cellNode?.attrs.vAlign
  return {
    top: rect.top,
    bottom: rect.bottom,
    left: rect.left,
    right: rect.right,
    rows: rect.map.height,
    cols: rect.map.width,
    row: {
      specifyHeight: heightTwips > 0,
      heightCm: heightTwips > 0 ? cmOf(heightTwips) : 0,
      rule: rowNode.attrs.heightRule === 'exact' ? 'exact' : 'atLeast',
      allowBreak: !rowNode.attrs.cantSplit,
      repeatHeader: !!rowNode.attrs.repeatHeader,
    },
    width,
    cell: {
      width,
      vAlign: vAlign === 'center' || vAlign === 'bottom' ? vAlign : 'top',
      sameMargins: margins === null,
      marginTopCm: cmOf(margins?.top ?? tableMargins.top),
      marginRightCm: cmOf(margins?.right ?? tableMargins.right, 108),
      marginBottomCm: cmOf(margins?.bottom ?? tableMargins.bottom),
      marginLeftCm: cmOf(margins?.left ?? tableMargins.left, 108),
      wrap: !cellNode?.attrs.noWrap,
      fitText: !!cellNode?.attrs.fitText,
    },
  }
}

export function TablePropertiesDialog({
  editor,
  sectionContentWidthPx,
  initialTab = 'table',
  onClose,
}: {
  editor: Editor
  sectionContentWidthPx: number
  initialTab?: TablePropertiesTab
  onClose: () => void
}) {
  const { t } = useI18n()
  const [tab, setTab] = useState<TablePropertiesTab>(initialTab)
  const panel = usePanelHeight()
  const pickTab = (next: TablePropertiesTab) => {
    panel.hold()
    setTab(next)
  }
  const [tableValue, setTableValue] = useState(() =>
    tableValueOf(
      editor.getAttributes('docTable'),
      sectionContentWidthPx,
      selectedTableWidthPx(editor.state, sectionContentWidthPx),
    ),
  )
  const [tableTouched, setTableTouched] = useState<Set<TableGroup>>(() => new Set())
  // the row / column / cell tabs follow the caret (prev/next commit and move, like Word)
  const [sel, setSel] = useState(() => selectionOf(editor, sectionContentWidthPx))
  const [row, setRow] = useState<RowValue | null>(sel?.row ?? null)
  const [rowTouched, setRowTouched] = useState<Set<keyof RowValue>>(() => new Set())
  const [columnWidth, setColumnWidth] = useState<PreferredWidth | null>(sel?.width ?? null)
  const [columnTouched, setColumnTouched] = useState(false)
  const [cell, setCell] = useState<CellValue | null>(sel?.cell ?? null)
  const [cellTouched, setCellTouched] = useState<Set<keyof CellValue>>(() => new Set())
  // Word keeps cell margins, wrap and fit behind the Cell tab's Options button
  const [cellOptions, setCellOptions] = useState<{
    cell: CellValue
    touched: Set<keyof CellValue>
  } | null>(null)
  const cancelCellOptions = () => {
    if (!cellOptions) return
    setCell(cellOptions.cell)
    setCellTouched(cellOptions.touched)
    setCellOptions(null)
  }
  // the table's default cell margins sit behind the Table tab's Options button in the same way
  const [tableOptions, setTableOptions] = useState<{
    value: TableValue
    touched: Set<TableGroup>
  } | null>(null)
  const cancelTableOptions = () => {
    if (!tableOptions) return
    setTableValue(tableOptions.value)
    setTableTouched(tableOptions.touched)
    setTableOptions(null)
  }
  // Escape with the focus on neither dialog still only leaves Options
  const keys = useModalKeys(
    cellOptions ? cancelCellOptions : tableOptions ? cancelTableOptions : onClose,
  )
  const { unit, format } = useMeasurement()
  const tableAttrs = editor.getAttributes('docTable')
  const [altTitle, setAltTitle] = useState(String(tableAttrs.tblCaption ?? ''))
  const [altDescription, setAltDescription] = useState(String(tableAttrs.tblDescription ?? ''))
  const [altTouched, setAltTouched] = useState(false)

  const updateTable = (group: TableGroup, patch: Partial<TableValue>) => {
    setTableValue((current) => ({ ...current, ...patch }))
    setTableTouched((current) => new Set(current).add(group))
  }
  const updateRow = (patch: Partial<RowValue>) => {
    setRow((current) => (current ? { ...current, ...patch } : current))
    setRowTouched((current) => {
      const next = new Set(current)
      for (const key of Object.keys(patch) as Array<keyof RowValue>) next.add(key)
      return next
    })
  }
  const updateCell = (patch: Partial<CellValue>) => {
    setCell((current) => (current ? { ...current, ...patch } : current))
    setCellTouched((current) => {
      const next = new Set(current)
      for (const key of Object.keys(patch) as Array<keyof CellValue>) next.add(key)
      return next
    })
  }

  const chooseAutoFit = (mode: TableAutoFitMode) => {
    const picked = pickAutoFit(
      tableValue,
      mode,
      tableTouched.has('width'),
      (fixedTableWidthPx(editor.state, sectionContentWidthPx) * 15) / TWIPS_PER_CM,
    )
    const touched = new Set(tableTouched).add('autoFit')
    touched.delete('width')
    if (picked.applyWidth) touched.add('width')
    setTableValue(picked.value)
    setTableTouched(touched)
  }
  const updateTableWidth = (patch: Partial<TableValue['width']>) => {
    const next = pickTableWidth(tableValue, { ...tableValue.width, ...patch })
    const touched = new Set(tableTouched).add('width')
    // a mode the width moved on from is no longer the one picked
    if (next.autoFit !== tableValue.autoFit) touched.delete('autoFit')
    setTableValue(next)
    setTableTouched(touched)
  }
  const widthInvalid = tableTouched.has('width') && !tableWidthValid(tableValue.width)

  let dispatch: (tr: Transaction) => void = editor.view.dispatch
  const run = (command: Command) => {
    editor.view.focus()
    command(editor.state, dispatch)
  }
  const commitRow = () => {
    if (!row || rowTouched.size === 0) return
    const patch = rowPatchFor(row, rowTouched, sel?.top === 0)
    if (Object.keys(patch).length) run(setRowProps(patch))
    setRowTouched(new Set())
  }
  const commitWidth = (width: PreferredWidth) => {
    if (!((width.inPct ? width.pct : width.cm) > 0)) return
    run(
      setSelectedColumnPreferredWidth(
        width.inPct ? { pct: width.pct } : { px: Math.round(width.cm * PX_PER_CM) },
        sectionContentWidthPx,
      ),
    )
  }
  const commitColumn = () => {
    if (!columnTouched || !columnWidth) return
    commitWidth(columnWidth)
    setColumnTouched(false)
  }
  const commitCell = () => {
    if (!cell || cellTouched.size === 0) return
    if (cellTouched.has('width')) commitWidth(cell.width)
    const patch: Record<string, unknown> = {}
    if (cellTouched.has('vAlign')) patch.vAlign = cell.vAlign === 'top' ? null : cell.vAlign
    if (cellTouched.has('wrap')) patch.noWrap = cell.wrap ? null : true
    if (cellTouched.has('fitText')) patch.fitText = cell.fitText ? true : null
    const marginKeys: Array<keyof CellValue> = [
      'sameMargins',
      'marginTopCm',
      'marginRightCm',
      'marginBottomCm',
      'marginLeftCm',
    ]
    if (marginKeys.some((key) => cellTouched.has(key))) {
      const twips = (cm: number) => Math.max(0, Math.round(cm * TWIPS_PER_CM))
      patch.cellMar = cell.sameMargins
        ? null
        : {
            top: twips(cell.marginTopCm),
            right: twips(cell.marginRightCm),
            bottom: twips(cell.marginBottomCm),
            left: twips(cell.marginLeftCm),
          }
    }
    if (Object.keys(patch).length) run(setCellProps(patch))
    setCellTouched(new Set())
  }
  const commitAlt = () => {
    if (!altTouched) return
    run(
      updateSelectedTableAttrs({
        tblCaption: altTitle.trim() || null,
        tblDescription: altDescription.trim() || null,
        tblAltEdited: true,
      }),
    )
    setAltTouched(false)
  }
  const reload = () => {
    const next = selectionOf(editor, sectionContentWidthPx)
    setSel(next)
    setRow(next?.row ?? null)
    setColumnWidth(next?.width ?? null)
    setCell(next?.cell ?? null)
  }
  const step = (dRow: number, dCol: number) => {
    if (editor.isEditable) {
      commitRow()
      commitColumn()
      commitCell()
    }
    run(moveCaretInTable(dRow, dCol))
    reload()
  }
  const ok = () => {
    if (widthInvalid) return
    dispatch = oneStepDispatch(editor)
    if (editableOrToast(editor))
      withStepName('label:ribbonTableProperties', () => {
        applyTableValue(editor, tableValue, tableTouched, sectionContentWidthPx, dispatch)
        commitRow()
        commitColumn()
        commitCell()
        commitAlt()
      })
    onClose()
  }

  // dialog state stays in cm; the field shows and reads the preferred unit
  const cmInput = (
    value: number,
    onChange: (n: number) => void,
    opts: { min?: number; label: string; disabled?: boolean; autoFocus?: boolean },
  ) => (
    <label className="dlg-field">
      <span className="dlg-label">{opts.label}</span>
      <SpinField disabled={opts.disabled}>
        <LengthInput
          value={Math.round(value * TWIPS_PER_CM)}
          min={(opts.min ?? 0) * TWIPS_PER_CM}
          max={50 * TWIPS_PER_CM}
          disabled={opts.disabled}
          ariaLabel={opts.label}
          autoFocus={opts.autoFocus}
          live
          onCommit={(twips) => onChange((twips ?? 0) / TWIPS_PER_CM)}
        />
      </SpinField>
    </label>
  )
  const widthField = (
    width: PreferredWidth,
    onChange: (next: PreferredWidth) => void,
    // the table's own width can be off, and its range is checked instead of clamped
    box?: { on: boolean; toggle: (on: boolean) => void },
  ) => (
    <div className="table-properties-inline table-properties-width dlg-grid">
      <label className={`table-dialog-check dlg-label${box ? ' dlg-check' : ''}`}>
        {box ? (
          <input
            type="checkbox"
            name="table-preferred-width"
            checked={box.on}
            onChange={(e) => box.toggle(e.target.checked)}
          />
        ) : (
          <Unavailable id="table-properties.preferred-width-check">
            <input type="checkbox" checked disabled readOnly />
          </Unavailable>
        )}
        {t('ribbonPreferredWidth')}
      </label>
      {width.inPct ? (
        <span className="table-properties-pct">
          <NumberSpin unit="%" disabled={box && !box.on}>
            <input
              type="number"
              disabled={box && !box.on}
              min={1}
              max={box ? maxTablePct(width.tableCm) : 100}
              step={1}
              aria-label={t('ribbonPreferredWidth')}
              value={width.pct}
              onChange={(e) => onChange({ ...width, pct: Number(e.target.value) || 0 })}
            />
          </NumberSpin>
        </span>
      ) : (
        <SpinField disabled={box && !box.on}>
          <LengthInput
            value={Math.round(width.cm * TWIPS_PER_CM)}
            min={0}
            max={box ? undefined : 50 * TWIPS_PER_CM}
            disabled={box && !box.on}
            ariaLabel={t('ribbonPreferredWidth')}
            live
            onCommit={(twips) => onChange({ ...width, cm: (twips ?? 0) / TWIPS_PER_CM })}
          />
        </SpinField>
      )}
      <label className="dlg-field">
        <span className="dlg-label">{fieldLabel(t('ribbonMeasureIn'))}</span>
        <select
          value={width.inPct ? 'pct' : 'len'}
          disabled={box && !box.on}
          onChange={(e) =>
            onChange(
              measureWidthIn(
                width,
                e.target.value === 'pct',
                box ? maxTablePct(width.tableCm) : 100,
              ),
            )
          }
        >
          <option value="len">{t(UNIT_NAME_KEYS[unit])}</option>
          <option value="pct">{t('ribbonZoomPercent')}</option>
        </select>
      </label>
    </div>
  )
  const rangeLabel = (a: number, b: number, one: StringKey, many: StringKey) =>
    b - a > 1 ? t(many, { a: a + 1, b }) : t(one, { n: a + 1 })

  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      <div className="modal gs-form table-properties-dialog dlg pg-dlg" role="dialog">
        <h2>{t('ribbonTableProperties')}</h2>
        <div className="dlg-tabs" role="tablist">
          {TABS.map((k) => (
            <button
              key={k}
              type="button"
              role="tab"
              aria-selected={tab === k}
              className={tab === k ? 'active' : ''}
              onClick={() => pickTab(k)}
            >
              {t(TAB_LABELS[k])}
            </button>
          ))}
        </div>

        <div className="dlg-body">
          <div className="dlg-panel" ref={panel.ref} style={panel.style}>
            {tab === 'table' && (
              <>
                <section className="dlg-group">
                  <h3>{t('ribbonTablePropsSize')}</h3>
                  {widthField(tableValue.width, updateTableWidth, {
                    on: tableValue.width.on,
                    toggle: (on) => updateTableWidth({ on }),
                  })}
                  {widthInvalid && (
                    <div className="modal-error" role="alert">
                      {t('ribbonPreferredWidthOutOfRange', {
                        min: tableValue.width.inPct ? '1%' : format(MIN_TABLE_TWIPS),
                        max: tableValue.width.inPct
                          ? `${maxTablePct(tableValue.width.tableCm)}%`
                          : format(MAX_TABLE_TWIPS),
                      })}
                    </div>
                  )}
                </section>
                <section className="dlg-group">
                  <h3>{t('ribbonAutoFit')}</h3>
                  <div className="table-properties-segments">
                    {TABLE_AUTO_FIT_OPTIONS.map(([mode, label]) => (
                      <label key={mode} className="table-properties-segment dlg-check">
                        <input
                          type="radio"
                          name="table-autofit"
                          checked={tableValue.autoFit === mode}
                          onChange={() => chooseAutoFit(mode)}
                        />
                        <span className="table-properties-segment-label">{t(label)}</span>
                      </label>
                    ))}
                  </div>
                </section>
                <section className="dlg-group">
                  <h3>{t('ribbonGroupAlignment')}</h3>
                  <Tiles
                    name="table-align"
                    label={t('ribbonGroupAlignment')}
                    items={ALIGN_TILES}
                    value={tableValue.align}
                    art={(at) => <TableArt at={at} />}
                    onPick={(align) => updateTable('align', { align })}
                  />
                </section>
                <section className="dlg-group">
                  <h3>{t('ribbonWrapText')}</h3>
                  <Tiles
                    name="table-wrap"
                    label={t('ribbonWrapText')}
                    items={WRAP_TILES}
                    value={tableValue.wrap}
                    art={(wrap) => (
                      <TableArt at={wrap === 'none' ? 'left' : wrap} beside={wrap !== 'none'} />
                    )}
                    onPick={(wrap) => updateTable('wrap', { wrap })}
                  />
                  {tableValue.wrap !== 'none' && (
                    <div className="table-properties-grid dlg-grid">
                      {cmInput(
                        tableValue.positionXCm,
                        (n) => updateTable('wrap', { positionXCm: n }),
                        {
                          min: -50,
                          label: t('ribbonHorizontalPosition'),
                        },
                      )}
                      {cmInput(
                        tableValue.positionYCm,
                        (n) => updateTable('wrap', { positionYCm: n }),
                        {
                          min: -50,
                          label: t('ribbonVerticalPosition'),
                        },
                      )}
                      {cmInput(
                        tableValue.distanceCm,
                        (n) => updateTable('wrap', { distanceCm: n }),
                        {
                          label: t('ribbonDistanceFromText'),
                        },
                      )}
                    </div>
                  )}
                </section>
                <section className="dlg-group">
                  <h3>{t('ribbonTableDirection')}</h3>
                  <div className="table-properties-segments">
                    {(
                      [
                        [true, 'appDirRtl'],
                        [false, 'appDirLtr'],
                      ] as Array<[boolean, StringKey]>
                    ).map(([rtl, label]) => (
                      <label key={label} className="table-properties-segment dlg-check">
                        <input
                          type="radio"
                          name="table-direction"
                          checked={tableValue.rtl === rtl}
                          onChange={() => updateTable('direction', { rtl })}
                        />
                        <span className="table-properties-segment-label">{t(label)}</span>
                      </label>
                    ))}
                  </div>
                </section>
                <section className="dlg-group">
                  <div className="table-properties-nav">
                    <button
                      type="button"
                      onClick={() =>
                        setTableOptions({ value: tableValue, touched: new Set(tableTouched) })
                      }
                    >
                      {t('ribbonPbOptions')}
                    </button>
                  </div>
                </section>
              </>
            )}

            {tab === 'row' && sel && row && (
              <>
                <section className="dlg-group">
                  <p className="table-properties-which">
                    {rangeLabel(sel.top, sel.bottom, 'ribbonRowN', 'ribbonRowsRange')}
                  </p>
                  <h3>{t('ribbonTablePropsSize')}</h3>
                  <div className="table-properties-inline table-properties-height dlg-grid">
                    <label className="table-dialog-check dlg-check dlg-label">
                      <input
                        type="checkbox"
                        checked={row.specifyHeight}
                        onChange={(e) => updateRow({ specifyHeight: e.target.checked })}
                      />
                      {t('ribbonRowSpecifyHeight')}
                    </label>
                    <SpinField disabled={!row.specifyHeight}>
                      <LengthInput
                        value={Math.round(row.heightCm * TWIPS_PER_CM)}
                        min={0}
                        max={50 * TWIPS_PER_CM}
                        disabled={!row.specifyHeight}
                        ariaLabel={t('ribbonRowHeight')}
                        live
                        onCommit={(twips) =>
                          updateRow({ heightCm: (twips ?? 0) / TWIPS_PER_CM, specifyHeight: true })
                        }
                      />
                    </SpinField>
                    <label className="dlg-field">
                      <span className="dlg-label">{t('ribbonRowHeightIs')}</span>
                      <select
                        value={row.rule}
                        disabled={!row.specifyHeight}
                        onChange={(e) => updateRow({ rule: e.target.value as RowValue['rule'] })}
                      >
                        <option value="atLeast">{t('ribbonHeightAtLeast')}</option>
                        <option value="exact">{t('ribbonHeightExactly')}</option>
                      </select>
                    </label>
                  </div>
                </section>
                <section className="dlg-group">
                  <h3>{t('ribbonGroupHfOptions')}</h3>
                  <div className="dlg-check-list">
                    <label className="table-dialog-check dlg-check">
                      <input
                        type="checkbox"
                        checked={row.allowBreak}
                        onChange={(e) => updateRow({ allowBreak: e.target.checked })}
                      />
                      {t('ribbonAllowRowBreak')}
                    </label>
                    <label
                      className={`table-dialog-check dlg-check${sel.top === 0 ? '' : ' disabled'}`}
                    >
                      <input
                        type="checkbox"
                        disabled={sel.top !== 0}
                        checked={row.repeatHeader}
                        onChange={(e) => updateRow({ repeatHeader: e.target.checked })}
                      />
                      {t('ribbonRepeatHeaderRows')}
                    </label>
                  </div>
                </section>
                <div className="table-properties-nav pg-center">
                  <button type="button" disabled={sel.top === 0} onClick={() => step(-1, 0)}>
                    {t('ribbonPreviousRow')}
                  </button>
                  <button
                    type="button"
                    disabled={sel.bottom >= sel.rows}
                    onClick={() => step(1, 0)}
                  >
                    {t('ribbonNextRow')}
                  </button>
                </div>
              </>
            )}

            {tab === 'column' && sel && columnWidth && (
              <section className="dlg-group">
                <p className="table-properties-which">
                  {rangeLabel(sel.left, sel.right, 'ribbonColumnN', 'ribbonColumnsRange')}
                </p>
                <h3>{t('ribbonTablePropsSize')}</h3>
                {widthField(columnWidth, (next) => {
                  setColumnWidth(next)
                  setColumnTouched(true)
                })}
                <div className="table-properties-nav pg-center">
                  <button type="button" disabled={sel.left === 0} onClick={() => step(0, -1)}>
                    {t('ribbonPreviousColumn')}
                  </button>
                  <button type="button" disabled={sel.right >= sel.cols} onClick={() => step(0, 1)}>
                    {t('ribbonNextColumn')}
                  </button>
                </div>
              </section>
            )}

            {tab === 'cell' && sel && cell && (
              <>
                <section className="dlg-group">
                  <h3>{t('ribbonTablePropsSize')}</h3>
                  {widthField(cell.width, (next) => updateCell({ width: next }))}
                </section>
                <section className="dlg-group">
                  <h3>{t('ribbonCellVAlign')}</h3>
                  <Tiles
                    name="cell-valign"
                    label={t('ribbonCellVAlign')}
                    items={V_ALIGN_TILES}
                    value={cell.vAlign}
                    art={(at) => <CellArt at={at} />}
                    onPick={(vAlign) => updateCell({ vAlign })}
                  />
                </section>
                <div className="table-properties-nav">
                  <button
                    type="button"
                    onClick={() => setCellOptions({ cell, touched: new Set(cellTouched) })}
                  >
                    {t('ribbonPbOptions')}
                  </button>
                </div>
              </>
            )}

            {tab === 'alt' && (
              <section className="dlg-group table-alt-text">
                <label>
                  {t('ribbonAltTitle')}
                  <input
                    type="text"
                    className="dlg-input"
                    value={altTitle}
                    onChange={(e) => {
                      setAltTitle(e.target.value)
                      setAltTouched(true)
                    }}
                  />
                </label>
                <label>
                  {t('ribbonAltDescription')}
                  <textarea
                    className="dlg-input"
                    rows={4}
                    value={altDescription}
                    onChange={(e) => {
                      setAltDescription(e.target.value)
                      setAltTouched(true)
                    }}
                  />
                </label>
                <p className="modal-desc">{t('ribbonAltTextHint')}</p>
              </section>
            )}
          </div>
        </div>

        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('ribbonCancel')}
          </button>
          <button type="button" className="primary" disabled={widthInvalid} onClick={ok}>
            {t('ribbonOk')}
          </button>
        </div>
      </div>
      {cellOptions && cell && (
        <div
          className="modal-backdrop"
          onKeyDown={(e) => {
            if (e.key !== 'Escape' && e.key !== 'Tab') return
            // the dialog underneath has a Tab cycle of its own
            e.stopPropagation()
            if (e.key === 'Tab') trapTab(e.currentTarget, e)
            else cancelCellOptions()
          }}
        >
          <div
            className="modal gs-form table-properties-dialog table-cell-options dlg pg-dlg"
            role="dialog"
            aria-label={t('ribbonCellOptionsTitle')}
          >
            <h2>{t('ribbonCellOptionsTitle')}</h2>
            <div className="dlg-body">
              <div className="dlg-panel">
                <section className="dlg-group">
                  <h3>{t('ribbonCellMarginsCmd')}</h3>
                  <div className="dlg-check-list">
                    <label className="table-dialog-check dlg-check">
                      <input
                        type="checkbox"
                        autoFocus
                        checked={cell.sameMargins}
                        onChange={(e) => updateCell({ sameMargins: e.target.checked })}
                      />
                      {t('ribbonSameAsTable')}
                    </label>
                  </div>
                  <div className="table-properties-grid dlg-grid">
                    {cmInput(
                      cell.marginTopCm,
                      (n) => updateCell({ marginTopCm: n, sameMargins: false }),
                      {
                        label: t('ribbonMarginTop'),
                        disabled: cell.sameMargins,
                      },
                    )}
                    {cmInput(
                      cell.marginLeftCm,
                      (n) => updateCell({ marginLeftCm: n, sameMargins: false }),
                      {
                        label: t('ribbonMarginLeft'),
                        disabled: cell.sameMargins,
                      },
                    )}
                    {cmInput(
                      cell.marginBottomCm,
                      (n) => updateCell({ marginBottomCm: n, sameMargins: false }),
                      { label: t('ribbonMarginBottom'), disabled: cell.sameMargins },
                    )}
                    {cmInput(
                      cell.marginRightCm,
                      (n) => updateCell({ marginRightCm: n, sameMargins: false }),
                      { label: t('ribbonMarginRight'), disabled: cell.sameMargins },
                    )}
                  </div>
                </section>
                <section className="dlg-group">
                  <h3>{t('ribbonGroupHfOptions')}</h3>
                  <div className="dlg-check-list">
                    <label className="table-dialog-check dlg-check">
                      <input
                        type="checkbox"
                        checked={cell.wrap}
                        onChange={(e) => updateCell({ wrap: e.target.checked })}
                      />
                      {t('ribbonCellWrapText')}
                    </label>
                    <label className="table-dialog-check dlg-check">
                      <input
                        type="checkbox"
                        name="cell-fit-text"
                        checked={cell.fitText}
                        onChange={(e) => updateCell({ fitText: e.target.checked })}
                      />
                      {t('ribbonCellFitText')}
                    </label>
                  </div>
                </section>
              </div>
            </div>
            <div className="modal-actions">
              <button type="button" onClick={cancelCellOptions}>
                {t('ribbonCancel')}
              </button>
              <button type="button" className="primary" onClick={() => setCellOptions(null)}>
                {t('ribbonOk')}
              </button>
            </div>
          </div>
        </div>
      )}
      {tableOptions && (
        <div
          className="modal-backdrop"
          onKeyDown={(e) => {
            if (e.key !== 'Escape' && e.key !== 'Tab') return
            // the dialog underneath has a Tab cycle of its own
            e.stopPropagation()
            if (e.key === 'Tab') trapTab(e.currentTarget, e)
            else cancelTableOptions()
          }}
        >
          <div
            className="modal gs-form table-properties-dialog table-default-options dlg pg-dlg"
            role="dialog"
            aria-label={t('ribbonTableOptions')}
          >
            <h2>{t('ribbonTableOptions')}</h2>
            <div className="dlg-body">
              <div className="dlg-panel">
                <section className="dlg-group">
                  <h3>{t('ribbonCellMargins')}</h3>
                  <div className="table-properties-grid dlg-grid">
                    {(
                      [
                        ['marginTopCm', 'ribbonMarginTop'],
                        ['marginLeftCm', 'ribbonMarginLeft'],
                        ['marginBottomCm', 'ribbonMarginBottom'],
                        ['marginRightCm', 'ribbonMarginRight'],
                      ] as const
                    ).map(([key, label]) => (
                      <Fragment key={key}>
                        {cmInput(tableValue[key], (n) => updateTable('margins', { [key]: n }), {
                          label: t(label),
                          autoFocus: key === 'marginTopCm',
                        })}
                      </Fragment>
                    ))}
                  </div>
                </section>
              </div>
            </div>
            <div className="modal-actions">
              <button type="button" onClick={cancelTableOptions}>
                {t('ribbonCancel')}
              </button>
              <button type="button" className="primary" onClick={() => setTableOptions(null)}>
                {t('ribbonOk')}
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  )
}
