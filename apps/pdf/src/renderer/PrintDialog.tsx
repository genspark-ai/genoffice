/**
 * The PDF print dialog: printer, copies and grayscale on top; Pages to Print,
 * Page Sizing & Handling, Orientation and Comments & Forms down the left; a
 * preview of the printed sheets on the right. Every field comes off
 * usePrintJob's return value; the dialog owns only what is open.
 */
import { useEffect, useRef, useState } from 'react'
import { useI18n, type StringKey } from './i18n/locale'
import { PRINT_DUPLEX_MODES, PRINT_SYSTEM_DIALOG, type PrintJobApi } from './usePrintJob'
import type { PageParity } from './print'
import type { PrintDuplex } from '../shared/ipc'
import { PrintPreview } from './PrintPreview'
import { PageSetupDialog } from './PageSetupDialog'
import { ManualDuplexDialog } from './ManualDuplexDialog'
import {
  PER_SHEET_CHOICES,
  type BookletBinding,
  type BookletSubset,
  type MultipleOrder,
  type PrintLayout,
  type PrintMode,
  type PrintSizing,
} from '../shared/print-layout'

const MODES: [PrintMode, StringKey][] = [
  ['size', 'printModeSize'],
  ['poster', 'printModePoster'],
  ['multiple', 'printModeMultiple'],
  ['booklet', 'printModeBooklet'],
]
const SIZINGS: [PrintSizing, StringKey][] = [
  ['fit', 'printSizingFit'],
  ['actual', 'printSizingActual'],
  ['shrink', 'printSizingShrink'],
  ['custom', 'printSizingCustom'],
]
const ORDERS: [MultipleOrder, StringKey][] = [
  ['horizontal', 'printOrderHorizontal'],
  ['horizontalReversed', 'printOrderHorizontalReversed'],
  ['vertical', 'printOrderVertical'],
  ['verticalReversed', 'printOrderVerticalReversed'],
]
const SUBSETS: [BookletSubset, StringKey][] = [
  ['both', 'printBookletBoth'],
  ['front', 'printBookletFront'],
  ['back', 'printBookletBack'],
]
const BINDINGS: [BookletBinding, StringKey][] = [
  ['left', 'printBindingLeft'],
  ['right', 'printBindingRight'],
]
const POINTS_PER_MM = 72 / 25.4

const clampInt = (value: string, lo: number, hi: number, fallback: number): number => {
  const n = Math.round(Number(value))
  return Number.isFinite(n) && value.trim() !== '' ? Math.min(hi, Math.max(lo, n)) : fallback
}

/** One of the dialog's boxed groups */
function Section({ title, children }: { title?: string; children: React.ReactNode }) {
  return (
    <section className="pdf-print-section">
      {title && <div className="pdf-print-section-title">{title}</div>}
      {children}
    </section>
  )
}

/** The options of the chosen Page Sizing & Handling mode */
function ModeFields({ print }: { print: PrintJobApi }) {
  const { t } = useI18n()
  const layout = print.printLayout
  const set = (patch: Partial<PrintLayout>) => print.setPrintLayout((l) => ({ ...l, ...patch }))
  const sheets = print.printBookletSheets
  if (layout.mode === 'size')
    return (
      <div className="pdf-print-options">
        {SIZINGS.map(([sizing, label]) => (
          <label key={sizing} className="pdf-print-inline">
            <input
              type="radio"
              name="print-sizing"
              checked={layout.sizing === sizing}
              onChange={() => set({ sizing })}
            />
            <span>{t(label)}</span>
            {sizing === 'custom' && (
              <>
                <input
                  className="pdf-modal-input pdf-print-number"
                  type="number"
                  min={1}
                  max={1000}
                  value={layout.customScale}
                  disabled={layout.sizing !== 'custom'}
                  aria-label={t('printSizingCustom')}
                  onChange={(e) =>
                    set({ customScale: clampInt(e.target.value, 1, 1000, layout.customScale) })
                  }
                />
                <span className="pdf-print-unit">%</span>
              </>
            )}
          </label>
        ))}
      </div>
    )
  if (layout.mode === 'poster')
    return (
      <div className="pdf-print-options">
        <label className="pdf-print-field">
          <span>{t('printPosterScale')}</span>
          <span className="pdf-print-inline">
            <input
              className="pdf-modal-input pdf-print-number"
              type="number"
              min={1}
              max={1000}
              value={layout.posterScale}
              onChange={(e) =>
                set({ posterScale: clampInt(e.target.value, 1, 1000, layout.posterScale) })
              }
            />
            <span className="pdf-print-unit">%</span>
          </span>
        </label>
        <label className="pdf-print-field">
          <span>{t('printPosterOverlap')}</span>
          <span className="pdf-print-inline">
            <input
              className="pdf-modal-input pdf-print-number"
              type="number"
              min={0}
              max={50}
              value={Math.round(layout.posterOverlap / POINTS_PER_MM)}
              onChange={(e) =>
                set({
                  posterOverlap:
                    clampInt(e.target.value, 0, 50, layout.posterOverlap / POINTS_PER_MM) *
                    POINTS_PER_MM,
                })
              }
            />
            <span className="pdf-print-unit">mm</span>
          </span>
        </label>
        <div className="pdf-print-checks">
          <label className="pdf-modal-check">
            <input
              type="checkbox"
              checked={layout.posterCutMarks}
              onChange={(e) => set({ posterCutMarks: e.target.checked })}
            />
            {t('printPosterCutMarks')}
          </label>
          <label className="pdf-modal-check">
            <input
              type="checkbox"
              checked={layout.posterLabels}
              onChange={(e) => set({ posterLabels: e.target.checked })}
            />
            {t('printPosterLabels')}
          </label>
        </div>
      </div>
    )
  if (layout.mode === 'multiple')
    return (
      <div className="pdf-print-options">
        <label className="pdf-print-field">
          <span>{t('printPerSheet')}</span>
          <select
            className="pdf-modal-input"
            value={layout.perSheet}
            onChange={(e) => set({ perSheet: Number(e.target.value) })}
          >
            {PER_SHEET_CHOICES.map((n) => (
              <option key={n} value={n}>
                {n}
              </option>
            ))}
          </select>
        </label>
        <label className="pdf-print-field">
          <span>{t('printPageOrder')}</span>
          <select
            className="pdf-modal-input"
            value={layout.order}
            onChange={(e) => set({ order: e.target.value as MultipleOrder })}
          >
            {ORDERS.map(([order, label]) => (
              <option key={order} value={order}>
                {t(label)}
              </option>
            ))}
          </select>
        </label>
        <label className="pdf-modal-check">
          <input
            type="checkbox"
            checked={layout.pageBorder}
            onChange={(e) => set({ pageBorder: e.target.checked })}
          />
          {t('printPageBorder')}
        </label>
      </div>
    )
  return (
    <div className="pdf-print-options">
      <label className="pdf-print-field">
        <span>{t('printBookletSubset')}</span>
        <select
          className="pdf-modal-input"
          value={layout.bookletSubset}
          onChange={(e) => set({ bookletSubset: e.target.value as BookletSubset })}
        >
          {SUBSETS.map(([subset, label]) => (
            <option key={subset} value={subset}>
              {t(label)}
            </option>
          ))}
        </select>
      </label>
      <div className="pdf-print-field">
        <span>{t('printBookletSheets')}</span>
        <span className="pdf-print-inline">
          <input
            className="pdf-modal-input pdf-print-number"
            type="number"
            min={1}
            max={sheets}
            value={Math.min(layout.sheetFrom ?? 1, sheets)}
            aria-label={t('printBookletSheets')}
            onChange={(e) => set({ sheetFrom: clampInt(e.target.value, 1, sheets, 1) })}
          />
          <span>–</span>
          <input
            className="pdf-modal-input pdf-print-number"
            type="number"
            min={1}
            max={sheets}
            value={Math.min(layout.sheetTo ?? sheets, sheets)}
            aria-label={t('printBookletSheets')}
            onChange={(e) => set({ sheetTo: clampInt(e.target.value, 1, sheets, sheets) })}
          />
          <span className="pdf-print-unit">{t('printBookletSheetsOf', { n: sheets })}</span>
        </span>
      </div>
      <label className="pdf-print-field">
        <span>{t('printBinding')}</span>
        <select
          className="pdf-modal-input"
          value={layout.binding}
          onChange={(e) => set({ binding: e.target.value as BookletBinding })}
        >
          {BINDINGS.map(([binding, label]) => (
            <option key={binding} value={binding}>
              {t(label)}
            </option>
          ))}
        </select>
      </label>
      {layout.bookletSubset === 'both' && (
        <div className="pdf-modal-hint">
          {t(print.manualDuplex ? 'printManualDuplexHint' : 'printBookletDuplexHint')}
        </div>
      )}
    </div>
  )
}

interface DragState {
  pointerId: number
  startX: number
  startY: number
  baseLeft: number
  baseTop: number
  width: number
  height: number
  moved: boolean
}

export function PrintDialog({ print }: { print: PrintJobApi }) {
  const { t } = useI18n()
  const [moreOptions, setMoreOptions] = useState(false)
  const [advanced, setAdvanced] = useState(false)
  const [pageSetup, setPageSetup] = useState(false)
  const maskRef = useRef<HTMLDivElement>(null)
  const dialogRef = useRef<HTMLDivElement>(null)
  const dragRef = useRef<DragState | null>(null)
  const offsetRef = useRef({ x: 0, y: 0 })
  const [offset, setOffset] = useState({ x: 0, y: 0 })
  const suppressMaskClickRef = useRef(false)
  // every reopen starts where the dialog opens, not where it was dragged to
  useEffect(() => {
    if (!print.printDlg) {
      dragRef.current = null
      suppressMaskClickRef.current = false
      offsetRef.current = { x: 0, y: 0 }
      setOffset({ x: 0, y: 0 })
    }
  }, [print.printDlg])
  // the mask covers the whole app, so mount only when open
  // the prompt between the passes of a two-sided print by hand outlives the dialog
  if (!print.printDlg) return <ManualDuplexDialog print={print} />

  const onDragStart = (e: React.PointerEvent<HTMLDivElement>) => {
    if (e.button !== 0) return
    const dialog = dialogRef.current
    if (!dialog) return
    const rect = dialog.getBoundingClientRect()
    const current = offsetRef.current
    dragRef.current = {
      pointerId: e.pointerId,
      startX: e.clientX,
      startY: e.clientY,
      baseLeft: rect.left - current.x,
      baseTop: rect.top - current.y,
      width: rect.width,
      height: rect.height,
      moved: false,
    }
    suppressMaskClickRef.current = false
    e.currentTarget.setPointerCapture(e.pointerId)
    e.preventDefault()
  }

  const onDragMove = (e: React.PointerEvent<HTMLDivElement>) => {
    const drag = dragRef.current
    if (!drag || drag.pointerId !== e.pointerId) return
    const dx = e.clientX - drag.startX
    const dy = e.clientY - drag.startY
    if (Math.abs(dx) > 2 || Math.abs(dy) > 2) drag.moved = true
    const maskRect = maskRef.current?.getBoundingClientRect()
    const bounds = maskRect ?? {
      left: 0,
      top: 0,
      right: window.innerWidth,
      bottom: window.innerHeight,
    }
    const minLeft = bounds.left
    const maxLeft = Math.max(minLeft, bounds.right - drag.width)
    const minTop = bounds.top
    const maxTop = Math.max(minTop, bounds.bottom - drag.height)
    const left = Math.min(maxLeft, Math.max(minLeft, drag.baseLeft + dx))
    const top = Math.min(maxTop, Math.max(minTop, drag.baseTop + dy))
    const next = { x: left - drag.baseLeft, y: top - drag.baseTop }
    offsetRef.current = next
    setOffset(next)
  }

  const onDragEnd = (e: React.PointerEvent<HTMLDivElement>) => {
    const drag = dragRef.current
    if (!drag || drag.pointerId !== e.pointerId) return
    dragRef.current = null
    if (e.currentTarget.hasPointerCapture(e.pointerId)) {
      e.currentTarget.releasePointerCapture(e.pointerId)
    }
    if (drag.moved) {
      // the pointerup after a drag must not also count as a click on the mask
      suppressMaskClickRef.current = true
      window.setTimeout(() => {
        suppressMaskClickRef.current = false
      }, 0)
    }
  }

  const onMaskClick = () => {
    if (suppressMaskClickRef.current) {
      suppressMaskClickRef.current = false
      return
    }
    print.setPrintDlg(false)
  }
  const layout = print.printLayout
  const twoSided =
    layout.mode === 'booklet' ? layout.bookletSubset === 'both' : print.printDuplex !== 'simplex'
  const set = (patch: Partial<PrintLayout>) => print.setPrintLayout((l) => ({ ...l, ...patch }))
  const systemDialog = print.printDevice === PRINT_SYSTEM_DIALOG
  const locked = print.layoutLocked
  return (
    <div className="pdf-modal-mask pdf-print-mask" ref={maskRef} onClick={onMaskClick}>
      <div
        className="pdf-modal pdf-print-modal"
        ref={dialogRef}
        style={
          offset.x !== 0 || offset.y !== 0
            ? { transform: `translate(${offset.x}px, ${offset.y}px)` }
            : undefined
        }
        role="dialog"
        aria-label={t('print')}
        onClick={(e) => e.stopPropagation()}
      >
        <div
          className="pdf-modal-title pdf-print-title"
          onPointerDown={onDragStart}
          onPointerMove={onDragMove}
          onPointerUp={onDragEnd}
          onPointerCancel={onDragEnd}
        >
          {t('print')}
        </div>

        <Section>
          <div className="pdf-print-row">
            <label className="pdf-print-field pdf-print-grow">
              <span>{t('printPrinter')}</span>
              <select
                className="pdf-modal-input"
                value={print.printDevice}
                onChange={(e) => print.choosePrinter(e.target.value)}
              >
                <option value="">{t('printDefaultPrinter')}</option>
                {print.printers.map((p) => (
                  <option key={p.name} value={p.name}>
                    {p.displayName}
                  </option>
                ))}
                <option value={PRINT_SYSTEM_DIALOG}>{t('printSystemDialog')}</option>
              </select>
            </label>
            {print.driverOptions.length > 0 && (
              <button
                type="button"
                className={`pdf-modal-btn${advanced ? ' primary' : ''}`}
                aria-expanded={advanced}
                onClick={() => setAdvanced((v) => !v)}
              >
                {t('printAdvanced')}
              </button>
            )}
          </div>
          {advanced &&
            print.driverOptions.map((group) => (
              <label key={group.name} className="pdf-print-field">
                <span>{group.translation}</span>
                <select
                  className="pdf-modal-input"
                  value={print.driverChoices[group.name] ?? group.defaultValue ?? group.values[0]}
                  onChange={(e) =>
                    print.setDriverChoices((c) => ({ ...c, [group.name]: e.target.value }))
                  }
                >
                  {group.values.map((v) => (
                    <option key={v} value={v}>
                      {v}
                    </option>
                  ))}
                </select>
              </label>
            ))}
          <div className="pdf-print-row">
            <label className="pdf-print-inline">
              <span>{t('printCopies')}</span>
              <input
                className="pdf-modal-input pdf-print-number"
                type="number"
                min={1}
                max={999}
                value={print.printCopies}
                disabled={systemDialog}
                onChange={(e) => print.setPrintCopies(clampInt(e.target.value, 1, 999, 1))}
              />
            </label>
            <label className="pdf-modal-check">
              <input
                type="checkbox"
                checked={print.printCollate}
                disabled={systemDialog || print.printCopies < 2}
                onChange={(e) => print.setPrintCollate(e.target.checked)}
              />
              {t('printCollate')}
            </label>
            <label className="pdf-modal-check pdf-print-push">
              <input
                type="checkbox"
                checked={print.printGrayscale}
                onChange={(e) => print.setPrintGrayscale(e.target.checked)}
              />
              {t('printGrayscale')}
            </label>
          </div>
          <div className="pdf-print-row">
            <label className="pdf-print-field pdf-print-grow">
              <span>{t('printDuplex')}</span>
              <select
                className="pdf-modal-input"
                value={print.printDuplex}
                disabled={systemDialog && !print.manualDuplex}
                onChange={(e) => print.setPrintDuplex(e.target.value as PrintDuplex)}
              >
                {PRINT_DUPLEX_MODES.map((m) => (
                  <option key={m} value={m}>
                    {t(
                      m === 'simplex'
                        ? 'printDuplexOff'
                        : m === 'longEdge'
                          ? 'printDuplexLong'
                          : 'printDuplexShort',
                    )}
                  </option>
                ))}
              </select>
            </label>
            <label className="pdf-print-field pdf-print-grow">
              <span>{t('printPaper')}</span>
              <select
                className="pdf-modal-input"
                value={layout.paper}
                disabled={locked}
                onChange={(e) => {
                  const size = print.paperSizes.find((p) => p.name === e.target.value)
                  print.choosePaper(size ?? 'document')
                }}
              >
                <option value="document">{t('printPaperDocument')}</option>
                {print.paperSizes.map((p) => (
                  <option key={p.name} value={p.name}>
                    {p.label}
                  </option>
                ))}
                {layout.paper !== 'document' &&
                  !print.paperSizes.some((p) => p.name === layout.paper) && (
                    <option value={layout.paper}>{layout.paper}</option>
                  )}
              </select>
            </label>
          </div>
          {twoSided && (
            <div className="pdf-print-row">
              <label className="pdf-modal-check">
                <input
                  type="checkbox"
                  checked={print.manualDuplex}
                  onChange={(e) => print.setManualDuplex(e.target.checked)}
                />
                {t('printManualDuplex')}
              </label>
              {print.printerCanDuplex === false && (
                <span className="pdf-modal-hint">{t('printManualDuplexHint')}</span>
              )}
            </div>
          )}
        </Section>

        <div className="pdf-print-body">
          <div className="pdf-print-column">
            <Section title={t('printPagesToPrint')}>
              <div className="pdf-print-row">
                <label className="pdf-print-inline">
                  <input
                    type="radio"
                    name="print-range"
                    checked={print.printMode === 'all'}
                    onChange={() => {
                      print.setPrintMode('all')
                      print.setPrintInvalid(false)
                    }}
                  />
                  <span>{t('printPagesAll')}</span>
                </label>
                <label className="pdf-print-inline">
                  <input
                    type="radio"
                    name="print-range"
                    checked={print.printMode === 'current'}
                    onChange={() => {
                      print.setPrintMode('current')
                      print.setPrintInvalid(false)
                    }}
                  />
                  <span>
                    {t('printPagesCurrent')} ({print.printCurrentPage})
                  </span>
                </label>
                <label className="pdf-print-inline pdf-print-grow">
                  <input
                    type="radio"
                    name="print-range"
                    checked={print.printMode === 'custom'}
                    onChange={() => print.setPrintMode('custom')}
                  />
                  <span>{t('printPagesRange')}</span>
                  <input
                    className={`pdf-modal-input${print.printInvalid && print.printMode === 'custom' ? ' invalid' : ''}`}
                    value={print.printInput}
                    placeholder={t('printRangeHint')}
                    onFocus={() => print.setPrintMode('custom')}
                    onChange={(e) => {
                      print.setPrintMode('custom')
                      print.setPrintInput(e.target.value)
                      print.setPrintInvalid(false)
                    }}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') print.confirmPrint()
                      else if (e.key === 'Escape') print.setPrintDlg(false)
                    }}
                  />
                </label>
              </div>
              <button
                type="button"
                className="pdf-print-disclosure"
                aria-expanded={moreOptions}
                onClick={() => setMoreOptions((v) => !v)}
              >
                <span className={`pdf-print-caret${moreOptions ? ' open' : ''}`}>▸</span>
                {t('printMoreOptions')}
              </button>
              {moreOptions && (
                <div className="pdf-print-options">
                  <label className="pdf-print-field">
                    <span>{t('printOddEven')}</span>
                    <select
                      className="pdf-modal-input"
                      value={print.printParity}
                      onChange={(e) => {
                        print.setPrintParity(e.target.value as PageParity)
                        print.setPrintInvalid(false)
                      }}
                    >
                      <option value="all">{t('printSubsetAll')}</option>
                      <option value="odd">{t('printSubsetOdd')}</option>
                      <option value="even">{t('printSubsetEven')}</option>
                    </select>
                  </label>
                  <label className="pdf-modal-check">
                    <input
                      type="checkbox"
                      checked={layout.reverse}
                      disabled={locked}
                      onChange={(e) => set({ reverse: e.target.checked })}
                    />
                    {t('printReverse')}
                  </label>
                </div>
              )}
              {print.printInvalid && (
                <div className="pdf-modal-hint pdf-print-empty">{t('printSubsetEmpty')}</div>
              )}
            </Section>

            <fieldset className="pdf-print-fieldset" disabled={locked}>
              <Section title={t('printLayoutTitle')}>
                <div
                  className="pdf-print-modes"
                  role="radiogroup"
                  aria-label={t('printLayoutTitle')}
                >
                  {MODES.map(([mode, label]) => (
                    <button
                      key={mode}
                      type="button"
                      role="radio"
                      aria-checked={layout.mode === mode}
                      className={`pdf-print-mode${layout.mode === mode ? ' active' : ''}`}
                      onClick={() => set({ mode })}
                    >
                      {t(label)}
                    </button>
                  ))}
                </div>
                <ModeFields print={print} />
              </Section>

              {layout.mode !== 'booklet' && (
                <Section title={t('printOrientation')}>
                  <div className="pdf-print-row">
                    <label className="pdf-print-inline">
                      <input
                        type="radio"
                        name="print-orientation"
                        checked={layout.orientation === 'portrait'}
                        disabled={layout.orientation === 'auto'}
                        onChange={() => set({ orientation: 'portrait' })}
                      />
                      <span>{t('printOrientationPortrait')}</span>
                    </label>
                    <label className="pdf-print-inline">
                      <input
                        type="radio"
                        name="print-orientation"
                        checked={layout.orientation === 'landscape'}
                        disabled={layout.orientation === 'auto'}
                        onChange={() => set({ orientation: 'landscape' })}
                      />
                      <span>{t('printOrientationLandscape')}</span>
                    </label>
                  </div>
                  <label className="pdf-modal-check">
                    <input
                      type="checkbox"
                      checked={layout.orientation === 'auto'}
                      onChange={(e) => set({ orientation: e.target.checked ? 'auto' : 'portrait' })}
                    />
                    {t('printAutoRotate')}
                  </label>
                </Section>
              )}

              <Section title={t('printMarkups')}>
                <select
                  className="pdf-modal-input"
                  value={layout.markups ? 'on' : 'off'}
                  onChange={(e) => set({ markups: e.target.value === 'on' })}
                >
                  <option value="on">{t('printMarkupsOn')}</option>
                  <option value="off">{t('printMarkupsOff')}</option>
                </select>
              </Section>
            </fieldset>
            {locked && <div className="pdf-modal-hint">{t('printLayoutLocked')}</div>}
          </div>

          <Section>
            <PrintPreview source={print.printPreview} grayscale={print.printGrayscale} />
          </Section>
        </div>

        <div className="pdf-modal-actions">
          <button
            type="button"
            className="pdf-modal-btn pdf-print-setup"
            disabled={locked}
            onClick={() => setPageSetup(true)}
          >
            {t('printPageSetup')}
          </button>
          <button
            type="button"
            className="pdf-modal-btn pdf-print-save"
            disabled={print.layoutIsPlain || locked}
            onClick={() => void print.saveLayoutAsPdf()}
          >
            {t('printSaveAsPdf')}
          </button>
          <button type="button" className="pdf-modal-btn" onClick={() => print.setPrintDlg(false)}>
            {t('cancel')}
          </button>
          <button type="button" className="pdf-modal-btn primary" onClick={print.confirmPrint}>
            {t('print')}
          </button>
        </div>
      </div>
      {pageSetup && <PageSetupDialog print={print} onClose={() => setPageSetup(false)} />}
    </div>
  )
}
