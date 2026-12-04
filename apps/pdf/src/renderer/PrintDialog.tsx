/** The PDF print dialog; every field comes off usePrintJob's return value, it owns no state. */
import { useI18n } from './i18n/locale'
import { IS_MAC, PRINT_DUPLEX_MODES, PRINT_SYSTEM_DIALOG, type PrintJobApi } from './usePrintJob'
import type { PageParity } from './print'
import type { PrintDuplex } from '../shared/ipc'
import {
  PER_SHEET_CHOICES,
  type BookletBinding,
  type BookletSubset,
  type MultipleOrder,
  type PrintLayout,
  type PrintMode,
  type PrintOrientation,
  type PrintPaper,
  type PrintSizing,
} from '../shared/print-layout'
import type { StringKey } from './i18n/locale'

const MODES: [PrintMode, StringKey][] = [
  ['size', 'printModeSize'],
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
const ORIENTATIONS: [PrintOrientation, StringKey][] = [
  ['auto', 'printOrientationAuto'],
  ['portrait', 'printOrientationPortrait'],
  ['landscape', 'printOrientationLandscape'],
]
const PAPERS: PrintPaper[] = ['document', 'A4', 'A3', 'A5', 'Letter', 'Legal']

/** Acrobat's Page Sizing & Handling column: mode, its options, orientation, paper, comments */
function PrintLayoutFields({ print }: { print: PrintJobApi }) {
  const { t } = useI18n()
  const layout = print.printLayout
  const set = (patch: Partial<PrintLayout>) => print.setPrintLayout((l) => ({ ...l, ...patch }))
  const locked = print.layoutLocked
  const sheets = print.printBookletSheets
  const sheetNumber = (value: string, fallback: number) => {
    const n = Math.round(Number(value))
    return Number.isFinite(n) ? Math.min(sheets, Math.max(1, n)) : fallback
  }
  return (
    <fieldset className="pdf-print-layout" disabled={locked}>
      <div className="pdf-modal-subtitle">{t('printLayoutTitle')}</div>
      <div
        className="pdf-modal-actions merge-pages-options"
        role="radiogroup"
        aria-label={t('printLayoutTitle')}
      >
        {MODES.map(([mode, label]) => (
          <button
            key={mode}
            type="button"
            role="radio"
            aria-checked={layout.mode === mode}
            className={`pdf-modal-btn${layout.mode === mode ? ' primary' : ''}`}
            onClick={() => set({ mode })}
          >
            {t(label)}
          </button>
        ))}
      </div>
      {layout.mode === 'size' &&
        SIZINGS.map(([sizing, label]) => (
          <label key={sizing} className="pdf-modal-row">
            <input
              type="radio"
              name="print-sizing"
              checked={layout.sizing === sizing}
              onChange={() => set({ sizing })}
            />
            <span>{t(label)}</span>
            {sizing === 'custom' && (
              <input
                className="pdf-modal-input pdf-print-number"
                type="number"
                min={1}
                max={1000}
                value={layout.customScale}
                disabled={layout.sizing !== 'custom'}
                aria-label={t('printSizingCustom')}
                onChange={(e) =>
                  set({
                    customScale: Math.min(
                      1000,
                      Math.max(1, Math.round(Number(e.target.value)) || 100),
                    ),
                  })
                }
              />
            )}
            {sizing === 'custom' && <span className="pdf-print-unit">%</span>}
          </label>
        ))}
      {layout.mode === 'multiple' && (
        <>
          <label className="pdf-modal-row pdf-print-field">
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
          <label className="pdf-modal-row pdf-print-field">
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
        </>
      )}
      {layout.mode === 'booklet' && (
        <>
          <label className="pdf-modal-row pdf-print-field">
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
          <div className="pdf-modal-row pdf-print-field">
            <span>{t('printBookletSheets')}</span>
            <span className="pdf-print-sheets">
              <input
                className="pdf-modal-input pdf-print-number"
                type="number"
                min={1}
                max={sheets}
                value={layout.sheetFrom ?? 1}
                aria-label={t('printBookletSheets')}
                onChange={(e) => set({ sheetFrom: sheetNumber(e.target.value, 1) })}
              />
              <span>–</span>
              <input
                className="pdf-modal-input pdf-print-number"
                type="number"
                min={1}
                max={sheets}
                value={Math.min(layout.sheetTo ?? sheets, sheets)}
                aria-label={t('printBookletSheets')}
                onChange={(e) => set({ sheetTo: sheetNumber(e.target.value, sheets) })}
              />
              <span className="pdf-print-unit">{t('printBookletSheetsOf', { n: sheets })}</span>
            </span>
          </div>
          <label className="pdf-modal-row pdf-print-field">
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
            <div className="pdf-modal-hint">{t('printBookletDuplexHint')}</div>
          )}
        </>
      )}
      <div className="pdf-print-divider" />
      {layout.mode !== 'booklet' && (
        <label className="pdf-modal-row pdf-print-field">
          <span>{t('printOrientation')}</span>
          <select
            className="pdf-modal-input"
            value={layout.orientation}
            onChange={(e) => set({ orientation: e.target.value as PrintOrientation })}
          >
            {ORIENTATIONS.map(([orientation, label]) => (
              <option key={orientation} value={orientation}>
                {t(label)}
              </option>
            ))}
          </select>
        </label>
      )}
      <label className="pdf-modal-row pdf-print-field">
        <span>{t('printPaper')}</span>
        <select
          className="pdf-modal-input"
          value={layout.paper}
          onChange={(e) => set({ paper: e.target.value as PrintPaper })}
        >
          {PAPERS.map((paper) => (
            <option key={paper} value={paper}>
              {paper === 'document' ? t('printPaperDocument') : paper}
            </option>
          ))}
        </select>
      </label>
      <label className="pdf-modal-row pdf-print-field">
        <span>{t('printMarkups')}</span>
        <select
          className="pdf-modal-input"
          value={layout.markups ? 'on' : 'off'}
          onChange={(e) => set({ markups: e.target.value === 'on' })}
        >
          <option value="on">{t('printMarkupsOn')}</option>
          <option value="off">{t('printMarkupsOff')}</option>
        </select>
      </label>
      <label className="pdf-modal-check">
        <input
          type="checkbox"
          checked={layout.reverse}
          onChange={(e) => set({ reverse: e.target.checked })}
        />
        {t('printReverse')}
      </label>
      {locked && <div className="pdf-modal-hint">{t('printLayoutLocked')}</div>}
    </fieldset>
  )
}

export function PrintDialog({ print }: { print: PrintJobApi }) {
  const { t } = useI18n()
  // the mask covers the whole app, so mount only when open
  if (!print.printDlg) return null
  return (
    <div className="pdf-modal-mask" onClick={() => print.setPrintDlg(false)}>
      <div className="pdf-modal pdf-print-modal" onClick={(e) => e.stopPropagation()}>
        <div className="pdf-modal-title">{t('print')}</div>
        <div className="pdf-print-columns">
          <div className="pdf-print-column">
            <label className="pdf-modal-row pdf-print-field">
              <span>{t('printPrinter')}</span>
              <select
                className="pdf-modal-input"
                value={print.printDevice}
                onChange={(e) => {
                  const request = ++print.driverOptionsRequest.current
                  print.setPrintDevice(e.target.value)
                  print.setDriverChoices({})
                  print.setDriverOptions([])
                  if (e.target.value && IS_MAC)
                    void window.pdfApi
                      .printerOptions(e.target.value)
                      .then((options) => {
                        if (request === print.driverOptionsRequest.current)
                          print.setDriverOptions(options)
                      })
                      .catch(() => {
                        if (request === print.driverOptionsRequest.current)
                          print.setDriverOptions([])
                      })
                }}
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
            <div className="pdf-modal-row pdf-print-field">
              <label className="pdf-print-copies">
                <span>{t('printCopies')}</span>
                <input
                  className="pdf-modal-input"
                  type="number"
                  min={1}
                  max={999}
                  value={print.printCopies}
                  disabled={print.printDevice === PRINT_SYSTEM_DIALOG}
                  onChange={(e) =>
                    print.setPrintCopies(
                      Math.min(999, Math.max(1, Math.round(Number(e.target.value)) || 1)),
                    )
                  }
                />
              </label>
              <label className="pdf-modal-check">
                <input
                  type="checkbox"
                  checked={print.printCollate}
                  disabled={print.printDevice === PRINT_SYSTEM_DIALOG || print.printCopies < 2}
                  onChange={(e) => print.setPrintCollate(e.target.checked)}
                />
                {t('printCollate')}
              </label>
            </div>
            <label className="pdf-modal-row pdf-print-field">
              <span>{t('printDuplex')}</span>
              <select
                className="pdf-modal-input"
                value={print.printDuplex}
                disabled={print.printDevice === PRINT_SYSTEM_DIALOG}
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
            {print.driverOptions.map((group) => (
              <label key={group.name} className="pdf-modal-row pdf-print-field">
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
            <div className="pdf-print-divider" />
            <label className="pdf-modal-row">
              <input
                type="radio"
                name="print-range"
                checked={print.printMode === 'all'}
                onChange={() => {
                  print.setPrintMode('all')
                  print.setPrintInvalid(false)
                }}
              />
              <span>{t('printRangeAll')}</span>
            </label>
            <label className="pdf-modal-row">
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
                {t('printRangeCurrent')} ({print.printCurrentPage})
              </span>
            </label>
            <label className="pdf-modal-row">
              <input
                type="radio"
                name="print-range"
                checked={print.printMode === 'custom'}
                onChange={() => print.setPrintMode('custom')}
              />
              <span>{t('printRangeCustom')}</span>
            </label>
            {print.printMode === 'custom' && (
              <input
                className={`pdf-modal-input${print.printInvalid ? ' invalid' : ''}`}
                value={print.printInput}
                placeholder={t('printRangeHint')}
                autoFocus
                onChange={(e) => {
                  print.setPrintInput(e.target.value)
                  print.setPrintInvalid(false)
                }}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') print.confirmPrint()
                  else if (e.key === 'Escape') print.setPrintDlg(false)
                }}
              />
            )}
            <label className="pdf-modal-row pdf-print-field">
              <span>{t('printSubset')}</span>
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
            {print.printInvalid && print.printMode !== 'custom' && (
              <div className="pdf-modal-hint pdf-print-empty">{t('printSubsetEmpty')}</div>
            )}
            <label className="pdf-modal-check">
              <input
                type="checkbox"
                checked={print.printGrayscale}
                onChange={(e) => print.setPrintGrayscale(e.target.checked)}
              />
              {t('printGrayscale')}
            </label>
          </div>
          <div className="pdf-print-column">
            <PrintLayoutFields print={print} />
          </div>
        </div>
        <div className="pdf-modal-actions">
          <button
            className="pdf-modal-btn pdf-print-save"
            disabled={print.layoutIsPlain || print.layoutLocked}
            onClick={() => void print.saveLayoutAsPdf()}
          >
            {t('printSaveAsPdf')}
          </button>
          <button className="pdf-modal-btn" onClick={() => print.setPrintDlg(false)}>
            {t('cancel')}
          </button>
          <button className="pdf-modal-btn primary" onClick={print.confirmPrint}>
            {t('print')}
          </button>
        </div>
      </div>
    </div>
  )
}
