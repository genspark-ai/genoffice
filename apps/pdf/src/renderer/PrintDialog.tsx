/**
 * The PDF print dialog, laid out like Docs' one: a preview of the printed
 * sheets on the left, the printer, the pages and the page layout down the
 * right. Every field comes off usePrintJob's return value; the dialog owns
 * only what is open.
 */
import { useState, type ReactNode } from 'react'
import { Dropdown, NumberSpin, fieldLabel, type DropdownOption } from '@genoffice/ui'
import { FluentIcon } from './ribbon/fluent-icon'
import { useI18n, type StringKey } from './i18n/locale'
import { FieldError, describeDropdown, errorSlot } from './field-error'
import { useModalDialog } from './modal-dialog'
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

const DUPLEX_LABELS: Record<PrintDuplex, StringKey> = {
  simplex: 'printDuplexOff',
  longEdge: 'printDuplexLong',
  shortEdge: 'printDuplexShort',
}

function Group({ title, children }: { title: string; children: ReactNode }) {
  return (
    <div className="dlg-group">
      <h3>{fieldLabel(title)}</h3>
      {children}
    </div>
  )
}

/** A label and its list */
function Choice<K extends string>({
  label,
  wide,
  describedBy,
  onPick,
  ...list
}: {
  label: string
  /** the group's heading already names it: the list takes the whole row */
  wide?: boolean
  value: K
  options: ReadonlyArray<DropdownOption<K>>
  onPick: (value: K) => void
  disabled?: boolean
  ariaInvalid?: boolean
  describedBy?: string
}) {
  const name = fieldLabel(label)
  return (
    <label
      className={`dlg-field${wide ? ' pdf-print-wide' : ''}`}
      ref={describeDropdown(describedBy)}
    >
      {!wide && <span className="dlg-label">{name}</span>}
      <Dropdown
        ariaLabel={name}
        {...list}
        // like a native list: the entry already shown is no new choice
        onPick={(value) => {
          if (value !== list.value) onPick(value)
        }}
      />
    </label>
  )
}

function Check({
  label,
  checked,
  disabled,
  onChange,
}: {
  label: string
  checked: boolean
  disabled?: boolean
  onChange: (checked: boolean) => void
}) {
  return (
    <label className="dlg-check">
      <input
        type="checkbox"
        checked={checked}
        disabled={disabled}
        onChange={(e) => onChange(e.target.checked)}
      />
      {label}
    </label>
  )
}

function Radio({
  name,
  label,
  checked,
  disabled,
  onChange,
}: {
  name: string
  label: string
  checked: boolean
  disabled?: boolean
  onChange: () => void
}) {
  return (
    <label className="dlg-check">
      <input type="radio" name={name} checked={checked} disabled={disabled} onChange={onChange} />
      {label}
    </label>
  )
}

/** The options of the chosen Page Sizing & Handling mode */
function ModeFields({ print }: { print: PrintJobApi }) {
  const { t } = useI18n()
  const layout = print.printLayout
  const locked = print.layoutLocked
  const set = (patch: Partial<PrintLayout>) => print.setPrintLayout((l) => ({ ...l, ...patch }))
  const sheets = print.printBookletSheets
  if (layout.mode === 'size')
    return (
      <div className="dlg-check-list">
        {SIZINGS.map(([sizing, label]) => {
          const radio = (
            <Radio
              key={sizing}
              name="print-sizing"
              label={t(label)}
              checked={layout.sizing === sizing}
              disabled={locked}
              onChange={() => set({ sizing })}
            />
          )
          if (sizing !== 'custom') return radio
          const off = locked || layout.sizing !== 'custom'
          return (
            <div key={sizing} className="pdf-print-custom">
              {radio}
              <NumberSpin unit="%" disabled={off}>
                <input
                  type="number"
                  min={1}
                  max={1000}
                  value={layout.customScale}
                  disabled={off}
                  aria-label={t('printSizingCustom')}
                  onChange={(e) =>
                    set({ customScale: clampInt(e.target.value, 1, 1000, layout.customScale) })
                  }
                />
              </NumberSpin>
            </div>
          )
        })}
      </div>
    )
  if (layout.mode === 'poster')
    return (
      <div className="dlg-grid">
        <label className="dlg-field">
          <span className="dlg-label">{fieldLabel(t('printPosterScale'))}</span>
          <NumberSpin unit="%" disabled={locked}>
            <input
              type="number"
              min={1}
              max={1000}
              value={layout.posterScale}
              disabled={locked}
              onChange={(e) =>
                set({ posterScale: clampInt(e.target.value, 1, 1000, layout.posterScale) })
              }
            />
          </NumberSpin>
        </label>
        <label className="dlg-field">
          <span className="dlg-label">{fieldLabel(t('printPosterOverlap'))}</span>
          <NumberSpin unit="mm" disabled={locked}>
            <input
              type="number"
              min={0}
              max={50}
              value={Math.round(layout.posterOverlap / POINTS_PER_MM)}
              disabled={locked}
              onChange={(e) =>
                set({
                  posterOverlap:
                    clampInt(e.target.value, 0, 50, layout.posterOverlap / POINTS_PER_MM) *
                    POINTS_PER_MM,
                })
              }
            />
          </NumberSpin>
        </label>
        <Check
          label={t('printPosterCutMarks')}
          checked={layout.posterCutMarks}
          disabled={locked}
          onChange={(posterCutMarks) => set({ posterCutMarks })}
        />
        <Check
          label={t('printPosterLabels')}
          checked={layout.posterLabels}
          disabled={locked}
          onChange={(posterLabels) => set({ posterLabels })}
        />
      </div>
    )
  if (layout.mode === 'multiple')
    return (
      <div className="dlg-grid">
        <Choice
          label={t('printPerSheet')}
          value={String(layout.perSheet)}
          options={PER_SHEET_CHOICES.map((n) => ({ value: String(n), label: String(n) }))}
          disabled={locked}
          onPick={(n) => set({ perSheet: Number(n) })}
        />
        <Choice
          label={t('printPageOrder')}
          value={layout.order}
          options={ORDERS.map(([value, label]) => ({ value, label: t(label) }))}
          disabled={locked}
          onPick={(order) => set({ order })}
        />
        <Check
          label={t('printPageBorder')}
          checked={layout.pageBorder}
          disabled={locked}
          onChange={(pageBorder) => set({ pageBorder })}
        />
      </div>
    )
  return (
    <div className="dlg-grid">
      <Choice
        label={t('printBookletSubset')}
        value={layout.bookletSubset}
        options={SUBSETS.map(([value, label]) => ({ value, label: t(label) }))}
        disabled={locked}
        onPick={(bookletSubset) => set({ bookletSubset })}
      />
      <div className="dlg-field">
        <span className="dlg-label">{fieldLabel(t('printBookletSheets'))}</span>
        <span className="pdf-print-sheets">
          <NumberSpin disabled={locked}>
            <input
              type="number"
              min={1}
              max={sheets}
              value={Math.min(layout.sheetFrom ?? 1, sheets)}
              disabled={locked}
              aria-label={t('printBookletSheets')}
              onChange={(e) => set({ sheetFrom: clampInt(e.target.value, 1, sheets, 1) })}
            />
          </NumberSpin>
          <span>–</span>
          <NumberSpin disabled={locked}>
            <input
              type="number"
              min={1}
              max={sheets}
              value={Math.min(layout.sheetTo ?? sheets, sheets)}
              disabled={locked}
              aria-label={t('printBookletSheets')}
              onChange={(e) => set({ sheetTo: clampInt(e.target.value, 1, sheets, sheets) })}
            />
          </NumberSpin>
          <span>{t('printBookletSheetsOf', { n: sheets })}</span>
        </span>
      </div>
      <Choice
        label={t('printBinding')}
        value={layout.binding}
        options={BINDINGS.map(([value, label]) => ({ value, label: t(label) }))}
        disabled={locked}
        onPick={(binding) => set({ binding })}
      />
      {layout.bookletSubset === 'both' && (
        <p className="pdf-dlg-note">
          {t(print.manualDuplex ? 'printManualDuplexHint' : 'printBookletDuplexHint')}
        </p>
      )}
    </div>
  )
}

function PrinterGroup({
  print,
  advanced,
  toggleAdvanced,
}: {
  print: PrintJobApi
  advanced: boolean
  toggleAdvanced: () => void
}) {
  const { t } = useI18n()
  const layout = print.printLayout
  const systemDialog = print.printDevice === PRINT_SYSTEM_DIALOG
  const twoSided =
    layout.mode === 'booklet' ? layout.bookletSubset === 'both' : print.printDuplex !== 'simplex'
  const papers = [
    { value: 'document', label: t('printPaperDocument') },
    ...print.paperSizes.map((p) => ({ value: p.name, label: p.label })),
  ]
  // a paper the printer does not list is still the one chosen
  if (!papers.some((p) => p.value === layout.paper))
    papers.push({ value: layout.paper, label: layout.paper })
  return (
    <Group title={t('printPrinter')}>
      <div className="dlg-grid">
        <Choice
          wide
          label={t('printPrinter')}
          value={print.printDevice}
          options={[
            { value: '', label: t('printDefaultPrinter') },
            ...print.printers.map((p) => ({ value: p.name, label: p.displayName })),
            { value: PRINT_SYSTEM_DIALOG, label: t('printSystemDialog') },
          ]}
          onPick={print.choosePrinter}
        />
        {print.driverOptions.length > 0 && (
          <button
            type="button"
            className="dlg-options"
            aria-expanded={advanced}
            onClick={toggleAdvanced}
          >
            {t('printAdvanced')}
          </button>
        )}
        {advanced &&
          print.driverOptions.map((group) => (
            <Choice
              key={group.name}
              label={group.translation}
              value={print.driverChoices[group.name] ?? group.defaultValue ?? group.values[0] ?? ''}
              options={group.values.map((v) => ({ value: v, label: v }))}
              onPick={(v) => print.setDriverChoices((c) => ({ ...c, [group.name]: v }))}
            />
          ))}
        <label className="dlg-field">
          <span className="dlg-label">{fieldLabel(t('printCopies'))}</span>
          <NumberSpin disabled={systemDialog}>
            <input
              type="number"
              min={1}
              max={999}
              value={print.printCopies}
              disabled={systemDialog}
              onChange={(e) => print.setPrintCopies(clampInt(e.target.value, 1, 999, 1))}
            />
          </NumberSpin>
        </label>
        <Check
          label={t('printCollate')}
          checked={print.printCollate}
          disabled={systemDialog || print.printCopies < 2}
          onChange={print.setPrintCollate}
        />
        <Choice
          label={t('printDuplex')}
          value={print.printDuplex}
          options={PRINT_DUPLEX_MODES.map((m) => ({ value: m, label: t(DUPLEX_LABELS[m]) }))}
          disabled={systemDialog && !print.manualDuplex}
          onPick={print.setPrintDuplex}
        />
        {twoSided && (
          <Check
            label={t('printManualDuplex')}
            checked={print.manualDuplex}
            onChange={print.setManualDuplex}
          />
        )}
        {twoSided && print.printerCanDuplex === false && (
          <p className="pdf-dlg-note">{t('printManualDuplexHint')}</p>
        )}
        <Choice
          label={t('printPaper')}
          value={layout.paper}
          options={papers}
          disabled={print.layoutLocked}
          onPick={(name) =>
            print.choosePaper(print.paperSizes.find((p) => p.name === name) ?? 'document')
          }
        />
        <Check
          label={t('printGrayscale')}
          checked={print.printGrayscale}
          onChange={print.setPrintGrayscale}
        />
      </div>
    </Group>
  )
}

function PagesGroup({
  print,
  more,
  toggleMore,
}: {
  print: PrintJobApi
  more: boolean
  toggleMore: () => void
}) {
  const { t } = useI18n()
  const problem = print.printProblem
  const rangeInvalid = problem === 'range'
  const rangeErr = t('pagesRangeErr', { n: print.printPageCount })
  const parityErr = t('printSubsetEmpty')
  const parityLine = errorSlot<'parity' | 'reverse'>(
    'pdf-print-parity-error',
    'reverse',
    [parityErr],
    problem === 'empty' ? { field: 'parity', text: parityErr } : null,
  )
  return (
    <Group title={t('printPagesToPrint')}>
      <div className="dlg-check-list">
        <Radio
          name="print-range"
          label={t('printPagesAll')}
          checked={print.printMode === 'all'}
          onChange={() => print.setPrintMode('all')}
        />
        <Radio
          name="print-range"
          label={`${t('printPagesCurrent')} (${print.printCurrentPage})`}
          checked={print.printMode === 'current'}
          onChange={() => print.setPrintMode('current')}
        />
        <Radio
          name="print-range"
          label={t('printPagesRange')}
          checked={print.printMode === 'custom'}
          onChange={() => print.setPrintMode('custom')}
        />
        <input
          type="text"
          className={`dlg-input pdf-print-range${rangeInvalid ? ' invalid' : ''}`}
          value={print.printInput}
          placeholder={t('printRangeHint')}
          aria-label={t('printPagesRange')}
          aria-invalid={rangeInvalid}
          aria-describedby={rangeInvalid ? 'pdf-print-range-error' : undefined}
          onFocus={() => print.setPrintMode('custom')}
          onChange={(e) => {
            print.setPrintMode('custom')
            print.setPrintInput(e.target.value)
          }}
        />
        <FieldError
          id="pdf-print-range-error"
          error={rangeInvalid ? rangeErr : null}
          reserve={[rangeErr]}
        />
      </div>
      <button type="button" className="pdf-print-more" aria-expanded={more} onClick={toggleMore}>
        <FluentIcon name="next" size={12} />
        {t('printMoreOptions')}
      </button>
      {more && (
        <div className="dlg-grid">
          <Choice<PageParity>
            label={t('printOddEven')}
            value={print.printParity}
            options={[
              { value: 'all', label: t('printSubsetAll') },
              { value: 'odd', label: t('printSubsetOdd') },
              { value: 'even', label: t('printSubsetEven') },
            ]}
            ariaInvalid={problem === 'empty'}
            describedBy={problem === 'empty' ? 'pdf-print-parity-error' : undefined}
            onPick={print.setPrintParity}
          />
          {parityLine('parity')}
          <Check
            label={t('printReverse')}
            checked={print.printLayout.reverse}
            disabled={print.layoutLocked}
            onChange={(reverse) => print.setPrintLayout((l) => ({ ...l, reverse }))}
          />
          {parityLine('reverse')}
        </div>
      )}
    </Group>
  )
}

function LayoutGroups({ print }: { print: PrintJobApi }) {
  const { t } = useI18n()
  const layout = print.printLayout
  const locked = print.layoutLocked
  const set = (patch: Partial<PrintLayout>) => print.setPrintLayout((l) => ({ ...l, ...patch }))
  const auto = layout.orientation === 'auto'
  return (
    <>
      <Group title={t('printLayoutTitle')}>
        <div className="dlg-grid">
          <Choice
            wide
            label={t('printLayoutTitle')}
            value={layout.mode}
            options={MODES.map(([value, label]) => ({ value, label: t(label) }))}
            disabled={locked}
            onPick={(mode) => set({ mode })}
          />
        </div>
        <ModeFields print={print} />
      </Group>
      {layout.mode !== 'booklet' && (
        <Group title={t('printOrientation')}>
          <div className="dlg-check-list">
            <Radio
              name="print-orientation"
              label={t('printOrientationPortrait')}
              checked={layout.orientation === 'portrait'}
              disabled={locked || auto}
              onChange={() => set({ orientation: 'portrait' })}
            />
            <Radio
              name="print-orientation"
              label={t('printOrientationLandscape')}
              checked={layout.orientation === 'landscape'}
              disabled={locked || auto}
              onChange={() => set({ orientation: 'landscape' })}
            />
            <Check
              label={t('printAutoRotate')}
              checked={auto}
              disabled={locked}
              onChange={(on) => set({ orientation: on ? 'auto' : 'portrait' })}
            />
          </div>
        </Group>
      )}
      <Group title={t('printMarkups')}>
        <div className="dlg-grid">
          <Choice
            wide
            label={t('printMarkups')}
            value={layout.markups ? 'on' : 'off'}
            options={[
              { value: 'on', label: t('printMarkupsOn') },
              { value: 'off', label: t('printMarkupsOff') },
            ]}
            disabled={locked}
            onPick={(v) => set({ markups: v === 'on' })}
          />
        </div>
        {locked && <p className="pdf-dlg-note">{t('printLayoutLocked')}</p>}
      </Group>
    </>
  )
}

function PrintWindow({ print, children }: { print: PrintJobApi; children: ReactNode }) {
  const { t } = useI18n()
  const [pageSetup, setPageSetup] = useState(false)
  const close = () => print.setPrintDlg(false)
  const dialogRef = useModalDialog(close)
  const locked = print.layoutLocked
  const noPages = print.printProblem !== null
  return (
    <>
      <div className="modal-backdrop">
        <div
          ref={dialogRef}
          className="modal dlg pdf-one pdf-print-dialog"
          role="dialog"
          aria-modal="true"
          aria-label={t('print')}
        >
          <h2>{t('print')}</h2>
          <div className="dlg-body">
            <PrintPreview source={print.printPreview} grayscale={print.printGrayscale} />
            <div className="dlg-panel">{children}</div>
          </div>
          <div className="modal-actions">
            <button type="button" disabled={locked} onClick={() => setPageSetup(true)}>
              {t('printPageSetup')}
            </button>
            <button
              type="button"
              disabled={print.layoutIsPlain || locked || noPages}
              onClick={() => void print.saveLayoutAsPdf()}
            >
              {t('printSaveAsPdf')}
            </button>
            <span className="dlg-actions-gap" />
            <button type="button" onClick={close}>
              {t('cancel')}
            </button>
            <button
              type="button"
              className="btn-primary"
              disabled={noPages}
              onClick={print.confirmPrint}
            >
              {t('print')}
            </button>
          </div>
        </div>
      </div>
      {/* after the print dialog's backdrop, so it lies above it */}
      {pageSetup && <PageSetupDialog print={print} onClose={() => setPageSetup(false)} />}
    </>
  )
}

export function PrintDialog({ print }: { print: PrintJobApi }) {
  // kept here: what was unfolded stays so the next time the dialog opens
  const [more, setMore] = useState(false)
  const [advanced, setAdvanced] = useState(false)
  // the prompt between the passes of a two-sided print by hand outlives the dialog
  if (!print.printDlg) return <ManualDuplexDialog print={print} />
  return (
    <PrintWindow print={print}>
      <PrinterGroup
        print={print}
        advanced={advanced}
        toggleAdvanced={() => setAdvanced((v) => !v)}
      />
      <PagesGroup
        print={print}
        // what is wrong with the odd / even choice is said under it
        more={more || print.printProblem === 'empty'}
        toggleMore={() => setMore((v) => !v)}
      />
      <LayoutGroups print={print} />
    </PrintWindow>
  )
}
