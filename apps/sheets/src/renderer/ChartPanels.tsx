import { useEffect, useRef, useState } from 'react'

import { dialogTitle, Dropdown, fieldLabel, NumberSpin, rangeAt } from '@genoffice/ui'

import {
  comboSeriesSetDefaults,
  transposeChartSeries,
  type ChartVisualState,
} from '@genoffice/xlsx-gateway/domain/chart-visual'
import {
  editedSeriesRef,
  hasRefError,
  readSeriesRef,
  refErrorsOf,
  SeriesRefError,
  type SeriesRefErrors,
  type SeriesRefField,
} from './chart-series-fields'
import { ColorDropdown } from './ColorDropdown'
import { errorText } from './error-text'
import { FormatPaneFrame, FormatPaneSection } from './format-pane-parts'
import { useI18n, type StringKey, type TFunc } from './i18n/locale'
import {
  comboLineIndices,
  type ChartEditData,
  type ChartElementRef,
  type ChartVectorRead,
} from './WorkbookVisuals'
import { ErrorLine, useErrorLines } from './error-slot'
import { useModalDialog } from './modal-dialog'

const LEGEND_OPTIONS: readonly (readonly [string, StringKey])[] = [
  ['right', 'appLegendRight'],
  ['bottom', 'appLegendBottom'],
  ['top', 'appLegendTop'],
  ['left', 'appLegendLeft'],
  ['none', 'appNone'],
]
const LABEL_OPTIONS: readonly (readonly [string, StringKey])[] = [
  ['none', 'appNone'],
  ['value', 'appLabelValue'],
  ['percent', 'appLabelPercent'],
  ['category-percent', 'appLabelCategoryPercent'],
]

function chartFamily(chart: ChartVisualState): {
  isPie: boolean
  isDoughnut: boolean
  isBar: boolean
  hasAxes: boolean
} {
  const types = chart.chartTypes
  const isDoughnut = types.includes('doughnutChart')
  const isPie = isDoughnut || types.includes('pieChart')
  return {
    isPie,
    isDoughnut,
    isBar: types.includes('barChart'),
    hasAxes: !isPie && types.length > 0,
  }
}

function elementLabel(t: TFunc, element: ChartElementRef | null, chart: ChartVisualState): string {
  if (!element) return t('appChartArea')
  if (element.kind === 'series' || element.kind === 'point') {
    const series = chart.series[element.seriesIndex]
    const name = series?.name || t('appSeriesN', { n: element.seriesIndex + 1 })
    if (element.kind === 'series') return t('appSeriesQuoted', { name })
    const category = series?.categories[element.pointIndex] ?? `#${element.pointIndex + 1}`
    return t('appDataPointQuoted', { category })
  }
  return t(
    (
      {
        chart: 'appChartArea',
        title: 'appChartTitleEl',
        legend: 'appLegendEl',
        'value-axis': 'appValueAxis',
        'category-axis': 'appCategoryAxis',
      } as const
    )[element.kind],
  )
}

/// Number field that commits on blur/Enter and on each step; empty commits null (= auto).
function BoundInput({
  label,
  value,
  onCommit,
}: {
  readonly label: string
  readonly value: number | undefined
  readonly onCommit: (next: number | null) => void
}): React.JSX.Element {
  const { t } = useI18n()
  const ref = useRef<HTMLInputElement>(null)
  const shown = value === undefined ? '' : String(value)
  // Written into the same input, not a new one: the field being stepped keeps the focus.
  useEffect(() => {
    if (ref.current && ref.current.value !== shown) ref.current.value = shown
  }, [shown])
  const commit = (typed: string): void => {
    const raw = typed.trim()
    const parsed = Number(raw)
    if (raw === '') {
      if (value !== undefined) onCommit(null)
    } else if (Number.isFinite(parsed) && parsed !== value) {
      onCommit(parsed)
    }
  }
  return (
    <label className="pfp-row">
      <span>{label}</span>
      <NumberSpin onStep={commit}>
        <input
          ref={ref}
          type="number"
          defaultValue={shown}
          placeholder={t('appAuto')}
          onBlur={(event) => commit(event.target.value)}
          onKeyDown={(event) => {
            if (event.key === 'Enter') (event.target as HTMLInputElement).blur()
          }}
        />
      </NumberSpin>
    </label>
  )
}

/// Range that commits on release (pointer up / blur), not per tick — a drag
/// must land as one undo step, not dozens.
function BoundRange({
  label,
  min,
  max,
  step,
  value,
  onCommit,
}: {
  readonly label: string
  readonly min: number
  readonly max: number
  readonly step: number
  readonly value: number
  readonly onCommit: (next: number) => void
}): React.JSX.Element {
  const commit = (raw: string): void => {
    const next = Number(raw)
    if (Number.isFinite(next) && next !== value) onCommit(next)
  }
  return (
    <label className="pfp-row">
      <span>{label}</span>
      <input
        type="range"
        min={min}
        max={max}
        step={step}
        key={value}
        defaultValue={value}
        style={rangeAt(value, min, max)}
        onInput={(event) => {
          const input = event.currentTarget
          const at = rangeAt(Number(input.value), min, max)
          for (const [name, part] of Object.entries(at)) input.style.setProperty(name, String(part))
        }}
        onPointerUp={(event) => commit(event.currentTarget.value)}
        onBlur={(event) => commit(event.currentTarget.value)}
      />
    </label>
  )
}

/// Chart format task pane, scoped by the selected chart element.
export function ChartFormatPane({
  chart,
  element,
  onEdit,
  onClose,
}: {
  readonly chart: ChartVisualState
  readonly element: ChartElementRef | null
  readonly onEdit: (edit: ChartEditData) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const { isPie, isDoughnut, isBar, hasAxes } = chartFamily(chart)
  const primary = chart.series[0]
  return (
    <FormatPaneFrame
      className="chart-format-pane"
      title={t('appFormatHeader', { target: elementLabel(t, element, chart) })}
      onClose={onClose}
    >
      {(element?.kind === 'series' || element?.kind === 'point') && (
        <FormatPaneSection
          id="chart:element"
          title={element.kind === 'series' ? t('appSeries') : t('appDataPoint')}
        >
          <label className="pfp-row">
            <span>{t('appFillColor')}</span>
            <ColorDropdown
              label={t('appFillColor')}
              value={
                (element.kind === 'point'
                  ? chart.series[element.seriesIndex]?.pointColors?.find(
                      (entry) => entry.index === element.pointIndex,
                    )?.color
                  : undefined) ??
                chart.series[element.seriesIndex]?.color ??
                '#4472c4'
              }
              onPick={(color) => {
                if (!color) return
                if (element.kind === 'series') {
                  onEdit({ seriesColors: { [String(element.seriesIndex)]: color } })
                } else {
                  onEdit({
                    pointColors: {
                      [String(element.seriesIndex)]: { [String(element.pointIndex)]: color },
                    },
                  })
                }
              }}
            />
          </label>
          {isPie && element.kind === 'point' && element.seriesIndex === 0 && (
            <BoundRange
              label={t('appPointExplosion')}
              min={0}
              max={100}
              step={5}
              value={
                primary?.pointExplosions?.find((entry) => entry.index === element.pointIndex)
                  ?.pct ??
                primary?.explosionPct ??
                0
              }
              onCommit={(next) =>
                onEdit({
                  pointExplosions: { [String(element.pointIndex)]: next },
                })
              }
            />
          )}
        </FormatPaneSection>
      )}
      <FormatPaneSection id="chart:title" title={t('appTitle')}>
        <input
          className="dlg-input"
          type="text"
          aria-label={t('appTitle')}
          key={chart.title}
          defaultValue={chart.title}
          maxLength={255}
          onBlur={(event) => {
            const next = event.target.value
            if (next !== chart.title) onEdit({ title: next })
          }}
          onKeyDown={(event) => {
            if (event.key === 'Enter') (event.target as HTMLInputElement).blur()
          }}
        />
      </FormatPaneSection>
      <FormatPaneSection id="chart:legend" title={t('appLegendAndLabels')}>
        <label className="pfp-row">
          <span>{t('appLegendPosition')}</span>
          <Dropdown
            ariaLabel={t('appLegendPosition')}
            value={chart.legend ?? 'right'}
            options={LEGEND_OPTIONS.map(([value, key]) => ({ value, label: t(key) }))}
            onPick={(v) => onEdit({ legend: v as NonNullable<ChartEditData['legend']> })}
          />
        </label>
        <label className="pfp-row">
          <span>{t('appDataLabels')}</span>
          <Dropdown
            ariaLabel={t('appDataLabels')}
            value={chart.dataLabels ?? 'none'}
            options={LABEL_OPTIONS.filter(
              ([value]) => isPie || (value !== 'percent' && value !== 'category-percent'),
            ).map(([value, key]) => ({ value, label: t(key) }))}
            onPick={(v) => onEdit({ dataLabels: v as NonNullable<ChartEditData['dataLabels']> })}
          />
        </label>
        {(isBar || isPie) && chart.dataLabels !== undefined && chart.dataLabels !== 'none' && (
          <label className="pfp-row">
            <span>{t('appLabelPosition')}</span>
            {/* '' is the auto placeholder (the old <option> was disabled+hidden):
                it labels the unset state and is not pickable */}
            <Dropdown
              ariaLabel={t('appLabelPosition')}
              value={chart.dataLabelPosition ?? ''}
              options={[
                { value: '', label: t('appAuto'), disabled: true },
                { value: 'outside-end', label: t('appOutsideEnd') },
                { value: 'inside-end', label: t('appInsideEnd') },
                { value: 'center', label: t('appCenter') },
              ]}
              onPick={(v) => {
                if (v) {
                  onEdit({
                    dataLabelPosition: v as NonNullable<ChartEditData['dataLabelPosition']>,
                  })
                }
              }}
            />
          </label>
        )}
        {chart.dataLabels !== undefined && chart.dataLabels !== 'none' && (
          <label className="pfp-row">
            <span>{t('appLabelNumberFormat')}</span>
            <input
              className="dlg-input"
              type="text"
              key={chart.dataLabelFormat ?? ''}
              defaultValue={chart.dataLabelFormat ?? ''}
              placeholder={t('appLabelFormatPlaceholder')}
              maxLength={64}
              onBlur={(event) => {
                const next = event.target.value.trim()
                if (next && next !== chart.dataLabelFormat) onEdit({ dataLabelFormat: next })
              }}
              onKeyDown={(event) => {
                if (event.key === 'Enter') (event.target as HTMLInputElement).blur()
              }}
            />
          </label>
        )}
      </FormatPaneSection>
      {hasAxes && (
        <FormatPaneSection id="chart:axis" title={t('appValueAxis')}>
          <label className="pfp-check">
            <input
              type="checkbox"
              checked={chart.gridlines !== false}
              onChange={(event) => onEdit({ gridlines: event.target.checked })}
            />
            {t('appGridlines')}
          </label>
          <BoundInput
            label={t('appAxisMin')}
            value={chart.valueAxis?.min}
            onCommit={(min) => onEdit({ valueAxis: { min } })}
          />
          <BoundInput
            label={t('appAxisMax')}
            value={chart.valueAxis?.max}
            onCommit={(max) => onEdit({ valueAxis: { max } })}
          />
        </FormatPaneSection>
      )}
      {isBar && (
        <FormatPaneSection id="chart:bars" title={t('appBarSection')}>
          <BoundRange
            label={t('appGapWidth')}
            min={0}
            max={500}
            step={10}
            value={chart.gapWidthPct ?? 150}
            onCommit={(next) => onEdit({ gapWidthPct: next })}
          />
        </FormatPaneSection>
      )}
      {isPie && (
        <FormatPaneSection
          id="chart:pie"
          title={isDoughnut ? t('appDoughnutSection') : t('appChartPie')}
        >
          <BoundRange
            label={t('appPieExplosion')}
            min={0}
            max={100}
            step={5}
            value={primary?.explosionPct ?? 0}
            onCommit={(next) => onEdit({ explosionPct: next })}
          />
          {isDoughnut && (
            <BoundRange
              label={t('appHoleSize')}
              min={10}
              max={90}
              step={5}
              value={chart.holeSizePct ?? 50}
              onCommit={(next) => onEdit({ holeSizePct: next })}
            />
          )}
        </FormatPaneSection>
      )}
    </FormatPaneFrame>
  )
}

const REF_KEYS = { values: 'valuesRange', categories: 'categoriesRange' } as const

interface SeriesRow {
  /// Stays with the row when it is moved.
  id: number
  name: string
  valuesRange: string
  categoriesRange: string
  /// Index into the chart's current series; null for a freshly added row.
  source: number | null
  /// Combo rows: plot group the series joins (column = barChart family).
  plot: 'column' | 'line'
  /// Combo rows: the series rides the secondary value axis.
  secondary: boolean
  errors: SeriesRefErrors
}

/// Excel's Select Data Source: rename / repoint / add / remove / reorder
/// series, plus switch row-column. Applies as one full series replacement.
/// On a combo chart every row also picks its plot group and axis set, so the
/// dialog doubles as Excel's per-series Change Chart Type.
export function SelectDataDialog({
  chart,
  supported,
  readVector,
  onApply,
  onClose,
}: {
  readonly chart: ChartVisualState
  /// Fail-closed families only (exotic multi-plot charts, 3D); the save
  /// pipeline rebuilds single-plot charts and bar+line combos.
  readonly supported: boolean
  readonly readVector?: ((range: string) => Promise<ChartVectorRead>) | undefined
  readonly onApply: (edit: ChartEditData) => void
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const isCombo = chart.chartTypes.includes('barChart') && chart.chartTypes.includes('lineChart')
  // Combo series carry their group in series.plot; a session-added combo has
  // no tags and renders its last series as a line — start the dropdowns from
  // what the canvas shows.
  const lineIndices = isCombo ? comboLineIndices(chart.series) : new Set<number>()
  const [rows, setRows] = useState<SeriesRow[]>(
    chart.series.map((series, index) => ({
      id: index,
      errors: {},
      name: series.name,
      valuesRange: series.valuesRef ?? '',
      categoriesRange: series.categoriesRef ?? '',
      source: index,
      plot: isCombo && (series.plot === 'lineChart' || lineIndices.has(index)) ? 'line' : 'column',
      secondary:
        isCombo &&
        (series.secondaryAxis ??
          (chart.secondaryYAxis !== undefined &&
            (series.plot === 'lineChart' || lineIndices.has(index)))),
    })),
  )
  /// an error of no field
  const [error, setError] = useState<string | null>(null)
  const nextId = useRef(chart.series.length)
  const [isBusy, setIsBusy] = useState(false)
  const [selected, setSelected] = useState(0)
  const rowsRef = useRef(rows)
  rowsRef.current = rows
  const row = rows[selected]

  const patchRow = (index: number, patch: Partial<SeriesRow>): void =>
    setRows((previous) => previous.map((row, at) => (at === index ? { ...row, ...patch } : row)))
  const setRange = (index: number, field: SeriesRefField, text: string): void => {
    setError(null)
    setRows((previous) =>
      previous.map((row, at) =>
        at === index
          ? { ...row, [REF_KEYS[field]]: text, errors: { ...row.errors, [field]: undefined } }
          : row,
      ),
    )
  }
  const moveRow = (index: number, delta: -1 | 1): void => {
    setSelected(index + delta)
    setRows((previous) => {
      const next = [...previous]
      const target = index + delta
      const row = next[index]
      const other = next[target]
      if (!row || !other) return previous
      next[index] = other
      next[target] = row
      return next
    })
  }
  const addRow = (): void => {
    const id = nextId.current++
    setSelected(rows.length)
    setRows((previous) => [
      ...previous,
      {
        id,
        errors: {},
        name: '',
        valuesRange: '',
        categoriesRange: '',
        source: null,
        plot: 'column',
        secondary: false,
      },
    ])
  }
  const removeRow = (index: number): void => {
    setSelected(Math.max(0, Math.min(index, rows.length - 2)))
    setRows((previous) => previous.filter((_, at) => at !== index))
  }

  /// A blank field means the series keeps what it has.
  const restoreBlankRef = (index: number, field: SeriesRefField): void =>
    setRows((previous) =>
      previous.map((row, at) => {
        const key = REF_KEYS[field]
        if (at !== index || row[key].trim() !== '') return row
        const original = row.source === null ? undefined : chart.series[row.source]
        const ref = field === 'values' ? original?.valuesRef : original?.categoriesRef
        return { ...row, [key]: ref ?? '' }
      }),
    )

  /// Reads every row, so that all wrong fields are marked at once.
  async function buildSeriesSet(): Promise<{
    readonly entries: NonNullable<ChartEditData['seriesSet']>
    readonly failures: readonly SeriesRefError[]
  }> {
    const entries: NonNullable<ChartEditData['seriesSet']> = []
    const failures: SeriesRefError[] = []
    const failed = t('dlgSeriesUnreadable')
    const read = async (
      reader: NonNullable<typeof readVector>,
      range: string,
      at: number,
      field: SeriesRefField,
    ): Promise<ChartVectorRead | null> => {
      try {
        return await readSeriesRef(() => reader(range), at, field, failed)
      } catch (reason: unknown) {
        if (!(reason instanceof SeriesRefError)) throw reason
        failures.push(reason)
        return null
      }
    }
    for (const [at, row] of rows.entries()) {
      const original = row.source === null ? undefined : chart.series[row.source]
      const name = row.name.trim() || original?.name || t('appSeriesN', { n: at + 1 })
      const valuesRange = editedSeriesRef(row.valuesRange, original?.valuesRef)
      const categoriesRange = editedSeriesRef(row.categoriesRange, original?.categoriesRef)
      if (!original && !valuesRange) {
        failures.push(new SeriesRefError(t('appSeriesNeedsValues', { name }), at, 'values'))
      }
      if ((valuesRange || categoriesRange) && !readVector) {
        throw new Error(t('appChartNoRepoint'))
      }
      let values = original?.values ?? []
      let valuesRef = original?.valuesRef
      if (valuesRange && readVector) {
        const vector = await read(readVector, valuesRange, at, 'values')
        if (vector) {
          values = vector.vector.map((value) => {
            const numeric = typeof value === 'number' ? value : Number(String(value ?? '').trim())
            return Number.isFinite(numeric) ? numeric : 0
          })
          valuesRef = vector.ref
        }
      }
      let categories = original?.categories
      let categoriesRef = original?.categoriesRef
      if (categoriesRange && readVector) {
        const vector = await read(readVector, categoriesRange, at, 'categories')
        if (vector) {
          categories = vector.vector.map((value) => String(value ?? '').slice(0, 255))
          categoriesRef = vector.ref
        }
      }
      entries.push({
        name: name.slice(0, 255),
        values,
        ...(categories === undefined ? {} : { categories }),
        ...(valuesRef === undefined ? {} : { valuesRef }),
        ...(categoriesRef === undefined ? {} : { categoriesRef }),
        ...(original?.color === undefined ? {} : { color: original.color }),
        // Combo tags: a fully-tagged set re-derives the chart's plot groups.
        ...(isCombo
          ? {
              plot: (row.plot === 'line' ? 'lineChart' : 'barChart') as 'lineChart' | 'barChart',
              secondaryAxis: row.secondary,
            }
          : {}),
      })
    }
    if (entries.length === 0) throw new Error(t('appKeepOneSeries'))
    return { entries, failures }
  }

  function switchRowColumn(): void {
    const seriesSet = transposeChartSeries(chart.series, (n) => t('appSeriesN', { n }))
    if (!seriesSet) {
      setError(t('appNoCategoriesToSwitch'))
      return
    }
    // A transposed combo keeps Insert Chart's shape; an untagged set would
    // collapse it into plain bars.
    onApply({ seriesSet: isCombo ? comboSeriesSetDefaults(seriesSet) : seriesSet })
    onClose()
  }

  const { line, marks } = useErrorLines()
  // the string carries its own plus sign for a plain button
  const addLabel = t('appAddSeries').replace(/^[＋+]\s*/, '')
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg select-data-dialog"
        role="dialog"
        {...modal}
        aria-label={t('appSelectDataSource')}
      >
        <h2>{dialogTitle(t('appSelectDataSource'))}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            {!supported && <p className="dlg-message">{t('appSelectDataUnsupported')}</p>}
            {supported && (
              <section className="dlg-group">
                <div className="series-columns">
                  <div className="series-side">
                    <div className="series-head">
                      <h3>{t('appLegendEntries')}</h3>
                      <button
                        type="button"
                        className="dlg-btn dlg-btn-small"
                        data-tip={t('appMoveUp')}
                        aria-label={t('appMoveUp')}
                        disabled={!row || selected === 0}
                        onClick={() => moveRow(selected, -1)}
                      >
                        ↑
                      </button>
                      <button
                        type="button"
                        className="dlg-btn dlg-btn-small"
                        data-tip={t('appMoveDown')}
                        aria-label={t('appMoveDown')}
                        disabled={!row || selected === rows.length - 1}
                        onClick={() => moveRow(selected, 1)}
                      >
                        ↓
                      </button>
                    </div>
                    <div className="dlg-list" role="listbox" aria-label={t('appLegendEntries')}>
                      {rows.map((entry, index) => (
                        <button
                          key={index}
                          type="button"
                          role="option"
                          aria-selected={index === selected}
                          className={
                            [index === selected && 'active', hasRefError(entry.errors) && 'wrong']
                              .filter(Boolean)
                              .join(' ') || undefined
                          }
                          title={entry.errors.values ?? entry.errors.categories}
                          onClick={() => {
                            setSelected(index)
                            setError(null)
                          }}
                        >
                          {entry.name || t('appSeriesN', { n: index + 1 })}
                        </button>
                      ))}
                    </div>
                    <div className="series-tools">
                      <button
                        type="button"
                        className="dlg-btn dlg-btn-small"
                        data-tip={addLabel}
                        aria-label={addLabel}
                        disabled={rows.length >= 24}
                        onClick={addRow}
                      >
                        +
                      </button>
                      <button
                        type="button"
                        className="dlg-btn dlg-btn-small"
                        data-tip={t('appRemoveSeries')}
                        aria-label={t('appRemoveSeries')}
                        disabled={!row}
                        onClick={() => removeRow(selected)}
                      >
                        −
                      </button>
                      <button
                        type="button"
                        className="dlg-btn"
                        disabled={chart.series.length === 0}
                        onClick={switchRowColumn}
                      >
                        {t('appSwitchRowColumn')}
                      </button>
                    </div>
                  </div>
                  {row && (
                    <div className="dlg-grid dlg-one">
                      <label className="dlg-field">
                        <span className="dlg-label">{fieldLabel(t('appSeriesName'))}</span>
                        <input
                          autoFocus
                          value={row.name}
                          placeholder={t('appSeriesN', { n: selected + 1 })}
                          onChange={(event) => patchRow(selected, { name: event.target.value })}
                        />
                      </label>
                      <label className="dlg-field">
                        <span className="dlg-label">{fieldLabel(t('appValuesRange'))}</span>
                        <input
                          value={row.valuesRange}
                          placeholder={
                            row.source !== null ? t('appKeepUnchanged') : t('appValuesRangeExample')
                          }
                          {...marks('values', row.errors.values)}
                          onBlur={() => restoreBlankRef(selected, 'values')}
                          onChange={(event) => setRange(selected, 'values', event.target.value)}
                        />
                      </label>
                      {line('values', row.errors.values)}
                      {isCombo && (
                        <>
                          <label className="dlg-field">
                            <span className="dlg-label">{fieldLabel(t('appSeriesType'))}</span>
                            <Dropdown<SeriesRow['plot']>
                              ariaLabel={fieldLabel(t('appSeriesType'))}
                              value={row.plot}
                              options={[
                                { value: 'column', label: t('appChartColumn') },
                                { value: 'line', label: t('appChartLine') },
                              ]}
                              onPick={(plot) => patchRow(selected, { plot })}
                            />
                          </label>
                          <label className="dlg-check dlg-beside">
                            <input
                              type="checkbox"
                              checked={row.secondary}
                              onChange={(event) =>
                                patchRow(selected, { secondary: event.target.checked })
                              }
                            />
                            {t('appSecondaryAxis')}
                          </label>
                        </>
                      )}
                    </div>
                  )}
                </div>
                {row && (
                  <div className="dlg-grid dlg-one series-categories">
                    <label className="dlg-field">
                      <span className="dlg-label">{fieldLabel(t('appCategoriesRange'))}</span>
                      <input
                        value={row.categoriesRange}
                        placeholder={
                          row.source !== null
                            ? t('appKeepUnchanged')
                            : t('appCategoriesRangeExample')
                        }
                        {...marks('categories', row.errors.categories)}
                        onBlur={() => restoreBlankRef(selected, 'categories')}
                        onChange={(event) => setRange(selected, 'categories', event.target.value)}
                      />
                    </label>
                    {/* the line of Y values stands beside the list and adds no height */}
                    {line('categories', row.errors.categories) ?? (
                      <ErrorLine text={error ?? undefined} />
                    )}
                  </div>
                )}
              </section>
            )}
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('appCancel')}
          </button>
          <button
            type="button"
            className="primary"
            disabled={
              !supported ||
              isBusy ||
              rows.length === 0 ||
              rows.some((entry) => hasRefError(entry.errors))
            }
            onClick={() => {
              // Rows can be moved or removed while the ranges are read.
              const submitted = rows
              setIsBusy(true)
              setError(null)
              buildSeriesSet()
                .then(({ entries, failures }) => {
                  if (failures.length === 0) {
                    onApply({ seriesSet: entries })
                    onClose()
                    return
                  }
                  const wrong = new Map(submitted.map((was, at) => [was.id, { was, at }] as const))
                  const marked = rowsRef.current.map((row) => {
                    const from = wrong.get(row.id)
                    if (!from) return row
                    const errors = refErrorsOf(
                      failures,
                      from.at,
                      (field) => row[REF_KEYS[field]] === from.was[REF_KEYS[field]],
                    )
                    return { ...row, errors }
                  })
                  setRows(marked)
                  setSelected((current) => {
                    if (hasRefError(marked[current]?.errors ?? {})) return current
                    const first = marked.findIndex((row) => hasRefError(row.errors))
                    return first < 0 ? current : first
                  })
                })
                .catch((reason: unknown) => {
                  setError(errorText(reason, t('dlgSeriesUnreadable')))
                })
                .finally(() => setIsBusy(false))
            }}
          >
            {isBusy ? t('appReading') : t('appOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
