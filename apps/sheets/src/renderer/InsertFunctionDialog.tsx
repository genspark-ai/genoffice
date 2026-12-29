import type { IFunctionInfo } from '@univerjs/engine-formula'
import { useMemo, useState } from 'react'

import { dialogTitle, Dropdown, fieldLabel } from '@genoffice/ui'

import {
  buildFunctionCatalog,
  FUNCTION_CATEGORIES,
  searchFunctions,
  type FunctionCategory,
  type FunctionSpec,
} from './function-catalog'
import { useI18n, type StringKey } from './i18n/locale'
import { useModalDialog } from './modal-dialog'

/// Excel's Insert Function (step one): browse/search the engine's function
/// catalog, read the syntax, hand the pick to Function Arguments.

interface FallbackSpec {
  readonly name: string
  readonly category: FunctionCategory
  readonly syntax: string
  readonly descKey: StringKey
}

/// Functions the engine may implement without describing (the app's own
/// executors); only names missing from the live registry are used.
const FALLBACK_CATALOG: readonly FallbackSpec[] = [
  { name: 'SUM', category: 'Math', syntax: 'SUM(number1, [number2], …)', descKey: 'dlgFnDescSum' },
  {
    name: 'SUMIF',
    category: 'Math',
    syntax: 'SUMIF(range, criteria, [sum_range])',
    descKey: 'dlgFnDescSumif',
  },
  {
    name: 'SUMIFS',
    category: 'Math',
    syntax: 'SUMIFS(sum_range, criteria_range1, criteria1, …)',
    descKey: 'dlgFnDescSumifs',
  },
  {
    name: 'SUMPRODUCT',
    category: 'Math',
    syntax: 'SUMPRODUCT(array1, [array2], …)',
    descKey: 'dlgFnDescSumproduct',
  },
  {
    name: 'SUBTOTAL',
    category: 'Math',
    syntax: 'SUBTOTAL(function_num, ref1, …)',
    descKey: 'dlgFnDescSubtotal',
  },
  {
    name: 'ROUND',
    category: 'Math',
    syntax: 'ROUND(number, num_digits)',
    descKey: 'dlgFnDescRound',
  },
  {
    name: 'ROUNDUP',
    category: 'Math',
    syntax: 'ROUNDUP(number, num_digits)',
    descKey: 'dlgFnDescRoundup',
  },
  {
    name: 'ROUNDDOWN',
    category: 'Math',
    syntax: 'ROUNDDOWN(number, num_digits)',
    descKey: 'dlgFnDescRounddown',
  },
  { name: 'ABS', category: 'Math', syntax: 'ABS(number)', descKey: 'dlgFnDescAbs' },
  { name: 'INT', category: 'Math', syntax: 'INT(number)', descKey: 'dlgFnDescInt' },
  { name: 'MOD', category: 'Math', syntax: 'MOD(number, divisor)', descKey: 'dlgFnDescMod' },
  { name: 'POWER', category: 'Math', syntax: 'POWER(number, power)', descKey: 'dlgFnDescPower' },
  { name: 'SQRT', category: 'Math', syntax: 'SQRT(number)', descKey: 'dlgFnDescSqrt' },
  { name: 'RAND', category: 'Math', syntax: 'RAND()', descKey: 'dlgFnDescRand' },
  {
    name: 'RANDBETWEEN',
    category: 'Math',
    syntax: 'RANDBETWEEN(bottom, top)',
    descKey: 'dlgFnDescRandbetween',
  },
  {
    name: 'AVERAGE',
    category: 'Statistical',
    syntax: 'AVERAGE(number1, [number2], …)',
    descKey: 'dlgFnDescAverage',
  },
  {
    name: 'AVERAGEIF',
    category: 'Statistical',
    syntax: 'AVERAGEIF(range, criteria, [average_range])',
    descKey: 'dlgFnDescAverageif',
  },
  {
    name: 'COUNT',
    category: 'Statistical',
    syntax: 'COUNT(value1, [value2], …)',
    descKey: 'dlgFnDescCount',
  },
  {
    name: 'COUNTA',
    category: 'Statistical',
    syntax: 'COUNTA(value1, [value2], …)',
    descKey: 'dlgFnDescCounta',
  },
  {
    name: 'COUNTIF',
    category: 'Statistical',
    syntax: 'COUNTIF(range, criteria)',
    descKey: 'dlgFnDescCountif',
  },
  {
    name: 'COUNTIFS',
    category: 'Statistical',
    syntax: 'COUNTIFS(criteria_range1, criteria1, …)',
    descKey: 'dlgFnDescCountifs',
  },
  {
    name: 'MIN',
    category: 'Statistical',
    syntax: 'MIN(number1, [number2], …)',
    descKey: 'dlgFnDescMin',
  },
  {
    name: 'MAX',
    category: 'Statistical',
    syntax: 'MAX(number1, [number2], …)',
    descKey: 'dlgFnDescMax',
  },
  {
    name: 'MEDIAN',
    category: 'Statistical',
    syntax: 'MEDIAN(number1, [number2], …)',
    descKey: 'dlgFnDescMedian',
  },
  {
    name: 'RANK',
    category: 'Statistical',
    syntax: 'RANK(number, ref, [order])',
    descKey: 'dlgFnDescRank',
  },
  { name: 'LARGE', category: 'Statistical', syntax: 'LARGE(array, k)', descKey: 'dlgFnDescLarge' },
  { name: 'SMALL', category: 'Statistical', syntax: 'SMALL(array, k)', descKey: 'dlgFnDescSmall' },
  {
    name: 'IF',
    category: 'Logical',
    syntax: 'IF(logical_test, value_if_true, [value_if_false])',
    descKey: 'dlgFnDescIf',
  },
  {
    name: 'IFERROR',
    category: 'Logical',
    syntax: 'IFERROR(value, value_if_error)',
    descKey: 'dlgFnDescIferror',
  },
  {
    name: 'AND',
    category: 'Logical',
    syntax: 'AND(logical1, [logical2], …)',
    descKey: 'dlgFnDescAnd',
  },
  {
    name: 'OR',
    category: 'Logical',
    syntax: 'OR(logical1, [logical2], …)',
    descKey: 'dlgFnDescOr',
  },
  { name: 'NOT', category: 'Logical', syntax: 'NOT(logical)', descKey: 'dlgFnDescNot' },
  {
    name: 'VLOOKUP',
    category: 'Lookup',
    syntax: 'VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])',
    descKey: 'dlgFnDescVlookup',
  },
  {
    name: 'HLOOKUP',
    category: 'Lookup',
    syntax: 'HLOOKUP(lookup_value, table_array, row_index_num, [range_lookup])',
    descKey: 'dlgFnDescHlookup',
  },
  {
    name: 'INDEX',
    category: 'Lookup',
    syntax: 'INDEX(array, row_num, [column_num])',
    descKey: 'dlgFnDescIndex',
  },
  {
    name: 'MATCH',
    category: 'Lookup',
    syntax: 'MATCH(lookup_value, lookup_array, [match_type])',
    descKey: 'dlgFnDescMatch',
  },
  {
    name: 'CHOOSE',
    category: 'Lookup',
    syntax: 'CHOOSE(index_num, value1, [value2], …)',
    descKey: 'dlgFnDescChoose',
  },
  {
    name: 'CONCATENATE',
    category: 'Text',
    syntax: 'CONCATENATE(text1, [text2], …)',
    descKey: 'dlgFnDescConcatenate',
  },
  { name: 'TEXT', category: 'Text', syntax: 'TEXT(value, format_text)', descKey: 'dlgFnDescText' },
  { name: 'LEFT', category: 'Text', syntax: 'LEFT(text, [num_chars])', descKey: 'dlgFnDescLeft' },
  {
    name: 'RIGHT',
    category: 'Text',
    syntax: 'RIGHT(text, [num_chars])',
    descKey: 'dlgFnDescRight',
  },
  {
    name: 'MID',
    category: 'Text',
    syntax: 'MID(text, start_num, num_chars)',
    descKey: 'dlgFnDescMid',
  },
  { name: 'LEN', category: 'Text', syntax: 'LEN(text)', descKey: 'dlgFnDescLen' },
  { name: 'TRIM', category: 'Text', syntax: 'TRIM(text)', descKey: 'dlgFnDescTrim' },
  { name: 'UPPER', category: 'Text', syntax: 'UPPER(text)', descKey: 'dlgFnDescUpper' },
  { name: 'LOWER', category: 'Text', syntax: 'LOWER(text)', descKey: 'dlgFnDescLower' },
  {
    name: 'SUBSTITUTE',
    category: 'Text',
    syntax: 'SUBSTITUTE(text, old_text, new_text, [instance_num])',
    descKey: 'dlgFnDescSubstitute',
  },
  { name: 'TODAY', category: 'Date & Time', syntax: 'TODAY()', descKey: 'dlgFnDescToday' },
  { name: 'NOW', category: 'Date & Time', syntax: 'NOW()', descKey: 'dlgFnDescNow' },
  {
    name: 'DATE',
    category: 'Date & Time',
    syntax: 'DATE(year, month, day)',
    descKey: 'dlgFnDescDate',
  },
  {
    name: 'YEAR',
    category: 'Date & Time',
    syntax: 'YEAR(serial_number)',
    descKey: 'dlgFnDescYear',
  },
  {
    name: 'MONTH',
    category: 'Date & Time',
    syntax: 'MONTH(serial_number)',
    descKey: 'dlgFnDescMonth',
  },
  { name: 'DAY', category: 'Date & Time', syntax: 'DAY(serial_number)', descKey: 'dlgFnDescDay' },
  {
    name: 'EDATE',
    category: 'Date & Time',
    syntax: 'EDATE(start_date, months)',
    descKey: 'dlgFnDescEdate',
  },
  {
    name: 'PMT',
    category: 'Financial',
    syntax: 'PMT(rate, nper, pv, [fv], [type])',
    descKey: 'dlgFnDescPmt',
  },
  {
    name: 'FV',
    category: 'Financial',
    syntax: 'FV(rate, nper, pmt, [pv], [type])',
    descKey: 'dlgFnDescFv',
  },
  {
    name: 'PV',
    category: 'Financial',
    syntax: 'PV(rate, nper, pmt, [fv], [type])',
    descKey: 'dlgFnDescPv',
  },
  {
    name: 'RATE',
    category: 'Financial',
    syntax: 'RATE(nper, pmt, pv, [fv], [type], [guess])',
    descKey: 'dlgFnDescRate',
  },
  {
    name: 'NPER',
    category: 'Financial',
    syntax: 'NPER(rate, pmt, pv, [fv], [type])',
    descKey: 'dlgFnDescNper',
  },
  {
    name: 'NPV',
    category: 'Financial',
    syntax: 'NPV(rate, value1, [value2], …)',
    descKey: 'dlgFnDescNpv',
  },
  { name: 'IRR', category: 'Financial', syntax: 'IRR(values, [guess])', descKey: 'dlgFnDescIrr' },
]

const CATEGORY_LABELS: Record<'Recent' | 'All' | FunctionCategory, StringKey> = {
  Recent: 'dlgFnCatRecent',
  All: 'dlgFnCatAll',
  Financial: 'dlgFnCatFinancial',
  'Date & Time': 'dlgFnCatDateTime',
  Math: 'dlgFnCatMath',
  Statistical: 'dlgFnCatStatistical',
  Lookup: 'dlgFnCatLookup',
  Database: 'dlgFnCatDatabase',
  Text: 'dlgFnCatText',
  Logical: 'dlgFnCatLogical',
  Information: 'dlgFnCatInformation',
  Engineering: 'dlgFnCatEngineering',
  Cube: 'dlgFnCatCube',
  Compatibility: 'dlgFnCatCompatibility',
  Web: 'dlgFnCatWeb',
  Array: 'dlgFnCatArray',
  Other: 'dlgFnCatOther',
}

type CategoryId = keyof typeof CATEGORY_LABELS

/// Live engine descriptions plus the app's own executors, rebuilt when the
/// UI language changes (the fallback texts are ours to translate).
export function useFunctionCatalog(functions: readonly IFunctionInfo[]): FunctionSpec[] {
  const { t, lang } = useI18n()
  return useMemo(
    () =>
      buildFunctionCatalog(
        functions,
        FALLBACK_CATALOG.map((spec) => {
          const description = t(spec.descKey)
          return { ...spec, abstract: description, description }
        }),
      ),
    [functions, lang],
  )
}

export function InsertFunctionDialog({
  targetLabel,
  catalog,
  recent,
  onPick,
  onClose,
  initialCategory,
}: {
  /// A1 label of the destination cell, for the dialog header.
  readonly targetLabel: string
  readonly catalog: readonly FunctionSpec[]
  /// Most Recently Used names, newest first.
  readonly recent: readonly string[]
  readonly onPick: (spec: FunctionSpec) => void
  readonly onClose: () => void
  /// Category to open on (the Formulas tab's category buttons pass their own).
  readonly initialCategory?: string
}): React.JSX.Element {
  const { t } = useI18n()
  const categories = useMemo<CategoryId[]>(() => {
    const present = new Set(catalog.map((spec) => spec.category))
    return ['Recent', 'All', ...FUNCTION_CATEGORIES.filter((name) => present.has(name))]
  }, [catalog])
  const [query, setQuery] = useState('')
  const [category, setCategory] = useState<CategoryId>(
    initialCategory && (categories as string[]).includes(initialCategory)
      ? (initialCategory as CategoryId)
      : 'Recent',
  )
  const [picked, setPicked] = useState<FunctionSpec | null>(null)

  const matches = useMemo(() => {
    if (query.trim() !== '') return searchFunctions(catalog, query)
    const inCategory = (spec: FunctionSpec): boolean =>
      category === 'All' ||
      (category === 'Recent' ? recent.includes(spec.name) : spec.category === category)
    const list = catalog.filter(inCategory)
    if (category !== 'Recent') return list
    return [...list].sort((a, b) => recent.indexOf(a.name) - recent.indexOf(b.name))
  }, [catalog, query, category, recent])

  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg insert-function-dialog"
        role="dialog"
        {...modal}
        aria-label={t('appInsertFunction')}
      >
        <h2>{dialogTitle(t('dlgFnTitle', { target: targetLabel }))}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <section className="dlg-group">
              <input
                className="dlg-input"
                autoFocus
                aria-label={dialogTitle(t('dlgFnSearchPlaceholder'))}
                placeholder={t('dlgFnSearchPlaceholder')}
                value={query}
                onChange={(event) => setQuery(event.target.value)}
              />
              <div className="dlg-grid dlg-one">
                <label className="dlg-field">
                  <span className="dlg-label">{fieldLabel(t('dlgFnSelectCategory'))}</span>
                  <Dropdown
                    ariaLabel={fieldLabel(t('dlgFnSelectCategory'))}
                    value={category}
                    options={categories.map((name) => ({
                      value: name,
                      label: t(CATEGORY_LABELS[name]),
                    }))}
                    onPick={setCategory}
                  />
                </label>
              </div>
              <div className="fn-choice">
                <span className="dlg-label">{fieldLabel(t('dlgFnSelectFunction'))}</span>
                <div
                  className="dlg-list fn-list"
                  role="listbox"
                  aria-label={fieldLabel(t('dlgFnSelectFunction'))}
                >
                  {matches.map((spec) => (
                    <button
                      key={spec.name}
                      type="button"
                      className={`fn-row${picked?.name === spec.name ? ' active' : ''}`}
                      role="option"
                      aria-selected={picked?.name === spec.name}
                      onClick={() => setPicked(spec)}
                      onDoubleClick={() => onPick(spec)}
                    >
                      <strong>{spec.name}</strong>
                      <span>{spec.abstract}</span>
                    </button>
                  ))}
                  {matches.length === 0 && <p className="dlg-note">{t('dlgFnNoMatch')}</p>}
                </div>
                {picked && (
                  <div
                    className="fn-syntax"
                    onAnimationEnd={(event) =>
                      event.currentTarget.parentElement
                        ?.querySelector('.fn-row.active')
                        ?.scrollIntoView({ block: 'nearest' })
                    }
                  >
                    <strong>{picked.syntax}</strong>
                    <p>{picked.description}</p>
                  </div>
                )}
              </div>
            </section>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button
            type="button"
            className="primary"
            disabled={picked === null}
            onClick={() => picked && onPick(picked)}
          >
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
