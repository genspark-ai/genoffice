import { useEffect, useMemo, useRef, useState } from 'react'

import { dialogTitle, Dropdown } from '@genoffice/ui'

import {
  buildFunctionCall,
  formatPreviewValue,
  parameterRows,
  type PreviewValue,
  requiredFilled,
} from './function-arguments'
import {
  formatExternalRef,
  type ExternalPickTarget,
  type FunctionArgumentsHost,
  type FunctionTarget,
} from './function-arguments-runtime'
import type { FunctionSpec } from './function-catalog'
import { useI18n } from './i18n/locale'
import { useErrorSlot } from './error-slot'
import { useModalDialog } from './modal-dialog'

/// Excel's Function Arguments: one input per parameter, each previewing its
/// value, the whole call's result underneath. The card floats without a
/// backdrop so a click or drag on the grid fills the active argument.

const PREVIEW_DEBOUNCE_MS = 150

export function FunctionArgumentsDialog({
  spec,
  target,
  initialArgs,
  host,
  error,
  onOk,
  onCancel,
  onArgsChange,
}: {
  readonly spec: FunctionSpec
  readonly target: FunctionTarget
  readonly initialArgs: readonly string[]
  readonly host: Pick<
    FunctionArgumentsHost,
    'evaluate' | 'observeRangePick' | 'listExternalPickTargets' | 'pickExternalRange'
  >
  readonly error: string | null
  readonly onOk: (args: readonly string[]) => void
  readonly onCancel: () => void
  /** every edit of the arguments, for the target cell's live formula preview (genoffice#3172) */
  readonly onArgsChange?: (args: readonly string[]) => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [args, setArgs] = useState<string[]>([...initialArgs])
  const [active, setActive] = useState(0)
  const [collapsed, setCollapsed] = useState(false)
  const [previews, setPreviews] = useState<ReadonlyMap<string, string>>(new Map())
  /// Linked workbooks of the edited file: open ones take a grid pick through
  /// another tab, closed ones a typed range (genoffice#2109).
  const [pickTargets, setPickTargets] = useState<readonly ExternalPickTarget[]>([])
  const [pickingName, setPickingName] = useState<string | null>(null)
  const [typedSheets, setTypedSheets] = useState<ReadonlyMap<number, string>>(new Map())
  const [typedRange, setTypedRange] = useState('')
  const inputRefs = useRef<(HTMLInputElement | null)[]>([])
  const activeRef = useRef(0)
  const disposePickRef = useRef<(() => void) | null>(null)
  activeRef.current = active
  const onArgsChangeRef = useRef(onArgsChange)
  onArgsChangeRef.current = onArgsChange
  useEffect(() => onArgsChangeRef.current?.(args), [args])

  const rows = useMemo(() => parameterRows(spec.params, args.length), [spec, args.length])
  const call = buildFunctionCall(spec.name, args)
  const complete = requiredFilled(rows, args)
  // a call that still misses a required argument would only show #N/A
  const expressions = [
    ...new Set([...args.filter((arg) => arg.trim() !== ''), ...(complete ? [call] : [])]),
  ]
  const expressionsKey = expressions.join('\u0000')

  useEffect(() => {
    if (expressionsKey === '') return
    const expressions = expressionsKey.split('\u0000')
    const timer = setTimeout(() => {
      void host.evaluate(target, expressions).then(
        (values: PreviewValue[]) => {
          setPreviews((previous) => {
            const next = new Map(previous)
            expressions.forEach((expr, index) => next.set(expr, formatPreviewValue(values[index])))
            return next
          })
        },
        () => undefined,
      )
    }, PREVIEW_DEBOUNCE_MS)
    return () => clearTimeout(timer)
  }, [expressionsKey, host, target])

  const insertAtActive = (ref: string): void => {
    const index = activeRef.current
    setArgs((previous) => {
      const next = [...previous]
      while (next.length <= index) next.push('')
      next[index] = ref
      return next
    })
    inputRefs.current[index]?.focus()
  }

  useEffect(
    () =>
      host.observeRangePick(target, (ref) => {
        insertAtActive(ref)
      }),
    [host, target],
  )

  // the links list is read once per dialog open; a stale list only means a
  // book opened mid-edit shows up on the next open
  useEffect(() => {
    let disposed = false
    void host.listExternalPickTargets().then(
      (targets) => {
        if (!disposed) setPickTargets(targets)
      },
      () => undefined,
    )
    return () => {
      disposed = true
    }
  }, [host])

  useEffect(
    () => () => {
      disposePickRef.current?.()
      disposePickRef.current = null
    },
    [],
  )

  const armExternalPick = (target: ExternalPickTarget): void => {
    disposePickRef.current?.()
    setPickingName(target.name)
    disposePickRef.current = host.pickExternalRange(target, (ref) => {
      disposePickRef.current?.()
      disposePickRef.current = null
      setPickingName(null)
      insertAtActive(ref)
    })
  }

  const insertTypedRange = (target: ExternalPickTarget): void => {
    const sheet = typedSheets.get(target.index) ?? target.sheetNames[0]
    const range = typedRange.trim()
    if (!sheet || range === '') return
    insertAtActive(formatExternalRef(target.index, sheet, range))
  }

  const setArg = (index: number, value: string): void => {
    setArgs((previous) => {
      const next = [...previous]
      while (next.length <= index) next.push('')
      next[index] = value
      return next
    })
  }

  const argPreview = (index: number): string => {
    const expr = (args[index] ?? '').trim()
    return expr === '' ? '' : (previews.get(expr) ?? '')
  }
  const result = complete ? (previews.get(call) ?? '') : ''
  const activeRow = rows[Math.min(active, rows.length - 1)]

  const { slot } = useErrorSlot(error === null ? null : { field: null, text: error })
  const modal = useModalDialog(onCancel)
  return (
    <div
      className={`modal dlg dialog-floating function-args-dialog${collapsed ? ' collapsed' : ''}`}
      role="dialog"
      {...modal}
      aria-label={t('dlgFnArgsTitle')}
      onKeyDown={(event) => {
        if (event.key === 'Enter' && event.target instanceof HTMLInputElement) {
          event.preventDefault()
          if (collapsed) setCollapsed(false)
          else if (complete && error === null) onOk(args)
          return
        }
        modal.onKeyDown(event)
      }}
    >
      <h2>
        {collapsed
          ? `${dialogTitle(t('dlgFnArgsTitle'))} — ${spec.name}`
          : dialogTitle(t('dlgFnArgsTitle'))}
      </h2>
      {!collapsed && <p className="fn-args-name">{spec.name}</p>}
      <div className="dlg-body">
        <div className="fn-args-rows">
          {rows.map((row) =>
            collapsed && row.index !== active ? null : (
              <div className="fn-args-row" key={row.index}>
                <label
                  className={`dlg-label${row.require ? ' required' : ''}`}
                  htmlFor={`fn-arg-${row.index}`}
                >
                  {row.name}
                </label>
                <span className="spin-field">
                  <input
                    id={`fn-arg-${row.index}`}
                    ref={(node) => {
                      inputRefs.current[row.index] = node
                    }}
                    autoFocus={row.index === 0}
                    value={args[row.index] ?? ''}
                    onChange={(event) => setArg(row.index, event.target.value)}
                    onFocus={() => setActive(row.index)}
                  />
                  <button
                    type="button"
                    className="fn-args-pick"
                    aria-label={collapsed ? t('dlgFnArgsExpand') : t('dlgFnArgsPickRange')}
                    title={collapsed ? t('dlgFnArgsExpand') : t('dlgFnArgsPickRange')}
                    onClick={() => {
                      setActive(row.index)
                      setCollapsed((value) => !value)
                      inputRefs.current[row.index]?.focus()
                    }}
                  >
                    <PickGlyph collapsed={collapsed} />
                  </button>
                </span>
                {!collapsed && (
                  <output>{argPreview(row.index) && `= ${argPreview(row.index)}`}</output>
                )}
              </div>
            ),
          )}
        </div>
        {!collapsed && pickTargets.length > 0 && (
          <section className="fn-args-external">
            <h3>{t('dlgFnArgsLinked')}</h3>
            {pickTargets.map((pickTarget) => (
              <div className="fn-args-external-row" key={pickTarget.index}>
                <span className="fn-args-book" title={pickTarget.name}>
                  {pickTarget.name}
                </span>
                {pickTarget.open ? (
                  pickingName === pickTarget.name ? (
                    <span className="fn-args-picking">{t('dlgFnArgsPicking')}</span>
                  ) : (
                    <button
                      type="button"
                      className="dlg-btn"
                      onClick={() => armExternalPick(pickTarget)}
                    >
                      {t('dlgFnArgsPick')}
                    </button>
                  )
                ) : (
                  <div className="dlg-field">
                    <Dropdown
                      ariaLabel={t('appLinksSheets')}
                      value={typedSheets.get(pickTarget.index) ?? pickTarget.sheetNames[0] ?? ''}
                      options={pickTarget.sheetNames.map((name) => ({ value: name, label: name }))}
                      onPick={(name) =>
                        setTypedSheets((previous) => new Map(previous).set(pickTarget.index, name))
                      }
                    />
                    <input
                      placeholder="A1:B2"
                      value={typedRange}
                      onChange={(event) => setTypedRange(event.target.value)}
                      onKeyDown={(event) => {
                        if (event.key === 'Enter') {
                          event.preventDefault()
                          insertTypedRange(pickTarget)
                        }
                      }}
                    />
                    <button
                      type="button"
                      className="dlg-btn"
                      onClick={() => insertTypedRange(pickTarget)}
                    >
                      {t('dlgFnArgsInsert')}
                    </button>
                  </div>
                )}
              </div>
            ))}
          </section>
        )}
      </div>
      {collapsed ? (
        <p className="dlg-note">{t('dlgFnArgsPickHint')}</p>
      ) : (
        <>
          <div className="fn-args-info">
            <p className="fn-args-call-result">{result && `= ${result}`}</p>
            <p>{spec.description}</p>
            {activeRow && (
              <p className="fn-args-detail">
                <strong>{activeRow.name}:</strong> {activeRow.detail || t('dlgFnArgsPickHint')}
              </p>
            )}
            <p className="fn-args-result">
              {t('dlgFnArgsResult')} <strong>{result}</strong>
            </p>
          </div>
          {slot('end')}
          <div className="modal-actions">
            <button type="button" onClick={onCancel}>
              {t('dlgCancel')}
            </button>
            <button
              type="button"
              className="primary"
              disabled={!complete || error !== null}
              onClick={() => onOk(args)}
            >
              {t('dlgOk')}
            </button>
          </div>
        </>
      )}
    </div>
  )
}

/// a cell picked in the grid; the open window while the card is collapsed
function PickGlyph({ collapsed }: { readonly collapsed: boolean }): React.JSX.Element {
  return (
    <svg width="14" height="14" viewBox="0 0 14 14" fill="none" stroke="currentColor" aria-hidden>
      <rect x="1.5" y="2" width="11" height="10" rx="1.5" />
      {collapsed ? (
        <path d="M1.5 5h11" />
      ) : (
        <>
          <path d="M1.5 5.5h11M1.5 8.75h11M5.25 2v10M8.75 2v10" />
          <path d="M5.25 5.5h3.5v3.25h-3.5z" fill="currentColor" />
        </>
      )}
    </svg>
  )
}
