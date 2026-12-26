import { useState } from 'react'
import { DATE_TIME_PICTURES } from '../editor/date-picture'
import {
  NUMBER_FORMAT_SWITCHES,
  NUMERIC_PICTURES,
  TEXT_FORMAT_SWITCHES,
  addSwitch,
  dateSwitch,
  fieldNameOf,
  fieldResultKind,
  formatFieldNumber,
  formatFieldText,
  formatSwitch,
  numericSwitch,
} from '../editor/field-switches'
import { useI18n } from '../i18n/locale'
import { fieldLabel } from '@genoffice/ui'
import { isSubmitEnter, useModalKeys } from './modal-keys'

interface SwitchChoice {
  value: string
  label: string
}

/**
 * Word's Field Options: the switches that shape this field's result, picked
 * from lists and added to the code. Only fields whose result is worked out
 * here get one (the caller keeps Options… greyed for the rest).
 */
function FieldOptionsDialog({
  code,
  onSubmit,
  onClose,
}: {
  code: string
  onSubmit: (code: string) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const keys = useModalKeys(onClose)
  const [history, setHistory] = useState<string[]>([code])
  const [picked, setPicked] = useState('')
  const [tab, setTab] = useState(0)
  const current = history[history.length - 1]
  const kind = fieldResultKind(code)
  const lists: Array<{ label: string; name: string; choices: SwitchChoice[] }> = []
  if (kind === 'number') {
    lists.push({
      label: t('appFieldOptFormatting'),
      name: 'format',
      choices: NUMBER_FORMAT_SWITCHES.map((name) => ({
        value: formatSwitch(name),
        label: `${[1, 2, 3].map((n) => formatFieldNumber(`X ${formatSwitch(name)}`, n)).join(', ')}, …`,
      })),
    })
    lists.push({
      label: t('appFieldOptNumeric'),
      name: 'numeric',
      choices: NUMERIC_PICTURES.map((p) => ({ value: numericSwitch(p), label: p })),
    })
  } else if (kind === 'date') {
    lists.push({
      label: t('appFieldOptDateTime'),
      name: 'date',
      choices: DATE_TIME_PICTURES.map((p) => ({ value: dateSwitch(p), label: p })),
    })
  } else if (kind === 'text') {
    lists.push({
      label: t('appFieldOptFormatting'),
      name: 'format',
      choices: TEXT_FORMAT_SWITCHES.map((name) => ({
        value: formatSwitch(name),
        label: formatFieldText(`X ${formatSwitch(name)}`, 'first capital'),
      })),
    })
    if (fieldNameOf(code) === 'FILENAME')
      lists.push({
        label: t('appFieldOptSwitches'),
        name: 'specific',
        choices: [{ value: '\\p', label: `\\p — ${t('appFieldOptPath')}` }],
      })
  }
  const list = lists[tab]
  const add = (value: string) => {
    if (!value) return
    const next = addSwitch(current, value)
    if (next !== current) setHistory([...history, next])
  }
  return (
    <div
      className="modal-backdrop"
      ref={keys.ref}
      onKeyDown={(e) => {
        // Escape closes this dialog only, not the Field dialog under it
        e.stopPropagation()
        keys.onKeyDown(e)
      }}
    >
      <div className="modal dlg ins ins-one tco-dialog field-dialog field-options-dialog">
        <h2>{t('appFieldOptionsTitle')}</h2>
        {/* as in Word each list has its tab; a field with one list needs none */}
        {lists.length > 1 && (
          <div className="dlg-tabs" role="tablist">
            {lists.map((entry, i) => (
              <button
                key={entry.name}
                type="button"
                role="tab"
                aria-selected={tab === i}
                className={tab === i ? 'active' : ''}
                onClick={() => {
                  setTab(i)
                  // Add takes what is picked in the list on screen
                  setPicked('')
                }}
              >
                {fieldLabel(entry.label)}
              </button>
            ))}
          </div>
        )}
        <div className="dlg-body">
          <div className="dlg-panel">
            {list && (
              <label key={list.name} className="field-options-list">
                {lists.length === 1 && <span className="dlg-label">{fieldLabel(list.label)}</span>}
                <select
                  aria-label={fieldLabel(list.label)}
                  className="ins-listbox"
                  size={Math.min(8, Math.max(2, list.choices.length))}
                  name={list.name}
                  value={list.choices.some((c) => c.value === picked) ? picked : ''}
                  onChange={(e) => setPicked(e.target.value)}
                  onDoubleClick={(e) => add(e.currentTarget.value)}
                >
                  {list.choices.map((c) => (
                    <option key={c.value} value={c.value}>
                      {c.label}
                    </option>
                  ))}
                </select>
              </label>
            )}
            <div className="field-options-buttons">
              <button
                className="btn-ghost dlg-options"
                name="add"
                disabled={!picked}
                onClick={() => add(picked)}
              >
                {t('appFieldOptAdd')}
              </button>
              <button
                className="btn-ghost dlg-options"
                name="undo"
                disabled={history.length < 2}
                onClick={() => setHistory(history.slice(0, -1))}
              >
                {t('appFieldOptUndo')}
              </button>
            </div>
            <label className="dlg-field">
              <span className="dlg-label ins-above">{t('appFieldCode')}</span>
              <input name="optionsCode" value={current} readOnly spellCheck={false} />
            </label>
          </div>
        </div>
        <div className="modal-actions">
          <span />
          <div className="tco-actions-right">
            <button className="btn-ghost" onClick={onClose}>
              {t('ribbonCancel')}
            </button>
            <button
              className="btn-primary"
              onClick={() => {
                onSubmit(current)
                onClose()
              }}
            >
              {t('ribbonOk')}
            </button>
          </div>
        </div>
      </div>
    </div>
  )
}

const MERGEFORMAT = /\s*\\\*\s*MERGEFORMAT\b/gi
const preserves = (code: string): boolean => code.search(MERGEFORMAT) >= 0

/** Edit Field…: Word's Field dialog reduced to the instruction string (the result is recomputed on OK) */
export function FieldDialog({
  instr,
  pageIsLive,
  onSubmit,
  onClose,
}: {
  instr: string
  /** a header or footer shows PAGE live, numbered by the section's page number format */
  pageIsLive?: boolean
  onSubmit: (instr: string) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const modalKeys = useModalKeys(onClose)
  const [code, setCode] = useState(instr)
  // Word's switch that keeps the result's formatting when the field updates; on for a new field
  const [preserve, setPreserve] = useState(instr.trim() ? preserves(instr) : true)
  const [options, setOptions] = useState(false)
  const hasOptions = fieldResultKind(code) !== null && !(pageIsLive && fieldNameOf(code) === 'PAGE')
  const submit = () => {
    const typed = code.trim()
    if (!typed) return
    onSubmit(preserve && !preserves(typed) ? `${typed} \\* MERGEFORMAT` : typed)
    onClose()
  }
  return (
    <div className="modal-backdrop" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div className="modal dlg ins ins-one tco-dialog field-dialog">
        <h2>{t('appFieldDialogTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <label className="dlg-field">
              <span className="dlg-label">{t('appFieldCode')}</span>
              <input
                autoFocus
                value={code}
                spellCheck={false}
                onChange={(e) => {
                  setCode(e.target.value)
                  if (preserves(e.target.value)) setPreserve(true)
                }}
                onKeyDown={(e) => isSubmitEnter(e) && submit()}
              />
            </label>
            <label className="tco-check dlg-check">
              <input
                type="checkbox"
                name="preserve"
                checked={preserve}
                onChange={(e) => {
                  setPreserve(e.target.checked)
                  if (!e.target.checked) setCode(code.replace(MERGEFORMAT, ''))
                }}
              />
              {t('appFieldPreserveFormat')}
            </label>
          </div>
        </div>
        <div className="modal-actions">
          <button
            className="btn-ghost"
            name="options"
            disabled={!hasOptions}
            onClick={() => setOptions(true)}
          >
            {t('ribbonHlcOptions')}
          </button>
          <div className="tco-actions-right">
            <button className="btn-ghost" onClick={onClose}>
              {t('ribbonCancel')}
            </button>
            <button className="btn-primary" disabled={!code.trim()} onClick={submit}>
              {t('ribbonOk')}
            </button>
          </div>
        </div>
      </div>
      {options && (
        <FieldOptionsDialog
          code={code.trim()}
          onClose={() => setOptions(false)}
          onSubmit={(next) => {
            setCode(next)
            if (preserves(next)) setPreserve(true)
          }}
        />
      )}
    </div>
  )
}
