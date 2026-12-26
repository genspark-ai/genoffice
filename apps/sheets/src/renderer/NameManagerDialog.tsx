import { useRef, useState } from 'react'
import { Dropdown } from '@genoffice/ui'
import { useI18n } from './i18n/locale'
import { useErrorSlot, useInputError, type FieldFailure } from './error-slot'
import { useModalDialog } from './modal-dialog'

/// The Name Manager dialog, minimal: list, add, edit (name / refers-to), and
/// delete. Scope is chosen at creation and cannot be changed afterwards.

export interface DefinedNameRow {
  readonly name: string
  readonly ref: string
  /// null = workbook scope.
  readonly scopeSheetId: string | null
  readonly scopeLabel: string
}

export type DefinedNameFailure = FieldFailure<'name' | 'ref'>

export type DefinedNameAction =
  | { kind: 'add'; name: string; ref: string; sheetId: string | null }
  | {
      kind: 'update'
      originalName: string
      scopeSheetId: string | null
      name: string
      ref: string
    }
  | { kind: 'remove'; name: string; scopeSheetId: string | null }

export function NameManagerDialog({
  names,
  sheets,
  onAction,
  onClose,
}: {
  readonly names: readonly DefinedNameRow[]
  readonly sheets: readonly { id: string; name: string }[]
  /// Returns what failed, or null on success.
  readonly onAction: (action: DefinedNameAction) => DefinedNameFailure | null
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [selected, setSelected] = useState<DefinedNameRow | null>(null)
  const nameField = useRef<HTMLInputElement>(null)
  const [name, setName] = useState('')
  const [ref, setRef] = useState('')
  const [scope, setScope] = useState('')
  const [error, setError] = useInputError<DefinedNameFailure>([selected, name, ref, scope])

  const pick = (row: DefinedNameRow): void => {
    setSelected(row)
    setName(row.name)
    setRef(row.ref)
    setError(null)
  }
  const run = (action: DefinedNameAction): void => {
    const failure = onAction(action)
    setError(failure)
    if (failure === null) {
      setSelected(null)
      setName('')
      setRef('')
    }
  }

  const { slot, invalid } = useErrorSlot(error)
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg name-manager-dlg"
        role="dialog"
        {...modal}
        aria-label={t('dlgNmTitle')}
      >
        <h2>{t('dlgNmTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="name-manager-buttons">
              <button
                type="button"
                className="dlg-btn"
                onClick={() => {
                  setSelected(null)
                  setName('')
                  setRef('')
                  setError(null)
                  nameField.current?.focus()
                }}
              >
                {t('dlgNmNew')}
              </button>
              <button
                type="button"
                className="dlg-btn"
                disabled={selected === null}
                onClick={() => {
                  if (selected)
                    run({
                      kind: 'remove',
                      name: selected.name,
                      scopeSheetId: selected.scopeSheetId,
                    })
                }}
              >
                {t('dlgNmDeleteName')}
              </button>
            </div>
            <div className="dlg-table">
              <table>
                <thead>
                  <tr>
                    <th>{t('dlgNmName')}</th>
                    <th>{t('dlgNmRefersTo')}</th>
                    <th>{t('dlgNmScope')}</th>
                  </tr>
                </thead>
                <tbody>
                  {names.length === 0 && (
                    <tr className="name-manager-none">
                      <td colSpan={3}>{t('dlgNmNoNames')}</td>
                    </tr>
                  )}
                  {names.map((row) => {
                    const current =
                      selected?.name === row.name && selected.scopeSheetId === row.scopeSheetId
                    return (
                      <tr
                        key={`${row.scopeSheetId ?? ''}!${row.name}`}
                        className={current ? 'selected' : undefined}
                        aria-current={current || undefined}
                        tabIndex={0}
                        onClick={() => pick(row)}
                        onKeyDown={(event) => {
                          if (event.key !== 'Enter' && event.key !== ' ') return
                          event.preventDefault()
                          pick(row)
                        }}
                      >
                        <td>{row.name}</td>
                        <td>{row.ref}</td>
                        <td>{row.scopeLabel}</td>
                      </tr>
                    )
                  })}
                </tbody>
              </table>
            </div>
            <div className="dlg-grid dlg-one">
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgNmName')}</span>
                <input
                  ref={nameField}
                  autoFocus
                  value={name}
                  {...invalid('name')}
                  onChange={(e) => setName(e.target.value)}
                  placeholder="MyRange"
                />
              </label>
              {slot('name')}
              {selected === null && (
                <label className="dlg-field">
                  <span className="dlg-label">{t('dlgNmScope')}</span>
                  <Dropdown
                    ariaLabel={t('dlgNmScope')}
                    value={scope}
                    options={[
                      { value: '', label: t('dlgNmWorkbook') },
                      ...sheets.map((sheet) => ({ value: sheet.id, label: sheet.name })),
                    ]}
                    onPick={setScope}
                  />
                </label>
              )}
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgNmRefersTo')}</span>
                <input
                  value={ref}
                  {...invalid('ref')}
                  onChange={(e) => setRef(e.target.value)}
                  placeholder="=Sheet1!$A$1:$B$9"
                />
              </label>
              {slot('ref')}
            </div>
            <button
              type="button"
              className="dlg-btn name-manager-add"
              disabled={name.trim() === '' || ref.trim() === '' || error !== null}
              onClick={() =>
                run(
                  selected === null
                    ? { kind: 'add', name: name.trim(), ref: ref.trim(), sheetId: scope || null }
                    : {
                        kind: 'update',
                        originalName: selected.name,
                        scopeSheetId: selected.scopeSheetId,
                        name: name.trim(),
                        ref: ref.trim(),
                      },
                )
              }
            >
              {selected === null ? t('dlgNmAdd') : t('dlgNmUpdate')}
            </button>
            {slot('end')}
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('dlgClose')}
          </button>
        </div>
      </div>
    </div>
  )
}
