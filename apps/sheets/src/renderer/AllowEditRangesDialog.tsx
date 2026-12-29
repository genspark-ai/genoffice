/**
 * Review > Allow Edit Ranges: manage the active sheet's <protectedRanges>
 * entries (ranges that stay editable while the sheet is protected). The
 * session edits a working copy; OK hands the full replacement set back, with
 * the entry the user was still filling in, if any (allow-edit-ranges.ts).
 */
import { useState } from 'react'

import {
  checkRangeEntry,
  nextRangeName,
  pendingRangeEntry,
  type AllowEditRange,
  type RangeEntryCheck,
  type RangeEntrySeed,
} from './allow-edit-ranges'
import { useI18n } from './i18n/locale'
import { useErrorSlot, type FieldFailure } from './error-slot'
import { onEnter, useModalDialog } from './modal-dialog'
import { PanelGlyph } from './panel-glyphs'

export type { AllowEditRange }

export function AllowEditRangesDialog({
  ranges,
  defaultRef,
  onApply,
  onClose,
}: {
  readonly ranges: readonly AllowEditRange[]
  /// Seed for the range input (the active cell), '' when unknown.
  readonly defaultRef: string
  /// Returns an error message, or null on success (async allowed: hashing).
  readonly onApply: (ranges: readonly AllowEditRange[]) => string | null | Promise<string | null>
  readonly onClose: () => void
}): React.JSX.Element {
  const { t } = useI18n()
  const [working, setWorking] = useState<readonly AllowEditRange[]>(ranges)
  /// What the inputs start from; an entry is what the user has made of them since.
  const [seed, setSeed] = useState<RangeEntrySeed>(() => ({
    name: nextRangeName(ranges),
    reference: defaultRef,
  }))
  const [name, setName] = useState(seed.name)
  const [reference, setReference] = useState(seed.reference)
  const [password, setPassword] = useState('')
  const [error, setError] = useState<FieldFailure<'name' | 'reference'> | null>(null)
  const [picked, setPicked] = useState<string | null>(null)
  const current = working.find((range) => range.name === picked)

  const refuse = (entry: Extract<RangeEntryCheck, { kind: 'error' }>): void =>
    setError({ field: entry.field, text: t(entry.text) })
  /// Puts an entry into the list and readies the inputs for the next one.
  const take = (range: AllowEditRange): readonly AllowEditRange[] => {
    const next = [...working, range]
    const title = nextRangeName(next)
    setWorking(next)
    setError(null)
    setSeed({ name: title, reference: '' })
    setName(title)
    setReference('')
    setPassword('')
    return next
  }

  // a missing title is only checked by Add, so Add stays on for it
  const addFails = !!error?.field && !(error.field === 'name' && name.trim() === '')
  const add = (): void => {
    if (addFails) return
    const entry = checkRangeEntry({ name, reference, password }, working)
    if (entry.kind === 'error') refuse(entry)
    else take(entry.range)
  }

  const [applying, setApplying] = useState(false)

  const apply = (): void => {
    // An entry still in the inputs goes in as Add would put it; one that cannot is said, and
    // nothing is applied.
    const entry = pendingRangeEntry({ name, reference, password }, seed, working)
    if (entry.kind === 'error') {
      refuse(entry)
      return
    }
    const list = entry.kind === 'add' ? take(entry.range) : working
    setApplying(true)
    void Promise.resolve(onApply(list))
      .then((failed) => {
        if (failed !== null) {
          setError({ field: null, text: failed })
          setApplying(false)
          return
        }
        onClose()
      })
      .catch(() => setApplying(false))
  }

  const { slot, invalid } = useErrorSlot(error)
  const modal = useModalDialog(onClose)
  return (
    <div className="modal-backdrop dialog-backdrop">
      <div
        className="modal dlg edit-ranges-dlg"
        role="dialog"
        {...modal}
        aria-label={t('dlgAllowEditRangesTitle')}
      >
        <h2>{t('dlgAllowEditRangesTitle')}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <p className="dlg-note">{t('dlgAllowEditRangesHint')}</p>
            {working.length > 0 && (
              <>
                <div className="dlg-table">
                  <table>
                    <thead>
                      <tr>
                        <th>{t('dlgRangeName')}</th>
                        <th>{t('dlgRangeRef')}</th>
                      </tr>
                    </thead>
                    <tbody>
                      {working.map((range) => (
                        <tr
                          key={range.name}
                          className={range === current ? 'selected' : undefined}
                          aria-current={range === current || undefined}
                          tabIndex={0}
                          onClick={() => setPicked(range.name)}
                          onKeyDown={(event) => {
                            if (event.key !== 'Enter' && event.key !== ' ') return
                            event.preventDefault()
                            setPicked(range.name)
                          }}
                        >
                          <td>
                            {range.name}
                            {range.locked === true && (
                              <span className="edit-ranges-lock" aria-hidden="true">
                                <PanelGlyph name="lock" />
                              </span>
                            )}
                          </td>
                          <td>{range.sqref}</td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
                <button
                  type="button"
                  className="dlg-btn edit-ranges-delete"
                  disabled={current === undefined || current.locked === true}
                  title={current?.locked === true ? t('dlgRangeLocked') : undefined}
                  onClick={() => {
                    setWorking(working.filter((entry) => entry !== current))
                    setPicked(null)
                    setError(null)
                  }}
                >
                  {t('dlgRangeDelete')}
                </button>
              </>
            )}
            <div className="dlg-grid dlg-one">
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgRangeName')}</span>
                <input
                  value={name}
                  {...invalid('name')}
                  onChange={(event) => {
                    setName(event.target.value)
                    setError(null)
                  }}
                />
              </label>
              {slot('name')}
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgRangeRef')}</span>
                <input
                  autoFocus
                  placeholder="A1:B4"
                  value={reference}
                  {...invalid('reference')}
                  onChange={(event) => {
                    setReference(event.target.value)
                    setError(null)
                  }}
                  onKeyDown={onEnter(add)}
                />
              </label>
              {slot('reference')}
              <label className="dlg-field">
                <span className="dlg-label">{t('dlgRangePassword')}</span>
                <input
                  type="password"
                  value={password}
                  onChange={(event) => {
                    setPassword(event.target.value)
                    setError(null)
                  }}
                  onKeyDown={onEnter(add)}
                />
              </label>
              <div className="dlg-beside">
                <button type="button" className="dlg-btn" disabled={addFails} onClick={add}>
                  {t('dlgRangeAdd')}
                </button>
              </div>
              {slot('end')}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button type="button" className="primary" disabled={applying} onClick={apply}>
            {t('dlgOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
