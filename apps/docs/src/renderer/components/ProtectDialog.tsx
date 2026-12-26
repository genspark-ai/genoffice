/**
 * Word-style "Protect Document" dialog (Review > Protect), modeled on Word for
 * Mac's Password Protect sheet. One dialog covers all protection features:
 *
 * - Security: password to open (ECMA-376 whole-file encryption) and password
 *   to modify (settings.xml w:writeProtection, honor-system).
 * - Protection: editing restriction (w:documentProtection) with the four Word
 *   modes (tracked changes / comments / read only / forms) + optional password.
 * - Privacy: remove known author and organization metadata on save.
 *
 * The dialog only computes a diff (ProtectDialogResult); applying it (IPC for
 * the open password, dirty-state for the rest) is the caller's job.
 */
import { fieldLabel } from '@genoffice/ui'
import { useState } from 'react'
import {
  hashProtectionPassword,
  verifyProtectionPassword,
  type DocProtection,
  type WriteProtection,
} from '@genoffice/docx-engine'
import { useI18n } from '../i18n/locale'
import { PasswordInput } from './PasswordInput'
import { isSubmitEnter, useModalKeys } from './modal-keys'

/** every field: undefined = unchanged; null = remove; value = set */
export interface ProtectDialogResult {
  openPassword?: string | null
  writeProtection?: WriteProtection | null
  protection?: DocProtection | null
  removePersonalInfo?: boolean
  /** per section: protected under forms protection (w:formProt); present when it changed */
  sectionsProtected?: boolean[]
}

export const PROTECTION_MODES = ['trackedChanges', 'comments', 'readOnly', 'forms'] as const
export type ProtectionMode = (typeof PROTECTION_MODES)[number]

const MODE_LABEL_KEYS = {
  trackedChanges: 'appProtectModeTracked',
  comments: 'appProtectModeComments',
  readOnly: 'appProtectModeReadOnly',
  forms: 'appProtectModeForms',
} as const

/**
 * Existing passwords are only known as hashes, so the fields are prefilled
 * with an untypable sentinel that renders as dots: submitting it unchanged
 * keeps the password, clearing the field removes it.
 */
const KEEP = '\u0001'.repeat(8)

type Pair = 'open' | 'modify'

/** the matching beginning of a password, or the untouched stand-in, is not wrong yet */
const unfinished = (pwd: string, confirm: string) => confirm === KEEP || pwd.startsWith(confirm)

/**
 * The message right under its field. Its text is always laid out unseen, so its room is
 * kept and the dialog keeps its size when the message comes or goes.
 */
function ProtectError({ id, text, shown }: { id: string; text: string; shown: boolean }) {
  return (
    <div className="protect-error" id={id}>
      <p aria-hidden="true">{text}</p>
      {shown && <p role="alert">{text}</p>}
    </div>
  )
}

export function ProtectDialog({
  encrypted,
  writeProtection,
  protection,
  sectionsProtected = [],
  removePersonalInfo,
  onCancel,
  onApply,
}: {
  /** an open password is desired for the next save */
  encrypted: boolean
  writeProtection: WriteProtection | null
  protection: DocProtection | null
  /** per section: protected when the document is protected for forms */
  sectionsProtected?: boolean[]
  removePersonalInfo: boolean
  onCancel: () => void
  onApply: (result: ProtectDialogResult) => void
}) {
  const { t } = useI18n()
  const hadModifyPwd = !!writeProtection?.hash
  const wasEnforced = !!protection?.enforced
  /** changing/removing an enforced password-protected restriction needs the password */
  const locked = wasEnforced && !!protection?.hash

  const [openPwd, setOpenPwd] = useState(encrypted ? KEEP : '')
  const [openPwd2, setOpenPwd2] = useState(encrypted ? KEEP : '')
  const [modifyPwd, setModifyPwd] = useState(hadModifyPwd ? KEEP : '')
  const [modifyPwd2, setModifyPwd2] = useState(hadModifyPwd ? KEEP : '')
  const [protectOn, setProtectOn] = useState(wasEnforced)
  const [mode, setMode] = useState<ProtectionMode>(
    PROTECTION_MODES.includes(protection?.edit as ProtectionMode)
      ? (protection?.edit as ProtectionMode)
      : 'trackedChanges',
  )
  const [protectPwd, setProtectPwd] = useState(locked ? KEEP : '')
  const [unlockPwd, setUnlockPwd] = useState('')
  const [removePersonal, setRemovePersonal] = useState(removePersonalInfo)
  const [sectionChecks, setSectionChecks] = useState(sectionsProtected)
  const [showSections, setShowSections] = useState(false)
  const sectionsChanged = sectionChecks.some((on, i) => on !== sectionsProtected[i])
  const [wrongUnlock, setWrongUnlock] = useState(false)
  /** the pair being typed in */
  const [typing, setTyping] = useState<Pair | null>(null)
  const [busy, setBusy] = useState(false)

  // which sections a forms protection covers is part of the restriction: it takes the password too
  const protectionChanged =
    protectOn !== wasEnforced ||
    (protectOn &&
      (mode !== protection?.edit ||
        protectPwd !== (locked ? KEEP : '') ||
        (mode === 'forms' && sectionsChanged)))

  const openDiffers = openPwd !== openPwd2
  const modifyDiffers = modifyPwd !== modifyPwd2
  const openWrong = openDiffers && !(typing === 'open' && unfinished(openPwd, openPwd2))
  const modifyWrong = modifyDiffers && !(typing === 'modify' && unfinished(modifyPwd, modifyPwd2))

  const submit = async () => {
    if (busy) return
    if (openDiffers || modifyDiffers) {
      // Enter ends the typing: what still differs is wrong now
      setTyping(null)
      return
    }
    setBusy(true)
    try {
      const result: ProtectDialogResult = {}

      if (openPwd !== (encrypted ? KEEP : '')) {
        result.openPassword = openPwd === '' ? null : openPwd
      }

      if (modifyPwd !== (hadModifyPwd ? KEEP : '')) {
        const recommended = writeProtection?.recommended ? { recommended: true } : {}
        result.writeProtection =
          modifyPwd === ''
            ? writeProtection?.recommended
              ? { recommended: true }
              : null
            : { ...recommended, ...(await hashProtectionPassword(modifyPwd)) }
      }

      if (protectionChanged) {
        if (locked && !(await verifyProtectionPassword(unlockPwd, protection!))) {
          setWrongUnlock(true)
          return
        }
        if (!protectOn) {
          result.protection = null
        } else {
          const creds =
            protectPwd === KEEP && protection?.hash
              ? {
                  hash: protection.hash,
                  salt: protection.salt,
                  spinCount: protection.spinCount,
                  algorithmSid: protection.algorithmSid,
                }
              : protectPwd && protectPwd !== KEEP
                ? await hashProtectionPassword(protectPwd)
                : {}
          result.protection = { edit: mode, enforced: true, ...creds }
        }
      }

      if (removePersonal !== removePersonalInfo) {
        result.removePersonalInfo = removePersonal
      }
      // a forms protection that starts now covers every section left checked, whatever the file said
      const formsStarts =
        protectOn && mode === 'forms' && !(wasEnforced && protection?.edit === 'forms')
      if (
        sectionChecks.length > 0 &&
        (formsStarts || (protectOn && mode === 'forms' && sectionsChanged))
      ) {
        result.sectionsProtected = sectionChecks
      }

      onApply(result)
    } finally {
      setBusy(false)
    }
  }

  const onEnter = (e: React.KeyboardEvent) => {
    if (isSubmitEnter(e)) void submit()
  }
  const clearError = () => setWrongUnlock(false)
  // OK is already hashing the password and will apply: too late to cancel
  const keys = useModalKeys(() => {
    if (!busy) onCancel()
  })
  const typingIn = (pair: Pair) => ({
    onFocus: () => setTyping(pair),
    onBlur: () => setTyping(null),
  })

  return (
    <div className="modal-backdrop" ref={keys.ref} onKeyDown={keys.onKeyDown}>
      <div
        className="modal dlg review-dlg protect-dialog gs-form"
        role="dialog"
        aria-label={t('appProtectTitle')}
        // a press beside the fields, the disabled OK too, ends the typing though the focus stays
        onPointerDown={(e) => {
          if (!(e.target as Element).closest('.fld')) setTyping(null)
        }}
      >
        <h2>{t('appProtectTitle')}</h2>
        <div className="dlg-body">
          <p className="modal-desc">{t('appProtectDesc')}</p>
          <div className="dlg-panel review-single">
            <section className="dlg-group">
              <h3 className="protect-section-title">{t('appProtectSecurity')}</h3>
              <div className="fld-row dlg-grid">
                <label className="fld dlg-field" {...typingIn('open')}>
                  <span className="dlg-label">
                    {t('appProtectOpenPwd')} <span className="fld-opt">{t('appOptional')}</span>
                  </span>
                  <PasswordInput
                    autoFocus
                    maxLength={255}
                    value={openPwd}
                    hideReveal={openPwd === KEEP}
                    onChange={(v) => {
                      setOpenPwd(v)
                      setTyping('open')
                      clearError()
                    }}
                    onKeyDown={onEnter}
                  />
                </label>
                <label className="fld dlg-field" {...typingIn('open')}>
                  <span className="dlg-label">{t('appEncConfirmLabel')}</span>
                  <PasswordInput
                    maxLength={255}
                    value={openPwd2}
                    invalid={openWrong}
                    describedBy="protect-open-error"
                    hideReveal={openPwd2 === KEEP}
                    onChange={(v) => {
                      setOpenPwd2(v)
                      setTyping('open')
                      clearError()
                    }}
                    onKeyDown={onEnter}
                  />
                </label>
                <ProtectError
                  id="protect-open-error"
                  text={t('appEncMismatch')}
                  shown={openWrong}
                />
                <label className="fld dlg-field" {...typingIn('modify')}>
                  <span className="dlg-label">
                    {t('appProtectModifyPwd')} <span className="fld-opt">{t('appOptional')}</span>
                  </span>
                  <PasswordInput
                    maxLength={255}
                    value={modifyPwd}
                    hideReveal={modifyPwd === KEEP}
                    onChange={(v) => {
                      setModifyPwd(v)
                      setTyping('modify')
                      clearError()
                    }}
                    onKeyDown={onEnter}
                  />
                </label>
                <label className="fld dlg-field" {...typingIn('modify')}>
                  <span className="dlg-label">{t('appEncConfirmLabel')}</span>
                  <PasswordInput
                    maxLength={255}
                    value={modifyPwd2}
                    invalid={modifyWrong}
                    describedBy="protect-modify-error"
                    hideReveal={modifyPwd2 === KEEP}
                    onChange={(v) => {
                      setModifyPwd2(v)
                      setTyping('modify')
                      clearError()
                    }}
                    onKeyDown={onEnter}
                  />
                </label>
                <ProtectError
                  id="protect-modify-error"
                  text={t('appEncMismatch')}
                  shown={modifyWrong}
                />
              </div>
              {(encrypted || hadModifyPwd) && (
                <p className="fld-hint protect-error-room">{t('appProtectPwdKeepHint')}</p>
              )}
            </section>
            <section className="dlg-group">
              <h3 className="protect-section-title">{t('appProtectSectionTitle')}</h3>
              <label className="protect-check">
                <input
                  type="checkbox"
                  checked={protectOn}
                  onChange={(e) => {
                    setProtectOn(e.target.checked)
                    clearError()
                  }}
                />
                <span className="ctl" aria-hidden="true" />
                {t('appProtectFor')}
              </label>
              <div className="protect-modes">
                {PROTECTION_MODES.map((m) => (
                  <div key={m} className="protect-mode">
                    <label className="protect-check">
                      <input
                        type="radio"
                        name="protect-mode"
                        disabled={!protectOn}
                        checked={mode === m}
                        onChange={() => {
                          setMode(m)
                          clearError()
                        }}
                      />
                      <span className="ctl" aria-hidden="true" />
                      {t(MODE_LABEL_KEYS[m])}
                    </label>
                    {m === 'forms' && (
                      <button
                        type="button"
                        className="dlg-options protect-sections"
                        disabled={!protectOn || mode !== 'forms' || sectionChecks.length === 0}
                        onClick={() => setShowSections(true)}
                      >
                        {t('appProtectSections')}
                      </button>
                    )}
                  </div>
                ))}
              </div>
              <div className="dlg-grid">
                <label className="fld dlg-field">
                  <span className="dlg-label">
                    {t('appProtectPwdOptional')}{' '}
                    <span className="fld-opt">{t('appOptionalBlank')}</span>
                  </span>
                  <PasswordInput
                    maxLength={255}
                    disabled={!protectOn}
                    value={protectOn ? protectPwd : ''}
                    hideReveal={protectPwd === KEEP}
                    onChange={(v) => {
                      setProtectPwd(v)
                      clearError()
                    }}
                    onKeyDown={onEnter}
                  />
                </label>
                {locked && protectionChanged && (
                  <>
                    <label className="fld dlg-field">
                      <span className="dlg-label">{t('appProtectUnlockPwd')}</span>
                      <PasswordInput
                        value={unlockPwd}
                        invalid={wrongUnlock}
                        describedBy="protect-unlock-error"
                        onChange={(v) => {
                          setUnlockPwd(v)
                          clearError()
                        }}
                        onKeyDown={onEnter}
                      />
                    </label>
                    <ProtectError
                      id="protect-unlock-error"
                      text={t('appWrongPassword')}
                      shown={wrongUnlock}
                    />
                  </>
                )}
              </div>
            </section>
            <section className="dlg-group">
              <h3 className="protect-section-title">{t('appProtectPrivacy')}</h3>
              <label className="protect-check">
                <input
                  type="checkbox"
                  checked={removePersonal}
                  onChange={(e) => setRemovePersonal(e.target.checked)}
                />
                <span className="ctl" aria-hidden="true" />
                {t('appProtectRemovePersonal')}
              </label>
            </section>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onCancel}>{t('appCancel')}</button>
          <button
            className="btn-primary"
            disabled={busy || openDiffers || modifyDiffers}
            onClick={() => void submit()}
          >
            {t('appOk')}
          </button>
        </div>
      </div>
      {showSections && (
        <SectionProtectionDialog
          checks={sectionChecks}
          onCancel={() => setShowSections(false)}
          onOk={(next) => {
            setSectionChecks(next)
            setShowSections(false)
            clearError()
          }}
        />
      )}
    </div>
  )
}

/** Word's Section Protection: the sections a forms protection covers */
function SectionProtectionDialog({
  checks,
  onCancel,
  onOk,
}: {
  checks: boolean[]
  onCancel: () => void
  onOk: (checks: boolean[]) => void
}) {
  const { t } = useI18n()
  const keys = useModalKeys(onCancel)
  const [draft, setDraft] = useState(checks)
  return (
    <div
      className="modal-backdrop"
      ref={keys.ref}
      onKeyDown={(e) => {
        e.stopPropagation()
        keys.onKeyDown(e)
      }}
    >
      <div
        className="modal dlg review-dlg protect-dialog protect-sections-dialog gs-form"
        role="dialog"
        aria-label={t('appProtectSectionsTitle')}
      >
        <h2>{t('appProtectSectionsTitle')}</h2>
        <div className="dlg-body">
          <p className="modal-desc">{fieldLabel(t('appProtectSectionsLabel'))}</p>
          <div className="protect-sections-list">
            {draft.map((on, i) => (
              <label key={i} className="protect-check">
                <input
                  type="checkbox"
                  checked={on}
                  autoFocus={i === 0}
                  onChange={(e) => setDraft(draft.map((v, k) => (k === i ? e.target.checked : v)))}
                />
                <span className="ctl" aria-hidden="true" />
                {t('appProtectSectionN', { n: i + 1 })}
              </label>
            ))}
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onCancel}>{t('appCancel')}</button>
          <button className="btn-primary" onClick={() => onOk(draft)}>
            {t('appOk')}
          </button>
        </div>
      </div>
    </div>
  )
}
