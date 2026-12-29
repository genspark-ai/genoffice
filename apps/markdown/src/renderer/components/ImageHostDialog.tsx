import React, { Fragment, useEffect, useId, useRef, useState } from 'react'
import { Dropdown, fieldLabel, useModalKeys } from '@genoffice/ui'
import type {
  ImageHostConfig,
  ImageHostKeyStorage,
  ImageHostKind,
  ImageHostState,
} from '../../shared/ipc'
import {
  imageHostProblems,
  type ImageHostField,
  type ImageHostProblem,
} from '../../shared/image-host-rules'
import { t, type StringKey } from '../i18n/locale'
import { setImageHostReady } from '../imageHostCache'

const FIELD_LABEL: Record<ImageHostField, StringKey> = {
  token: 'imageHostToken',
  endpoint: 'imageHostEndpoint',
  region: 'imageHostRegion',
  bucket: 'imageHostBucket',
  accessKeyId: 'imageHostAccessKeyId',
  secretAccessKey: 'imageHostSecretKey',
  prefix: 'imageHostPrefix',
  publicBase: 'imageHostPublicBase',
  owner: 'imageHostOwner',
  repo: 'imageHostRepo',
  branch: 'imageHostBranch',
  dir: 'imageHostDir',
  urlPrefix: 'imageHostUrlPrefix',
}

const REASON: Record<ImageHostProblem['reason'], StringKey> = {
  required: 'imageHostRequired',
  https: 'imageHostNeedsHttps',
  address: 'addressInvalid',
}

const SECRET: ReadonlySet<ImageHostField> = new Set(['secretAccessKey', 'token'])

/** what the dialog says about the stored key when it is not simply encrypted */
const STORAGE_NOTICE: Partial<Record<ImageHostKeyStorage, StringKey>> = {
  unencrypted: 'imageHostKeyUnencrypted',
  unreadable: 'imageHostKeyUnreadable',
}

const NOTHING_SAVED: ImageHostState = { config: null, usable: false, storage: 'none' }

/**
 * Configure the bring-your-own image host for pasted/dropped pictures
 * (genoffice#388): pick a kind, fill its credentials, and pastes upload there
 * first with the local assets/ copy as the fallback. The key is kept in the
 * user's own settings file, encrypted by the operating system; where that is
 * not possible the dialog says so rather than store it in the clear.
 */
export function ImageHostDialog(props: {
  onClose: () => void
  onSaved: (config: ImageHostConfig | null) => void
}): React.JSX.Element | null {
  /** undefined while the saved settings load */
  const [saved, setSaved] = useState<ImageHostState>()

  useEffect(() => {
    let alive = true
    void window.markdownApi
      .getImageHost()
      .catch(() => null)
      .then((state) => {
        if (alive) setSaved(state ?? NOTHING_SAVED)
      })
    return () => {
      alive = false
    }
  }, [])

  return saved === undefined ? null : (
    <ImageHostForm {...props} initial={saved.config} storage={saved.storage} />
  )
}

function ImageHostForm({
  initial,
  storage,
  onClose,
  onSaved,
}: {
  initial: ImageHostConfig | null
  storage: ImageHostKeyStorage
  onClose: () => void
  onSaved: (config: ImageHostConfig | null) => void
}): React.JSX.Element {
  const [kind, setKind] = useState<ImageHostKind>(initial?.kind ?? 's3')
  /** kept per service: a token typed for one must not reach another */
  const [fields, setFields] = useState<Partial<Record<ImageHostKind, Partial<ImageHostConfig>>>>(
    () => (initial ? { [initial.kind]: initial } : {}),
  )
  const [saving, setSaving] = useState(false)
  const [saveFailed, setSaveFailed] = useState(false)
  /** the last save was refused because this computer cannot encrypt the key */
  const [keyNotSaved, setKeyNotSaved] = useState(false)
  /** fields the user has left: only these are told what is wrong */
  const [left, setLeft] = useState<ReadonlySet<ImageHostField>>(new Set())
  const inputs = useRef<Partial<Record<ImageHostField, HTMLInputElement | null>>>({})
  const [focused, setFocused] = useState<ImageHostField>()
  /** counts the refused saves: each one brings its message into view */
  const [refused, setRefused] = useState(0)
  const errorId = useId()
  const errorRef = useRef<HTMLParagraphElement>(null)
  const noticeId = useId()
  /** set only while the notice tells why a save was refused */
  const noticeRef = useRef<HTMLParagraphElement>(null)
  useEffect(() => {
    if (refused) (noticeRef.current ?? errorRef.current)?.scrollIntoView?.({ block: 'nearest' })
  }, [refused])
  const modalKeys = useModalKeys(onClose, { restoreFocus: true })

  const field = (key: ImageHostField): string => fields[kind]?.[key] ?? ''
  const setField = (key: ImageHostField) => (e: React.ChangeEvent<HTMLInputElement>) =>
    setFields((prev) => ({ ...prev, [kind]: { ...prev[kind], [key]: e.target.value } }))

  /** build the config from the form; '' empties stay undefined so validation sees them */
  const buildConfig = (): ImageHostConfig => {
    const value = (key: ImageHostField) => field(key).trim()
    if (kind === 's3')
      return {
        kind,
        endpoint: value('endpoint') || undefined,
        region: value('region') || undefined,
        bucket: value('bucket') || undefined,
        accessKeyId: value('accessKeyId') || undefined,
        secretAccessKey: value('secretAccessKey') || undefined,
        prefix: value('prefix') || undefined,
        publicBase: value('publicBase') || undefined,
      }
    if (kind === 'smms') return { kind, token: value('token') || undefined }
    return {
      kind,
      token: value('token') || undefined,
      owner: value('owner') || undefined,
      repo: value('repo') || undefined,
      branch: value('branch') || undefined,
      dir: value('dir') || undefined,
      urlPrefix: value('urlPrefix') || undefined,
    }
  }

  const problems = imageHostProblems(buildConfig())
  const shown = problems.filter((problem) => left.has(problem.field))
  const reasonText = ({ field: key, reason }: ImageHostProblem): string =>
    t(REASON[reason], { field: fieldLabel(t(FIELD_LABEL[key])) })
  // one message at a time: the field in hand comes first
  const told = shown.find((problem) => problem.field === focused) ?? shown[0]
  const message = (text: string) => (
    <p className="fld-error" id={errorId} ref={errorRef} role="alert">
      {text}
    </p>
  )

  // About the key rather than a field, and a sentence long: it stands under the
  // dialog's note, at the dialog's width. A refused save is the news of the moment.
  const notice = keyNotSaved ? 'imageHostKeyNotSaved' : STORAGE_NOTICE[storage]

  const save = async (): Promise<void> => {
    if (saving) return
    setSaveFailed(false)
    if (problems[0]) {
      // a wrong field is the news now
      setKeyNotSaved(false)
      setLeft(new Set(problems.map((problem) => problem.field)))
      inputs.current[problems[0].field]?.focus()
      setRefused((n) => n + 1)
      return
    }
    setSaving(true)
    try {
      const config = buildConfig()
      const result = await window.markdownApi.setImageHost(config)
      if (!result.ok) {
        // Nothing was stored, and the key is not kept for the session either:
        // it stays in this form only, for as long as the dialog is open.
        const cannotEncrypt = result.reason === 'encryption-unavailable'
        setKeyNotSaved(cannotEncrypt)
        setSaveFailed(!cannotEncrypt)
        setRefused((n) => n + 1)
        return
      }
      setImageHostReady(result.usable)
      onSaved(config)
      onClose()
    } catch {
      // the settings file could not be written
      setKeyNotSaved(false)
      setSaveFailed(true)
      setRefused((n) => n + 1)
    } finally {
      setSaving(false)
    }
  }

  const textRow = (key: ImageHostField, opts?: { placeholder?: string }) => {
    const wrong = shown.some((problem) => problem.field === key)
    return (
      <Fragment key={key}>
        <label className="dlg-field">
          <span className="dlg-label">{fieldLabel(t(FIELD_LABEL[key]))}</span>
          <input
            ref={(el) => {
              inputs.current[key] = el
            }}
            type={SECRET.has(key) ? 'password' : 'text'}
            value={field(key)}
            onChange={setField(key)}
            onFocus={() => setFocused(key)}
            onBlur={(e) => {
              // still the active element: the window lost the focus, perhaps to copy a key elsewhere
              if (document.activeElement === e.target) return
              setLeft((prev) => new Set(prev).add(key))
            }}
            aria-invalid={wrong || undefined}
            aria-describedby={told?.field === key ? errorId : undefined}
            placeholder={opts?.placeholder}
            // Chromium ignores "off" on a password field
            autoComplete={SECRET.has(key) ? 'new-password' : 'off'}
            spellCheck={false}
          />
        </label>
        {told?.field === key && message(reasonText(told))}
      </Fragment>
    )
  }

  return (
    <div className="modal-backdrop" ref={modalKeys.ref} onKeyDown={modalKeys.onKeyDown}>
      <div
        className="modal dlg image-host-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={t('imageHostTitle')}
        aria-describedby={notice ? noticeId : undefined}
        onKeyDown={(e) => {
          if (e.key !== 'Enter' || e.nativeEvent.isComposing) return
          if (!(e.target instanceof HTMLInputElement)) return
          e.preventDefault()
          void save()
        }}
      >
        <h2>{t('imageHostTitle')}</h2>
        <div className="dlg-body">
          <p className="dlg-note">{t('imageHostSub')}</p>
          {notice && (
            <p
              // a new element for each notice and each refused save: that is what gets announced
              key={keyNotSaved ? refused : notice}
              className="dlg-note image-host-notice"
              id={noticeId}
              ref={keyNotSaved ? noticeRef : undefined}
              role={keyNotSaved ? 'alert' : 'status'}
            >
              {t(notice)}
            </p>
          )}
          <div className="dlg-panel">
            <div className="dlg-grid">
              {/* the labels of every service hold the column, so switching does not resize it */}
              <div className="image-host-widest" aria-hidden="true">
                {(['imageHostKind', ...Object.values(FIELD_LABEL)] as const).map((key) => (
                  <span key={key}>{fieldLabel(t(key))}</span>
                ))}
              </div>
              <label className="dlg-field">
                <span className="dlg-label">{fieldLabel(t('imageHostKind'))}</span>
                <Dropdown<ImageHostKind>
                  value={kind}
                  ariaLabel={fieldLabel(t('imageHostKind'))}
                  options={[
                    { value: 's3', label: t('imageHostKindS3') },
                    { value: 'smms', label: 'SM.MS' },
                    { value: 'github', label: 'GitHub' },
                  ]}
                  onPick={(next) => {
                    setKind(next)
                    setLeft(new Set())
                    setSaveFailed(false)
                    setKeyNotSaved(false)
                  }}
                />
              </label>
              {kind === 's3' && (
                <>
                  {textRow('endpoint')}
                  {textRow('region', { placeholder: 'auto' })}
                  {textRow('bucket')}
                  {textRow('accessKeyId')}
                  {textRow('secretAccessKey')}
                  {textRow('prefix', { placeholder: 'notes/' })}
                  {textRow('publicBase')}
                </>
              )}
              {kind === 'smms' && textRow('token')}
              {kind === 'github' && (
                <>
                  {textRow('token')}
                  {textRow('owner')}
                  {textRow('repo')}
                  {textRow('branch', { placeholder: 'main' })}
                  {textRow('dir', { placeholder: 'images/' })}
                  {textRow('urlPrefix')}
                </>
              )}
              {/* a message's line is always there, so that showing one does not resize the dialog */}
              {!told && (saveFailed ? message(t('saveFailed')) : <p className="fld-error" />)}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" onClick={onClose}>
            {t('aiCancel')}
          </button>
          <button
            type="button"
            className="btn-primary"
            // never disabled: a press tells what is missing, and while saving the focus
            // (and Escape with it) would be lost
            aria-disabled={saving}
            onClick={() => void save()}
          >
            {t('imageHostSave')}
          </button>
        </div>
      </div>
    </div>
  )
}
