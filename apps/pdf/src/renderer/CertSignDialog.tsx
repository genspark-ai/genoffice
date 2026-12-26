import { useCallback, useEffect, useRef, useState } from 'react'
import type { ReactElement } from 'react'
import { Dropdown, NumberSpin, dialogTitle, fieldLabel } from '@genoffice/ui'
import type {
  CertificateInfo,
  SignWithCertificateResult,
  SignaturePosition,
  SystemCertificateInfo,
  SystemStoreIssue,
} from '../shared/ipc'
import type { TFunc } from './i18n/locale'
import { FieldError, describeDropdown, errorSlot } from './field-error'
import { focusWrongField, useModalDialog } from './modal-dialog'
import { isWrongInteger } from './view-config'
import { renderSignatureAppearance } from './cert-appearance'

const BOX_WIDTH = 210
const IS_MAC = typeof navigator !== 'undefined' && /mac/i.test(navigator.platform)
const BOX_HEIGHT = 70
const POSITIONS: { value: SignaturePosition; key: Parameters<TFunc>[0] }[] = [
  { value: 'bottom-right', key: 'certPosBottomRight' },
  { value: 'bottom-left', key: 'certPosBottomLeft' },
  { value: 'top-right', key: 'certPosTopRight' },
  { value: 'top-left', key: 'certPosTopLeft' },
  { value: 'center', key: 'certPosCenter' },
]

type FailedResult = Extract<SignWithCertificateResult, { ok: false; cancelled?: false }>

export function certErrorKey(error: FailedResult['error']): Parameters<TFunc>[0] {
  switch (error) {
    case 'cert-password':
      return 'certErrPassword'
    case 'cert-invalid':
      return 'certErrInvalid'
    case 'cert-unsupported-key':
      return 'certErrUnsupported'
    case 'cert-no-key':
      return 'certErrNoKey'
    case 'cert-not-exportable':
      return 'certErrNotExportable'
    case 'cert-store-locked':
      return 'certErrStoreLocked'
    case 'cert-store-unsupported':
      return 'certStoreUnsupported'
    case 'cert-store-tool-missing':
      return 'certErrNoTools'
    case 'pdf-encrypted':
      return 'certErrEncrypted'
    default:
      return 'certErrFailed'
  }
}

type CertErrorKey = ReturnType<typeof certErrorKey>

/** What the certificate itself can be refused for */
const CERT_ERRORS: Record<'file' | 'system', readonly CertErrorKey[]> = {
  file: ['certErrInvalid', 'certErrUnsupported', 'certErrNoKey'],
  system: ['certErrNotExportable', 'certErrUnsupported', 'certErrNoKey', 'certErrNoTools'],
}

const formatDate = (iso: string): string => new Date(iso).toLocaleDateString()

/** Sign the open PDF with a PKCS#12 certificate; the result is always a new file */
export function CertSignDialog({
  t,
  filePath,
  pageCount,
  currentPage,
  hasSignatures,
  onCancel,
  onSigned,
}: {
  t: TFunc
  filePath: string
  pageCount: number
  currentPage: number
  /** The document already carries signatures: it can still be signed, but not certified */
  hasSignatures: boolean
  onCancel: () => void
  onSigned: (path: string) => void
}): ReactElement {
  const [source, setSource] = useState<'system' | 'file'>(IS_MAC ? 'file' : 'system')
  const [cert, setCert] = useState<{ certId: string; fileName: string } | null>(null)
  const [systemCerts, setSystemCerts] = useState<SystemCertificateInfo[]>([])
  const [systemId, setSystemId] = useState('')
  const [issues, setIssues] = useState<SystemStoreIssue[]>([])
  const [storePassword, setStorePassword] = useState('')
  const [listing, setListing] = useState(false)
  const activeId = source === 'file' ? (cert?.certId ?? '') : systemId
  const activeIdRef = useRef('')
  activeIdRef.current = activeId
  const [password, setPassword] = useState('')
  const [signer, setSigner] = useState<CertificateInfo | null>(null)
  const [chain, setChain] = useState<CertificateInfo[]>([])
  const [checking, setChecking] = useState(false)
  const [reason, setReason] = useState('')
  const [location, setLocation] = useState('')
  const [contact, setContact] = useState('')
  const [visible, setVisible] = useState(true)
  const [pageText, setPageText] = useState(String(currentPage))
  const pageWrong = visible && isWrongInteger(pageText, 1, pageCount)
  const pageMissing = visible && pageText.trim() === ''
  const [position, setPosition] = useState<SignaturePosition>('bottom-right')
  const [certify, setCertify] = useState(false)
  const [level, setLevel] = useState<1 | 2 | 3>(2)
  const [busy, setBusy] = useState(false)
  // Cancel is off while signing, and so is Escape
  const dialogRef = useModalDialog(onCancel, { escape: !busy })
  const [error, setError] = useState<CertErrorKey | null>(null)

  // A different password or certificate invalidates what was checked
  useEffect(() => {
    setSigner(null)
    setChain([])
    setError(null)
  }, [cert, password, source, systemId])

  const loadSystem = useCallback(async (unlockWith?: string) => {
    setListing(true)
    try {
      const result = await window.pdfApi.listSystemCertificates(unlockWith)
      setSystemCerts(result.certs)
      setIssues(result.issues)
      setSystemId((current) =>
        result.certs.some((c) => c.certId === current) ? current : (result.certs[0]?.certId ?? ''),
      )
    } catch {
      setSystemCerts([])
      setIssues([])
    } finally {
      setListing(false)
    }
  }, [])

  useEffect(() => {
    if (source === 'system') void loadSystem()
  }, [source, loadSystem])

  // Whatever the main process still holds for the chosen identity goes when the dialog does
  useEffect(
    () => () => {
      if (activeIdRef.current) window.pdfApi.releaseCertificate(activeIdRef.current)
    },
    [],
  )

  const choose = async () => {
    setError(null)
    const picked = await window.pdfApi.pickCertificate()
    if (picked) setCert(picked)
  }

  const check = async () => {
    if (!activeId || checking) return
    setChecking(true)
    setError(null)
    try {
      const result = await window.pdfApi.inspectCertificate(
        activeId,
        source === 'file' ? password : '',
        source === 'system' && storePassword ? storePassword : undefined,
      )
      if (result.ok) {
        setSigner(result.signer)
        setChain(result.chain)
      } else {
        setError(certErrorKey(result.error))
      }
    } finally {
      setChecking(false)
    }
  }

  const sign = async () => {
    if (!activeId || !signer || busy || pageWrong || pageMissing) return
    setBusy(true)
    setError(null)
    try {
      const png = visible
        ? renderSignatureAppearance(
            {
              heading: t('certApprSignedBy'),
              name: signer.commonName,
              date: t('certApprDate', { date: new Date().toLocaleString() }),
              reason: reason.trim() ? t('certApprReason', { reason: reason.trim() }) : undefined,
              location: location.trim()
                ? t('certApprLocation', { location: location.trim() })
                : undefined,
            },
            BOX_WIDTH,
            BOX_HEIGHT,
          )
        : null
      const result = await window.pdfApi.signWithCertificate({
        path: filePath,
        certId: activeId,
        password: source === 'file' ? password : '',
        storePassword: source === 'system' && storePassword ? storePassword : undefined,
        reason: reason.trim() || undefined,
        location: location.trim() || undefined,
        contactInfo: contact.trim() || undefined,
        certifyLevel: certify && !hasSignatures ? level : undefined,
        visible: png
          ? {
              pageIndex: Number(pageText) - 1,
              position,
              width: BOX_WIDTH,
              height: BOX_HEIGHT,
              png,
            }
          : undefined,
      })
      if (result.ok) onSigned(result.path)
      else if (!result.cancelled) setError(certErrorKey(result.error))
    } catch {
      setError('certErrFailed')
    } finally {
      setBusy(false)
    }
  }

  const storeLocked = issues.includes('store-locked')
  const passwordWrong = source === 'file' && error === 'certErrPassword'
  const storeWrong = storeLocked && error === 'certErrStoreLocked'
  const certWrong = error !== null && CERT_ERRORS[source].includes(error)
  // what no field is to blame for stands over the buttons
  const otherError = passwordWrong || storeWrong || certWrong ? null : error
  // only a general failure may go away by itself; the rest waits for another certificate or password
  const failsAgain = error !== null && error !== 'certErrFailed'
  const pageErr = t('numberRangeErr', { min: 1, max: pageCount })
  useEffect(() => {
    if (error && !busy) focusWrongField(dialogRef.current)
  }, [error, busy, dialogRef])
  const signerField = certWrong ? 'cert' : storeWrong ? 'store' : passwordWrong ? 'password' : null
  const signerError = errorSlot<'cert' | 'store' | 'password' | 'check'>(
    'pdf-cert-signer-error',
    'check',
    [
      ...CERT_ERRORS[source],
      ...(source === 'file' ? (['certErrPassword'] as const) : []),
      ...(storeLocked ? (['certErrStoreLocked'] as const) : []),
    ].map((key) => t(key)),
    error && signerField ? { field: signerField, text: t(error) } : null,
  )
  const pageError = errorSlot<'page' | 'position'>(
    'pdf-cert-page-error',
    'position',
    [pageErr],
    pageWrong ? { field: 'page', text: pageErr } : null,
  )

  const levelKeys = { 1: 'certLevel1', 2: 'certLevel2', 3: 'certLevel3' } as const

  const fact = (label: string, value: string, tip?: string): ReactElement => (
    <div className="dlg-field">
      <span className="dlg-label">{fieldLabel(label)}</span>
      <span className="sign-fact" data-tip={tip}>
        {value}
      </span>
    </div>
  )

  const detail = (
    label: string,
    value: string,
    onChange: (value: string) => void,
  ): ReactElement => (
    <label className="dlg-field">
      <span className="dlg-label">{fieldLabel(label)}</span>
      <input
        value={value}
        maxLength={200}
        disabled={busy}
        onChange={(e) => onChange(e.target.value)}
      />
    </label>
  )

  const systemCertLabel = (c: SystemCertificateInfo): string => {
    const issuer =
      c.issuerCommonName && c.issuerCommonName !== c.commonName ? ` — ${c.issuerCommonName}` : ''
    return `${c.commonName}${issuer}${c.expired ? ` (${t('certExpiredTag')})` : ''}`
  }

  return (
    <div className="modal-backdrop">
      <div
        ref={dialogRef}
        className="modal dlg pdf-one pdf-cert-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={t('certSignTitle')}
      >
        <h2>{dialogTitle(t('certSignTitle'))}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            <div className="dlg-group">
              <p className="pdf-dlg-note">{t('certSignIntro')}</p>
              <div className="dlg-grid">
                <div className="dlg-field">
                  <span className="dlg-label">{fieldLabel(t('certSource'))}</span>
                  <Dropdown<'system' | 'file'>
                    value={source}
                    ariaLabel={t('certSource')}
                    disabled={busy}
                    options={[
                      ...(IS_MAC
                        ? []
                        : [{ value: 'system' as const, label: t('certSourceSystem') }]),
                      { value: 'file', label: t('certSourceFile') },
                    ]}
                    onPick={setSource}
                  />
                </div>
                {source === 'system' ? (
                  <>
                    <div className="dlg-field">
                      <span className="dlg-label">{fieldLabel(t('certSigner'))}</span>
                      <span
                        className="cert-row"
                        ref={describeDropdown(certWrong ? 'pdf-cert-signer-error' : undefined)}
                      >
                        <Dropdown
                          value={systemId}
                          ariaLabel={t('certSigner')}
                          disabled={busy || systemCerts.length === 0}
                          ariaInvalid={certWrong}
                          options={systemCerts.map((c) => ({
                            value: c.certId,
                            label: systemCertLabel(c),
                          }))}
                          onPick={setSystemId}
                        />
                        <button
                          type="button"
                          className="dlg-options"
                          onClick={() => void loadSystem(storePassword || undefined)}
                          disabled={busy || listing}
                        >
                          {t('certRefresh')}
                        </button>
                      </span>
                    </div>
                    {signerError('cert')}
                    {!listing && systemCerts.length === 0 && issues.length === 0 && (
                      <p className="pdf-dlg-note">{t('certSystemEmpty')}</p>
                    )}
                    {issues.includes('platform-unsupported') && (
                      <p className="pdf-dlg-note">{t('certStoreUnsupported')}</p>
                    )}
                    {issues.includes('nss-tools-missing') && (
                      <p className="pdf-dlg-note">{t('certStoreNoTools')}</p>
                    )}
                    {storeLocked && (
                      <div className="dlg-field">
                        <span className="dlg-label">{fieldLabel(t('certStorePassword'))}</span>
                        <span className="cert-row">
                          <input
                            className="dlg-input"
                            type="password"
                            autoComplete="off"
                            aria-label={t('certStorePassword')}
                            aria-invalid={storeWrong}
                            aria-describedby={storeWrong ? 'pdf-cert-signer-error' : undefined}
                            value={storePassword}
                            onChange={(e) => {
                              setStorePassword(e.target.value)
                              setError(null)
                            }}
                            // captured: here Enter unlocks, it must not reach the default button
                            onKeyDownCapture={(e) => {
                              if (e.key !== 'Enter') return
                              e.preventDefault()
                              void loadSystem(storePassword || undefined)
                            }}
                          />
                          <button
                            type="button"
                            className="dlg-options"
                            onClick={() => void loadSystem(storePassword || undefined)}
                            disabled={listing}
                          >
                            {t('certStoreUnlock')}
                          </button>
                        </span>
                      </div>
                    )}
                    {signerError('store')}
                  </>
                ) : (
                  <>
                    <div className="dlg-field">
                      <span className="dlg-label">{fieldLabel(t('certSigner'))}</span>
                      <span className="cert-row">
                        <span className="cert-file" data-tip={cert?.fileName}>
                          {cert?.fileName ?? t('certNoFile')}
                        </span>
                        <button
                          type="button"
                          className="dlg-options"
                          onClick={() => void choose()}
                          disabled={busy}
                          aria-invalid={certWrong}
                          aria-describedby={certWrong ? 'pdf-cert-signer-error' : undefined}
                        >
                          {t('certChoose')}
                        </button>
                      </span>
                    </div>
                    {signerError('cert')}
                    <label className="dlg-field">
                      <span className="dlg-label">{fieldLabel(t('certPassword'))}</span>
                      <input
                        type="password"
                        autoComplete="off"
                        value={password}
                        disabled={!cert || busy}
                        onChange={(e) => setPassword(e.target.value)}
                        aria-invalid={passwordWrong}
                        aria-describedby={passwordWrong ? 'pdf-cert-signer-error' : undefined}
                        // once checked, Enter is the default button's
                        onKeyDownCapture={(e) => {
                          if (e.key !== 'Enter' || signer) return
                          e.preventDefault()
                          void check()
                        }}
                      />
                    </label>
                    {signerError('password')}
                  </>
                )}
                <div className="dlg-field">
                  <span />
                  <button
                    type="button"
                    className="dlg-options"
                    onClick={() => void check()}
                    disabled={!activeId || checking || busy || signerField !== null}
                  >
                    {checking ? t('certChecking') : t('certCheck')}
                  </button>
                </div>
                {source === 'system' && <p className="pdf-dlg-note">{t('certSystemHint')}</p>}
                {signerError('check')}
              </div>
              {signer && (
                <div className="dlg-grid sign-facts">
                  {fact(t('certSigner'), signer.commonName, signer.subject)}
                  {fact(
                    t('certIssuer'),
                    signer.selfSigned ? t('sigSelfSigned') : signer.issuerCommonName,
                    signer.issuer,
                  )}
                  {fact(
                    t('certValidity'),
                    t('certValidityRange', {
                      from: formatDate(signer.validFrom),
                      to: formatDate(signer.validTo),
                    }),
                  )}
                  {fact(
                    t('sigKey'),
                    `${signer.keyAlgorithm}${chain.length > 1 ? ` · ${t('sigChain')} ${chain.length}` : ''}`,
                  )}
                </div>
              )}
            </div>

            <div className="dlg-group">
              <div className="dlg-grid">
                {detail(t('certReason'), reason, setReason)}
                {detail(t('certLocation'), location, setLocation)}
                {detail(t('certContact'), contact, setContact)}
              </div>
            </div>

            <div className="dlg-group">
              <div className="dlg-check-list">
                <label className="dlg-check">
                  <input
                    type="checkbox"
                    checked={visible}
                    disabled={busy}
                    onChange={(e) => setVisible(e.target.checked)}
                  />
                  {t('certVisible')}
                </label>
              </div>
              {visible && (
                <div className="dlg-grid">
                  <label className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('certPage'))}</span>
                    <span className="pdf-number-row">
                      <NumberSpin disabled={busy}>
                        <input
                          type="number"
                          min={1}
                          max={pageCount}
                          value={pageText}
                          disabled={busy}
                          aria-invalid={pageWrong}
                          aria-describedby={`pdf-cert-page-hint${pageWrong ? ' pdf-cert-page-error' : ''}`}
                          onChange={(e) => setPageText(e.target.value)}
                        />
                      </NumberSpin>
                      <span id="pdf-cert-page-hint" aria-hidden="true">
                        {pageCount > 1 ? `1–${pageCount}` : ''}
                      </span>
                    </span>
                  </label>
                  {pageError('page')}
                  <div className="dlg-field">
                    <span className="dlg-label">{fieldLabel(t('certPosition'))}</span>
                    <Dropdown<SignaturePosition>
                      value={position}
                      ariaLabel={t('certPosition')}
                      disabled={busy}
                      options={POSITIONS.map((p) => ({ value: p.value, label: t(p.key) }))}
                      onPick={setPosition}
                    />
                  </div>
                  {pageError('position')}
                </div>
              )}
            </div>

            <div className="dlg-group">
              <div className="dlg-check-list">
                <label
                  className="dlg-check"
                  data-tip={hasSignatures ? t('certCertifyUnavailable') : undefined}
                >
                  <input
                    type="checkbox"
                    checked={certify && !hasSignatures}
                    disabled={busy || hasSignatures}
                    onChange={(e) => setCertify(e.target.checked)}
                  />
                  {t('certCertify')}
                </label>
              </div>
              {certify && !hasSignatures && (
                <div className="dlg-grid">
                  <div className="dlg-field cert-level">
                    <Dropdown<'1' | '2' | '3'>
                      value={`${level}`}
                      ariaLabel={t('certCertify')}
                      disabled={busy}
                      options={([1, 2, 3] as const).map((value) => ({
                        value: `${value}` as const,
                        label: t(levelKeys[value]),
                      }))}
                      onPick={(value) => setLevel(Number(value) as 1 | 2 | 3)}
                    />
                  </div>
                </div>
              )}
            </div>
          </div>
        </div>
        <FieldError
          id="pdf-cert-error"
          error={otherError && t(otherError)}
          reserve={[t('certErrFailed'), t('certErrEncrypted')]}
        />
        <div className="modal-actions">
          <span className="dlg-actions-gap" />
          <button type="button" onClick={onCancel} disabled={busy}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="btn-primary"
            onClick={() => void sign()}
            disabled={!signer || busy || pageWrong || pageMissing || failsAgain}
          >
            {busy ? t('certSigning') : t('certSignButton')}
          </button>
        </div>
      </div>
    </div>
  )
}
