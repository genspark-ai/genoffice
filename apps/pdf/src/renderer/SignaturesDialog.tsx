import type { ReactElement } from 'react'
import { dialogTitle, fieldLabel } from '@genoffice/ui'
import type { CertificateInfo, PdfSignatureInfo, PdfSignatureProblem } from '../shared/ipc'
import type { TFunc } from './i18n/locale'
import { useModalDialog } from './modal-dialog'

type Key = Parameters<TFunc>[0]

const PROBLEM_KEYS: Record<PdfSignatureProblem, Key> = {
  'digest-mismatch': 'sigProblemDigestMismatch',
  'signature-invalid': 'sigProblemSignatureInvalid',
  malformed: 'sigProblemMalformed',
  'unsupported-algorithm': 'sigProblemUnsupported',
  'signer-certificate-missing': 'sigProblemNoSignerCert',
  'document-changed-after-signing': 'sigProblemChanged',
  'self-signed': 'sigProblemSelfSigned',
  'untrusted-issuer': 'sigProblemUntrusted',
  'certificate-expired': 'sigProblemExpired',
  'certificate-not-yet-valid': 'sigProblemNotYetValid',
}

const STATUS_KEYS: Record<PdfSignatureInfo['status'], Key> = {
  valid: 'sigStatusValid',
  untrusted: 'sigStatusUntrusted',
  warning: 'sigStatusWarning',
  invalid: 'sigStatusInvalid',
}

const LEVEL_KEYS = { 1: 'certLevel1', 2: 'certLevel2', 3: 'certLevel3' } as const

/** Worst status wins: what the banner and the ribbon button summarize */
export function overallSignatureStatus(
  signatures: readonly PdfSignatureInfo[],
): PdfSignatureInfo['status'] {
  if (signatures.some((s) => s.status === 'invalid')) return 'invalid'
  if (signatures.some((s) => s.status === 'warning')) return 'warning'
  if (signatures.some((s) => s.status === 'untrusted')) return 'untrusted'
  return 'valid'
}

const formatTime = (iso: string): string => new Date(iso).toLocaleString()

function Fact({ label, value }: { label: string; value: string }): ReactElement {
  return (
    <div className="dlg-field">
      <span className="dlg-label">{fieldLabel(label)}</span>
      <span className="sign-fact" data-tip={value}>
        {value || '—'}
      </span>
    </div>
  )
}

function CertificateRows({ cert, t }: { cert: CertificateInfo; t: TFunc }): ReactElement {
  return (
    <div className="dlg-group">
      <div className="dlg-grid sign-facts">
        <Fact label={t('sigSubject')} value={cert.commonName} />
        <Fact
          label={t('sigIssuedBy')}
          value={cert.selfSigned ? t('sigSelfSigned') : cert.issuerCommonName}
        />
        <Fact label={t('sigValidFrom')} value={formatTime(cert.validFrom)} />
        <Fact label={t('sigValidTo')} value={formatTime(cert.validTo)} />
        <Fact label={t('sigKey')} value={cert.keyAlgorithm} />
        <Fact label={t('sigSerial')} value={cert.serialNumber} />
        <Fact label={t('sigFingerprint')} value={cert.fingerprint} />
      </div>
    </div>
  )
}

function SignatureCard({
  sig,
  t,
  onGoToPage,
}: {
  sig: PdfSignatureInfo
  t: TFunc
  onGoToPage: (pageIndex: number) => void
}): ReactElement {
  const name = sig.signer?.commonName ?? sig.signerName ?? sig.fieldName
  const detail = (label: string, value?: string): ReactElement | null =>
    value ? <Fact label={label} value={value} /> : null

  return (
    <div className={`dlg-group sig-card ${sig.status}`}>
      <div className="sig-head">
        <h3 data-tip={name}>
          {sig.kind === 'timestamp' ? t('sigKindTimestamp') : t('sigSignedBy', { name })}
        </h3>
        {sig.pageIndex >= 0 && (
          <button type="button" className="dlg-options" onClick={() => onGoToPage(sig.pageIndex)}>
            {t('sigOnPage', { page: sig.pageIndex + 1 })} · {t('sigGoToPage')}
          </button>
        )}
      </div>
      <p className="sig-verdict">{t(STATUS_KEYS[sig.status])}</p>
      {sig.problems.length > 0 && (
        <ul className="sig-problems">
          {sig.problems.map((problem) => (
            <li key={problem}>{t(PROBLEM_KEYS[problem])}</li>
          ))}
        </ul>
      )}
      <div className="dlg-grid sign-facts">
        {detail(
          sig.signingTimeSigned ? t('sigSignedAt') : t('sigClaimedAt'),
          sig.signingTime ? formatTime(sig.signingTime) : undefined,
        )}
        {detail(t('sigReason'), sig.reason)}
        {detail(t('sigLocation'), sig.location)}
        {detail(t('sigContact'), sig.contactInfo)}
        {detail(t('sigHash'), sig.digestAlgorithm)}
        {detail(t('sigCovers'), sig.coversWholeDocument ? t('sigCoversAll') : t('sigCoversPart'))}
        {sig.certifiedLevel &&
          detail(t('certSign'), t('sigCertified', { level: t(LEVEL_KEYS[sig.certifiedLevel]) }))}
      </div>
      {sig.chain.length > 0 && (
        <details className="sig-chain">
          <summary>
            {t('sigChain')} · {sig.trusted ? t('sigChainTrusted') : t('sigChainUntrusted')}
          </summary>
          <div className="dlg-panel">
            {sig.chain.map((cert) => (
              <CertificateRows key={cert.fingerprint} cert={cert} t={t} />
            ))}
          </div>
        </details>
      )}
    </div>
  )
}

/** Lists every certificate signature of the open PDF with the verdict and the signer's certificate */
export function SignaturesDialog({
  t,
  signatures,
  onClose,
  onGoToPage,
}: {
  t: TFunc
  signatures: readonly PdfSignatureInfo[]
  onClose: () => void
  onGoToPage: (pageIndex: number) => void
}): ReactElement {
  const dialogRef = useModalDialog(onClose)
  return (
    <div className="modal-backdrop">
      <div
        ref={dialogRef}
        className="modal dlg pdf-one pdf-sig-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={t('sigPanelTitle')}
      >
        <h2>{dialogTitle(t('sigPanelTitle'))}</h2>
        <div className="dlg-body">
          <div className="dlg-panel">
            {signatures.map((sig) => (
              <SignatureCard
                key={sig.fieldName}
                sig={sig}
                t={t}
                onGoToPage={(index) => {
                  onGoToPage(index)
                  onClose()
                }}
              />
            ))}
            <div className="dlg-group">
              <p className="pdf-dlg-note">
                {t('sigTrustRoots')} {t('sigNoRevocation')}
              </p>
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button type="button" className="btn-primary" onClick={onClose}>
            {t('ok')}
          </button>
        </div>
      </div>
    </div>
  )
}
