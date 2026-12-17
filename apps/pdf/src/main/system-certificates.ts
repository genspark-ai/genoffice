import type { CertificateErrorCode } from '../shared/ipc'
import type { ExternalSigner } from './pdf-sign'

/**
 * Certificates in the operating system's own stores. A page cannot reach
 * them (the desktop app read the NSS database or the Windows personal store
 * through the platform's tools), so the listing reports the platform as
 * unsupported and the user signs from a .p12/.pfx file instead.
 */

export type SystemCertificateRef =
  { source: 'nss'; dir: string; nickname: string } | { source: 'windows'; thumbprint: string }

export interface SystemCertificate {
  ref: SystemCertificateRef
  label: string
  commonName: string
  issuerCommonName: string
  /** ISO 8601 */
  validTo: string
  expired: boolean
}

/** Why part of a store could not be read, so the UI can say what to do about it */
export type SystemStoreIssue = 'nss-tools-missing' | 'store-locked' | 'platform-unsupported'

export interface SystemCertificateListing {
  certs: SystemCertificate[]
  issues: SystemStoreIssue[]
}

export interface ExportedIdentity {
  p12: Uint8Array
  password: string
}

/** What a chosen system identity signs with: an exported PKCS#12, or the OS store itself */
export type SystemIdentity =
  ({ kind: 'p12' } & ExportedIdentity) | { kind: 'in-place'; signer: ExternalSigner }

export class SystemStoreError extends Error {
  constructor(readonly code: CertificateErrorCode) {
    super(code)
  }
}

export async function listSystemCertificates(
  _storePassword?: string,
): Promise<SystemCertificateListing> {
  return { certs: [], issues: ['platform-unsupported'] }
}

export async function openSystemSigner(
  _ref: SystemCertificateRef,
  _storePassword?: string,
): Promise<SystemIdentity> {
  throw new SystemStoreError('cert-invalid')
}
