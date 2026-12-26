import { OoxmlDecryptError } from '@genoffice/electron-utils'

import type { EncryptedOpenProblem } from '../shared/encrypted-open'
import { WorkbookPasswordError } from './xlsx-sidecar-client'

const UNSUPPORTED = /unsupported|not supported|unrecognized|unknown cipher|mismatch/i

/// Why a password-protected workbook did not open. The decrypter calls every
/// failure but a wrong password "unsupported", also a package it cannot read.
/// The password of an .xls is checked by the engine.
export function encryptedOpenProblem(error: unknown): EncryptedOpenProblem {
  if (error instanceof WorkbookPasswordError) return { failure: 'wrong-password' }
  if (!(error instanceof OoxmlDecryptError)) {
    const reason = error instanceof Error ? error.message : ''
    return reason === '' ? { failure: 'failed' } : { failure: 'failed', reason }
  }
  if (error.reason === 'wrong-password') return { failure: 'wrong-password' }
  return { failure: UNSUPPORTED.test(error.message) ? 'unsupported' : 'damaged' }
}
