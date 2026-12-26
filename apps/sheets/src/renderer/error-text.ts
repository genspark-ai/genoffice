import type { EncryptedOpenFailure } from '../shared/encrypted-open'
import type { FieldFailure } from './error-slot'
import type { StringKey } from './i18n/locale'

/// Sentence for a dialog. A main-process error reaches the renderer as
/// "Error invoking remote method …" in English, so the fallback stands for it.
export function errorText(error: unknown, fallback: string): string {
  if (!(error instanceof Error) || error.message === '') return fallback
  return error.message.startsWith('Error invoking remote method') ? fallback : error.message
}

/// An error that knows which field of its dialog is wrong.
export class FieldError<F extends string> extends Error {
  constructor(
    readonly field: F,
    message: string,
  ) {
    super(message)
  }
}

export function fieldFailure<F extends string>(error: unknown, fallback: string): FieldFailure<F> {
  const field = error instanceof FieldError ? (error.field as F) : null
  return { field, text: errorText(error, fallback) }
}

export const ENCRYPTED_OPEN_MESSAGES = {
  'wrong-password': 'appEncryptedWrongPassword',
  unsupported: 'appEncryptedUnsupported',
  damaged: 'appEncryptedDamaged',
  missing: 'appEncryptedMissing',
  failed: 'appOpenFailed',
} as const satisfies Record<EncryptedOpenFailure, StringKey>
