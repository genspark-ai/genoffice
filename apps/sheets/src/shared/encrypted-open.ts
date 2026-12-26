/// Why a password-protected workbook did not open; the renderer words it.
export const ENCRYPTED_OPEN_FAILURES = [
  'wrong-password',
  'unsupported',
  'damaged',
  'missing',
  'failed',
] as const
export type EncryptedOpenFailure = (typeof ENCRYPTED_OPEN_FAILURES)[number]

export interface EncryptedOpenProblem {
  readonly failure: EncryptedOpenFailure
  /// What went wrong, for a 'failed' one: no sentence of the renderer says it.
  readonly reason?: string | undefined
}
