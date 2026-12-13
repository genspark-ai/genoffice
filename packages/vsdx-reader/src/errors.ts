export type VsdxErrorCode =
  'not-a-zip' | 'legacy-binary' | 'zip-rejected' | 'not-vsdx' | 'missing-part' | 'invalid-xml'

export class VsdxError extends Error {
  readonly code: VsdxErrorCode

  constructor(code: VsdxErrorCode, message: string, options?: { cause?: unknown }) {
    super(message, options)
    this.name = 'VsdxError'
    this.code = code
  }
}
