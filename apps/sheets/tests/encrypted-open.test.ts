import { decryptOoxml, encryptOoxml, OoxmlDecryptError } from '@genoffice/electron-utils'
import { describe, expect, it } from 'vitest'

import { encryptedOpenProblem } from '../src/main/encrypted-open'
import { WorkbookPasswordError } from '../src/main/xlsx-sidecar-client'
import { ENCRYPTED_OPEN_MESSAGES, errorText } from '../src/renderer/error-text'
import { mainProcessReason } from '../src/renderer/save-actions'
import { ENCRYPTED_OPEN_FAILURES } from '../src/shared/encrypted-open'

describe('encryptedOpenProblem', () => {
  it('knows a wrong password from the real decrypter', async () => {
    const bytes = encryptOoxml(Buffer.from('PK workbook'), 'secret')
    const error: unknown = await decryptOoxml(bytes, 'wrong').catch((reason: unknown) => reason)
    expect(encryptedOpenProblem(error)).toEqual({ failure: 'wrong-password' })
  })

  it('knows a wrong password from the engine, which checks that of an .xls', () => {
    const error = new WorkbookPasswordError('The password is incorrect.')
    expect(encryptedOpenProblem(error)).toEqual({ failure: 'wrong-password' })
  })

  it('tells unsupported encryption from a damaged package', () => {
    const failure = (message: string): string =>
      encryptedOpenProblem(new OoxmlDecryptError('unsupported', message)).failure
    expect(failure('Unsupported encryption algorithms')).toBe('unsupported')
    expect(failure('Unrecognized encryption algorithm: 1')).toBe('unsupported')
    expect(failure("Cannot read properties of null (reading 'content')")).toBe('damaged')
  })

  it('calls everything else a failed open and says why', () => {
    const reason = 'Unable to read the workbook: no Workbook stream'
    expect(encryptedOpenProblem(new Error(reason))).toEqual({ failure: 'failed', reason })
    expect(encryptedOpenProblem('text')).toEqual({ failure: 'failed' })
  })
})

describe('error sentences', () => {
  it('has one for every failure code', () => {
    expect(Object.keys(ENCRYPTED_OPEN_MESSAGES).sort()).toEqual([...ENCRYPTED_OPEN_FAILURES].sort())
  })

  it('gives the reason of the main process without its wrapper', () => {
    const wrapped = "Error invoking remote method 'workbook:select': Error: The file is too large."
    expect(mainProcessReason(new Error(wrapped))).toBe('The file is too large.')
    expect(mainProcessReason(new Error(''))).toBeUndefined()
    expect(mainProcessReason('text')).toBeUndefined()
  })

  it('never shows the wrapper of a main-process error', () => {
    const raw = new Error(
      "Error invoking remote method 'workbook:open-encrypted': OoxmlDecryptError: The password is incorrect",
    )
    expect(errorText(raw, 'Fallback.')).toBe('Fallback.')
    expect(errorText('text', 'Fallback.')).toBe('Fallback.')
    expect(errorText(new Error('Pick a cell.'), 'Fallback.')).toBe('Pick a cell.')
  })
})
